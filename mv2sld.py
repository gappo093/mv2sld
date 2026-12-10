#!/usr/bin/env python3
"""mv2sld - 動画からシーンを切り出し、ストーリーが分かる PowerPoint スライドを生成する.

使い方:
    python mv2sld.py input.mp4                          # input.pptx を生成
    python mv2sld.py input.mp4 --template template/     # テンプレートを使用
    python mv2sld.py input.mp4 --ai                     # Claude で画像を読み取りストーリーを構成
    python mv2sld.py input.mp4 --story input.story.json # 編集したストーリーから再生成
"""

from __future__ import annotations

import argparse
import base64
import copy
import datetime as _dt
import io
import json
import sys
from dataclasses import dataclass, field
from pathlib import Path

import cv2
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

__version__ = "0.2.0"

# ==========================================================================
# シーン検出
# ==========================================================================

ANALYSIS_SIZE = (160, 90)  # 解析用の縮小サイズ (幅, 高さ)
PIXEL_DIFF = 25  # この輝度差を超えた画素を「変化した」とみなす


@dataclass
class Scene:
    start: float  # 秒
    end: float  # 秒
    frame_time: float  # 代表フレームの時刻 (秒)
    score: float = 0.0  # このシーン開始時の変化量 (大きいほど重要な切り替わり)
    image: np.ndarray | None = field(default=None, repr=False)


@dataclass
class VideoInfo:
    path: Path
    fps: float
    frame_count: int
    width: int
    height: int

    @property
    def duration(self) -> float:
        return self.frame_count / self.fps if self.fps else 0.0


def open_video(path: Path) -> tuple[cv2.VideoCapture, VideoInfo]:
    cap = cv2.VideoCapture(str(path))
    if not cap.isOpened():
        raise RuntimeError(f"動画を開けませんでした: {path}")
    fps = cap.get(cv2.CAP_PROP_FPS) or 30.0
    info = VideoInfo(
        path=path,
        fps=fps,
        frame_count=int(cap.get(cv2.CAP_PROP_FRAME_COUNT)),
        width=int(cap.get(cv2.CAP_PROP_FRAME_WIDTH)),
        height=int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT)),
    )
    return cap, info


def _small(frame: np.ndarray) -> np.ndarray:
    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
    gray = cv2.resize(gray, ANALYSIS_SIZE, interpolation=cv2.INTER_AREA)
    return cv2.GaussianBlur(gray, (3, 3), 0)


def _change_ratio(a: np.ndarray, b: np.ndarray) -> float:
    """2 枚の縮小画像のうち、変化した画素の割合 (0〜1)."""
    return float(np.count_nonzero(cv2.absdiff(a, b) > PIXEL_DIFF)) / a.size


def sample_video(cap: cv2.VideoCapture, info: VideoInfo, step: float,
                 progress: bool = True) -> tuple[list[float], list[np.ndarray]]:
    """step 秒ごとにフレームを読み、(時刻リスト, 縮小グレー画像リスト) を返す."""
    times: list[float] = []
    smalls: list[np.ndarray] = []
    every = max(1, round(step * info.fps))
    idx = 0
    total = info.frame_count or 1
    while True:
        if idx % every == 0:
            ok, frame = cap.read()
            if not ok:
                break
            times.append(idx / info.fps)
            smalls.append(_small(frame))
            if progress and len(times) % 50 == 0:
                print(f"\r  解析中... {min(100, idx * 100 // total):3d}%", end="",
                      file=sys.stderr, flush=True)
        else:
            if not cap.grab():
                break
        idx += 1
    if progress:
        print("\r  解析中... 100%", file=sys.stderr)
    return times, smalls


def _pick_stable(lo: int, hi: int, motion: list[float], still: float) -> int:
    """区間 [lo, hi) の中で、動きが落ち着いた最も遅いサンプルを選ぶ.

    画面操作の録画では「操作が終わった直後の画面」がそのシーンの結果を
    最もよく表すため、後ろ側の静止フレームを優先する.
    """
    for i in range(hi - 1, lo - 1, -1):
        if motion[i] <= still and (i + 1 >= len(motion) or motion[i + 1] <= still):
            return i
    return min(range(lo, hi), key=lambda i: motion[i])


def detect_scenes(times: list[float], smalls: list[np.ndarray], *,
                  threshold: float, min_duration: float,
                  max_scenes: int, min_scenes: int, end_time: float) -> list[Scene]:
    n = len(times)
    if n == 0:
        return []
    still = threshold / 4  # これ以下の変化なら「静止」とみなす

    # 隣接サンプル間の動き量
    motion = [0.0] + [_change_ratio(smalls[i - 1], smalls[i]) for i in range(1, n)]

    # 1) 境界検出: シーン開始時点の画像からの累積変化がしきい値を超え、
    #    かつ画面が落ち着いたところで新しいシーンとする.
    bounds = [0]
    scores = [1.0]
    ref = smalls[0]
    pending: int | None = None  # 変化を検出したが、まだ動いている
    for i in range(1, n):
        d = _change_ratio(ref, smalls[i])
        if pending is None and d >= threshold:
            pending = i
        if pending is not None and (motion[i] <= still or i - pending >= 6):
            if times[pending] - times[bounds[-1]] >= min_duration:
                bounds.append(pending)
                scores.append(_change_ratio(ref, smalls[i]))
            ref = smalls[i]
            pending = None

    def rep(j: int) -> int:
        e = bounds + [n]
        return _pick_stable(e[j], e[j + 1], motion, still)

    # 2) 代表フレーム同士がほぼ同じ隣接シーンは統合 (A→B→A のような往復操作対策)
    j = 1
    while j < len(bounds):
        if _change_ratio(smalls[rep(j - 1)], smalls[rep(j)]) < threshold / 2:
            del bounds[j], scores[j]
        else:
            j += 1

    # 3) シーン数が多すぎる場合は、変化量の小さい境界から順に統合
    while len(bounds) > max_scenes:
        k = min(range(1, len(bounds)), key=lambda j: scores[j])
        del bounds[k], scores[k]

    # 4) 少なすぎる場合は、長いシーンを等分して補う
    while len(bounds) < min(min_scenes, n):
        edges = bounds + [n]
        k = max(range(len(bounds)), key=lambda j: edges[j + 1] - edges[j])
        mid = (edges[k] + edges[k + 1]) // 2
        if mid in (edges[k], edges[k + 1]):
            break
        bounds.insert(k + 1, mid)
        scores.insert(k + 1, 0.0)

    scenes: list[Scene] = []
    edges = bounds + [n]
    for j in range(len(bounds)):
        lo, hi = edges[j], edges[j + 1]
        scenes.append(Scene(
            start=times[lo],
            end=times[hi] if hi < n else end_time,
            frame_time=times[_pick_stable(lo, hi, motion, still)],
            score=scores[j],
        ))
    return scenes


def interval_scenes(duration: float, interval: float) -> list[Scene]:
    scenes = []
    t = 0.0
    while t < duration:
        end = min(duration, t + interval)
        scenes.append(Scene(start=t, end=end, frame_time=min(t + interval / 2, duration - 0.05)))
        t = end
    return scenes


def grab_frame(cap: cv2.VideoCapture, info: VideoInfo, t: float) -> np.ndarray | None:
    cap.set(cv2.CAP_PROP_POS_FRAMES, int(round(t * info.fps)))
    ok, frame = cap.read()
    if not ok:  # 末尾付近のシーク失敗対策
        cap.set(cv2.CAP_PROP_POS_MSEC, max(0.0, t - 0.5) * 1000)
        ok, frame = cap.read()
    return frame if ok else None


def grab_frames(cap: cv2.VideoCapture, info: VideoInfo, scenes: list[Scene]) -> None:
    """代表フレームをフル解像度で取得して Scene.image に格納する."""
    for s in scenes:
        s.image = grab_frame(cap, info, s.frame_time)


def fmt_time(sec: float) -> str:
    sec = max(0, int(round(sec)))
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def encode_jpeg(img: np.ndarray, max_w: int, quality: int) -> bytes:
    h, w = img.shape[:2]
    if w > max_w:
        img = cv2.resize(img, (max_w, int(h * max_w / w)), interpolation=cv2.INTER_AREA)
    ok, buf = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, quality])
    if not ok:
        raise RuntimeError("画像のエンコードに失敗しました")
    return buf.tobytes()


# ==========================================================================
# ストーリー (スライド構成)
# ==========================================================================
#
# ストーリーは JSON で保存・編集できる:
# {
#   "title": "表紙タイトル", "subtitle": "表紙サブタイトル", "script": "表紙の発表原稿",
#   "slides": [
#     {"title": "スライドのタイトル", "script": "このスライドの発表原稿",
#      "items": [{"time": 12.5, "start": 10.0, "end": 20.0,
#                 "title": "静止画のタイトル", "description": "説明"}]}
#   ]
# }
# time は静止画として切り出す時刻 (秒)。--story で読み込むとこの時刻のフレームを使う.
# script (省略可) は発表原稿。ノート欄の先頭に書き、静止画一覧 (出典メモ) はその後ろに置く.

SLIDE_LAYOUTS = (2, 4)  # 1 スライドの静止画は 2 枚 (横並び) か 4 枚 (2×2)


@dataclass
class Item:
    time: float
    start: float
    end: float
    title: str = ""
    description: str = ""
    image: np.ndarray | None = field(default=None, repr=False)


@dataclass
class SlideSpec:
    title: str
    items: list[Item]
    script: str = ""


@dataclass
class Story:
    title: str
    subtitle: str
    slides: list[SlideSpec]
    script: str = ""

    def to_json(self) -> str:
        def slide(s: SlideSpec) -> dict:
            d = {"title": s.title}
            if s.script:
                d["script"] = s.script
            d["items"] = [{"time": round(i.time, 2), "start": round(i.start, 2),
                           "end": round(i.end, 2), "title": i.title,
                           "description": i.description} for i in s.items]
            return d

        d = {"title": self.title, "subtitle": self.subtitle}
        if self.script:
            d["script"] = self.script
        d["slides"] = [slide(s) for s in self.slides]
        return json.dumps(d, ensure_ascii=False, indent=2)

    @classmethod
    def from_json(cls, text: str) -> "Story":
        d = json.loads(text)
        slides = []
        for s in d.get("slides", []):
            items = [Item(time=float(i["time"]),
                          start=float(i.get("start", i["time"])),
                          end=float(i.get("end", i["time"])),
                          title=i.get("title", ""),
                          description=i.get("description", "")) for i in s.get("items", [])]
            if items:
                slides.append(SlideSpec(title=s.get("title", ""), items=items,
                                        script=s.get("script", "")))
        return cls(title=d.get("title", ""), subtitle=d.get("subtitle", ""), slides=slides,
                   script=d.get("script", ""))

    def items(self) -> list[Item]:
        return [i for s in self.slides for i in s.items]


# 句読点のスタイル: comma = 「，」「．」 (既定) / touten = 「、」「。」
PUNCTUATION = {
    "comma": str.maketrans({"、": "，", "。": "．"}),
    "touten": str.maketrans({"，": "、", "．": "。"}),
}


def apply_punctuation(story: "Story", style: str) -> "Story":
    """ストーリー内の文章の句読点を統一する (半角の「,」「.」は変えない)."""
    table = PUNCTUATION[style]
    story.title = story.title.translate(table)
    story.subtitle = story.subtitle.translate(table)
    story.script = story.script.translate(table)
    for s in story.slides:
        s.title = s.title.translate(table)
        s.script = s.script.translate(table)
        for it in s.items:
            it.title = it.title.translate(table)
            it.description = it.description.translate(table)
    return story


def _scene_item(sc: Scene, title: str = "", description: str = "") -> Item:
    return Item(time=sc.frame_time, start=sc.start, end=sc.end,
                title=title, description=description, image=sc.image)


def even_chunks(n: int, per: int) -> list[int]:
    """n 枚を 1 スライド per 枚 (2 または 4) ずつに分けたときの各スライドの枚数.

    n が偶数なら 4 枚と 2 枚だけで分けられる (例: 10 → [4, 4, 2])。
    """
    if n <= 0:
        return []
    sizes = [per] * (n // per)
    rest = n % per
    if rest:
        sizes.append(rest)
    return sizes


def make_even(scenes: list[Scene]) -> list[Scene]:
    """シーン数が奇数なら、変化量の最も小さいシーンを 1 つ省いて偶数にする (先頭は残す)."""
    if len(scenes) % 2 == 0 or len(scenes) < 3:
        return scenes
    drop = min(range(1, len(scenes)), key=lambda i: scenes[i].score)
    return scenes[:drop] + scenes[drop + 1:]


def auto_story(scenes: list[Scene], title: str, per_slide: int) -> Story:
    """画像の内容を使わず、時系列で 2 枚または 4 枚ずつまとめた基本のストーリー."""
    scenes = make_even(scenes)
    slides, pos = [], 0
    for size in even_chunks(len(scenes), per_slide):
        chunk = scenes[pos:pos + size]
        a, b = pos + 1, pos + size
        slides.append(SlideSpec(
            title=f"シーン {a}" if a == b else f"シーン {a}–{b}",
            items=[_scene_item(sc, f"シーン {pos + k + 1}")
                   for k, sc in enumerate(chunk)]))
        pos += size
    return Story(title=title, subtitle="", slides=slides)


def normalize_story(story: Story, per_slide: int, log=None) -> Story:
    """1 スライドの枚数をできるだけ 2 枚または 4 枚 (per_slide 以下) にそろえる.

    多すぎるスライドは分割し、1 枚・3 枚のスライドは隣の 1 枚・3 枚のスライドと
    組み合わせて偶数にする。それでも奇数のスライドは、2 枚または 4 枚の枠に
    空きを残して配置し、警告を出す。
    """
    out: list[SlideSpec] = []
    for s in story.slides:
        if len(s.items) <= per_slide:
            out.append(s)
            continue
        pos = 0
        sizes = even_chunks(len(s.items), per_slide)
        for k, size in enumerate(sizes):
            suffix = f"（{k + 1}/{len(sizes)}）"
            out.append(SlideSpec(s.title + suffix, s.items[pos:pos + size],
                                 s.script if k == 0 else ""))
            pos += size
    i = 0
    while i < len(out) - 1:  # 隣り合う奇数枚のスライドを統合して偶数にする
        a, b = len(out[i].items), len(out[i + 1].items)
        if a % 2 and b % 2 and a + b <= per_slide:
            out[i].items.extend(out[i + 1].items)
            out[i].script = "\n".join(t for t in (out[i].script, out[i + 1].script) if t)
            del out[i + 1]
        i += 1
    if log:
        for k, s in enumerate(out, 2):
            if len(s.items) % 2:
                log(f"  注意: 「{s.title}」は {len(s.items)} 枚のため、"
                    f"{2 if len(s.items) < 2 else 4} 枚分の枠に空きを残して配置します")
    story.slides = out
    return story


# --------------------------------------------------------------------------
# Claude による画像の読み取りとストーリー構成
# --------------------------------------------------------------------------

AI_MODEL = "claude-opus-5-5"

AI_SCHEMA = {
    "type": "object",
    "properties": {
        "title": {"type": "string", "description": "表紙のタイトル"},
        "subtitle": {"type": "string", "description": "表紙のサブタイトル (1 行)"},
        "script": {"type": "string", "description": "表紙の発表原稿"},
        "slides": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "title": {"type": "string", "description": "スライドのタイトル"},
                    "script": {"type": "string", "description": "このスライドの発表原稿"},
                    "items": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "scene": {"type": "integer", "description": "シーン番号 (1 始まり)"},
                                "title": {"type": "string", "description": "静止画のタイトル"},
                                "description": {"type": "string", "description": "静止画の説明"},
                            },
                            "required": ["scene", "title", "description"],
                            "additionalProperties": False,
                        },
                    },
                },
                "required": ["title", "script", "items"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["title", "subtitle", "script", "slides"],
    "additionalProperties": False,
}


def ai_prompt(video_name: str, n: int, per_slide: int, extra: str | None) -> str:
    return f"""上の {n} 枚の画像は、動画「{video_name}」から場面の切り替わりごとに切り出した静止画です（時系列順）。
画面に表示されている文字・図・操作内容を読み取り、この動画が何を説明・実演しているのかを理解したうえで、
内容の流れ（ストーリー）が伝わる PowerPoint スライドの構成を作ってください。

構成のルール:
- 1 枚のスライドに静止画を必ず 2 枚または 4 枚配置します（{'2 枚のみ' if per_slide == 2 else '3 枚や 1 枚は不可'}）。話のまとまり（段階・操作のステップ）ごとにスライドを分け、枚数を合わせるために重要度の低いシーンを省いて構いません。
- 静止画は時系列順に使い、各シーンは 1 回までしか使わないでください。内容がほぼ重複するシーンは省いて構いません。
- slides[].title: そのスライドで伝えたいこと（30 文字以内、体言止めまたは簡潔な文）。
- items[].title: その静止画で何が起きているか（20 文字以内）。
- items[].description: 画面から読み取れる具体的な内容（数値・項目名・操作結果など）を 45 文字以内で。
- title / subtitle: 動画全体の内容が分かる表紙のタイトルとサブタイトル。
- script / slides[].script: そのページを説明するときに読み上げる発表原稿（話し言葉の「です・ます」調、1 ページ 150〜300 文字程度）。静止画の番号に触れながら流れを説明してください。
- 画面に書かれていないことを推測で断定しないでください。すべて日本語で書いてください。
""" + (f"\n補足情報: {extra}\n" if extra else "")


def ai_story(scenes: list[Scene], video_name: str, per_slide: int, *,
             model: str = AI_MODEL, extra: str | None = None, log=print) -> Story:
    try:
        import anthropic
    except ImportError as e:
        raise RuntimeError("--ai には anthropic パッケージが必要です: pip install anthropic") from e

    content: list[dict] = []
    for i, sc in enumerate(scenes, 1):
        if sc.image is None:
            continue
        data = base64.standard_b64encode(encode_jpeg(sc.image, 1568, 80)).decode("ascii")
        content.append({"type": "text",
                        "text": f"シーン {i}（{fmt_time(sc.start)}–{fmt_time(sc.end)}）"})
        content.append({"type": "image",
                        "source": {"type": "base64", "media_type": "image/jpeg", "data": data}})
    content.append({"type": "text", "text": ai_prompt(video_name, len(scenes), per_slide, extra)})

    log(f"  Claude ({model}) で画像を読み取り中...")
    client = anthropic.Anthropic()
    with client.beta.messages.stream(
        model=model,
        max_tokens=32000,
        betas=["server-side-fallback-2026-07-01"],
        extra_body={"fallbacks": "default"},  # 拒否された場合はサーバー側で別モデルが応答
        output_config={"effort": "high",
                       "format": {"type": "json_schema", "schema": AI_SCHEMA}},
        messages=[{"role": "user", "content": content}],
    ) as stream:
        msg = stream.get_final_message()
    if msg.stop_reason == "refusal":
        raise RuntimeError("Claude が応答を拒否しました")
    if msg.stop_reason == "max_tokens":
        raise RuntimeError("Claude の応答が長すぎて途中で切れました")
    data = json.loads(next(b.text for b in msg.content if b.type == "text"))

    used: set[int] = set()
    slides = []
    for s in data["slides"]:
        items = []
        for it in s["items"]:
            k = int(it["scene"]) - 1
            if 0 <= k < len(scenes) and k not in used:
                used.add(k)
                items.append(_scene_item(scenes[k], it["title"], it["description"]))
        if items:
            slides.append(SlideSpec(s["title"], items, s.get("script", "")))
    if not slides:
        raise RuntimeError("Claude の応答からスライド構成を作れませんでした")
    return Story(title=data["title"], subtitle=data["subtitle"], slides=slides,
                 script=data.get("script", ""))


# ==========================================================================
# PowerPoint 生成
# ==========================================================================

DEFAULT_FONT = "Meiryo UI"
C_TEXT = RGBColor(0x22, 0x22, 0x22)
C_SUB = RGBColor(0x59, 0x59, 0x59)
C_ACCENT = RGBColor(0x00, 0x70, 0xC0)
C_LINE = RGBColor(0xC8, 0xCE, 0xD6)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SLIDE_W_169 = Inches(13.333)
SLIDE_H_169 = Inches(7.5)

# 静止画のタイトルの文字サイズ (1 スライドの枚数ごと)。18〜22pt
ITEM_TITLE_PT = {1: 22, 2: 22, 3: 18, 4: 18}
ITEM_TITLE_MIN_PT = 18
# 静止画の番号 (丸の中の数字) の文字サイズと、丸の直径の倍率
BADGE_PT = 18
BADGE_SCALE = 1.75
# 静止画の下の説明文の文字サイズ (左が基本。収まらないときだけ段階的に縮める)
#   rows=1: 2 枚の横並び → 18pt / rows=2: 4 枚の 2×2 → 12pt (画像を大きく保つため)
DESC_PT_STEPS = {1: (18, 16, 14), 2: (12, 11, 10)}
DESC_MAX_LINES = {1: 3, 2: 2}  # 1 枚あたりの説明文の最大行数


def _text_units(text: str) -> float:
    """全角 1・半角 0.55 として文字幅を見積もる."""
    return sum(0.55 if ord(ch) < 0x2E80 else 1.0 for ch in text)


def _count_lines(text: str, size_pt: float, width_emu) -> int:
    """width_emu の枠に size_pt の文字で text を書いたときのおおよその行数."""
    if not text:
        return 0
    per_line = max(1.0, (Emu(int(width_emu)).pt - 8) / size_pt)
    return sum(max(1, -(-int(_text_units(p) * 100) // int(per_line * 100)))
               for p in text.split("\n"))


def _set_font(run, size: float | None, *, bold=None, color=None, name=None) -> None:
    f = run.font
    run._r.get_or_add_rPr().set("lang", "ja-JP")  # 日本語として禁則処理させる
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = color
    if name:
        f.name = name
        rpr = run._r.get_or_add_rPr()  # 日本語 (East Asian) フォントも指定
        ea = rpr.find(qn("a:ea"))
        if ea is None:
            ea = rpr.makeelement(qn("a:ea"), {})
            rpr.append(ea)
        ea.set("typeface", name)


def _japanese_line_break(paragraph) -> None:
    """日本語の禁則処理 (句読点を行頭に置かない) と、英単語の途中で改行しない設定."""
    ppr = paragraph._p.get_or_add_pPr()
    ppr.set("eaLnBrk", "1")
    ppr.set("hangingPunct", "1")
    ppr.set("latinLnBrk", "0")


class Deck:
    """テンプレート (任意) を元にスライドを組み立てる."""

    def __init__(self, template: Path | None, quality: int = 85, footer: str | None = None):
        self.quality = quality
        self.footer = footer  # None: テンプレートのまま / "": 消す / 文字列: 置き換え
        self.templated = template is not None
        self.font = None if self.templated else DEFAULT_FONT
        self.extra_placeholders: list = []  # 日付・フッター・スライド番号 (テンプレートから複製)
        self.cover_subtitle = ""
        if template:
            self.prs = Presentation(str(template))
            self._absorb_template_slides()
        else:
            self.prs = Presentation()
            self.prs.slide_width, self.prs.slide_height = SLIDE_W_169, SLIDE_H_169
        self.W, self.H = self.prs.slide_width, self.prs.slide_height
        self.cover_layout = self._find_layout(cover=True)
        self.content_layout = self._find_layout(cover=False)

    # --- テンプレート解析 ---------------------------------------------
    def _absorb_template_slides(self) -> None:
        """テンプレート内の既存スライドから表紙の副題と共通要素を取り込み、スライド自体は削除する."""
        footer_types = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER}
        for slide in self.prs.slides:
            phs = list(slide.placeholders)
            types = {p.placeholder_format.type for p in phs}
            if not self.cover_subtitle and PP_PLACEHOLDER.CENTER_TITLE in types:
                for p in phs:
                    if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE and p.has_text_frame:
                        self.cover_subtitle = p.text_frame.text.strip()
            if not self.extra_placeholders and types & footer_types \
                    and PP_PLACEHOLDER.CENTER_TITLE not in types:
                self.extra_placeholders = [copy.deepcopy(p._element) for p in phs
                                           if p.placeholder_format.type in footer_types]
        sld_ids = self.prs.slides._sldIdLst
        for sld_id in list(sld_ids):
            self.prs.part.drop_rel(sld_id.rId)
            sld_ids.remove(sld_id)

    def _find_layout(self, cover: bool):
        layouts = list(self.prs.slide_layouts)

        def kinds(layout):
            return {p.placeholder_format.type for p in layout.placeholders}

        if not self.templated:
            return layouts[6]  # 既定テンプレートは白紙に自前で描く
        for lo in layouts:
            k = kinds(lo)
            if cover and PP_PLACEHOLDER.CENTER_TITLE in k:
                return lo
            if not cover and PP_PLACEHOLDER.TITLE in k and not k & {
                    PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.PICTURE,
                    PP_PLACEHOLDER.SUBTITLE}:
                return lo
        for lo in layouts:  # 「タイトルのみ」が無ければタイトル付きの何か
            if PP_PLACEHOLDER.TITLE in kinds(lo):
                return lo
        return layouts[-1]

    # --- 共通部品 -----------------------------------------------------
    def text(self, slide, left, top, width, height, text: str, size: float, *,
             bold=False, color=C_TEXT, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, wrap=True):
        box = slide.shapes.add_textbox(int(left), int(top), int(width), int(height))
        tf = box.text_frame
        tf.word_wrap = wrap
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(0.04)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        for i, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            _japanese_line_break(p)
            r = p.add_run()
            r.text = line
            _set_font(r, size, bold=bold, color=color, name=self.font)
        return box

    def picture(self, slide, img: np.ndarray, left, top, box_w, box_h, *, max_px: int,
                align_left=False):
        """アスペクト比を保って枠内に画像を貼る. 実際の (left, top, w, h) を返す."""
        h, w = img.shape[:2]
        scale = min(box_w / w, box_h / h)
        pw, ph = int(w * scale), int(h * scale)
        pl = int(left) if align_left else int(left + (box_w - pw) / 2)
        pt = int(top)
        pic = slide.shapes.add_picture(io.BytesIO(encode_jpeg(img, max_px, self.quality)),
                                       pl, pt, pw, ph)
        pic.line.color.rgb = C_LINE
        pic.line.width = Pt(0.75)
        return pl, pt, pw, ph

    def badge(self, slide, left, top, number: int, size):
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, int(left), int(top), int(size), int(size))
        shp.fill.solid()
        shp.fill.fore_color.rgb = C_ACCENT
        shp.line.fill.background()
        shp.shadow.inherit = False
        tf = shp.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(number)
        _set_font(r, BADGE_PT, bold=True, color=C_WHITE, name=self.font)

    def arrow(self, slide, x1, y, x2):
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, int(x1), int(y), int(x2), int(y))
        conn.line.color.rgb = C_ACCENT
        conn.line.width = Pt(2.25)
        ln = conn.line._get_or_add_ln()
        ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))

    @staticmethod
    def notes(slide, text: str, script: str = "") -> None:
        """ノート欄に書く。発表原稿があれば先頭に【発表原稿】、一覧はその後ろに【出典メモ】として置く."""
        if script:
            text = f"【発表原稿】\n{script}" + (f"\n\n【出典メモ】\n{text}" if text else "")
        slide.notes_slide.notes_text_frame.text = text

    # --- スライド ----------------------------------------------------
    def new_content_slide(self, title: str):
        """上部にタイトルを持つスライドを作り、(slide, 本文領域 left, top, width, height) を返す."""
        slide = self.prs.slides.add_slide(self.content_layout)
        margin = Inches(0.4)
        title_ph = next((p for p in slide.placeholders
                         if p.placeholder_format.type == PP_PLACEHOLDER.TITLE), None)
        if title_ph is not None:
            title_ph.text_frame.text = title
            top = title_ph.top + title_ph.height + Inches(0.15)
        else:
            self.text(slide, margin, Inches(0.2), self.W - margin * 2, Inches(0.65), title, 26,
                      bold=True, anchor=MSO_ANCHOR.MIDDLE)
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, margin, Inches(0.88),
                                         self.W - margin * 2, Inches(0.04))
            bar.fill.solid()
            bar.fill.fore_color.rgb = C_ACCENT
            bar.line.fill.background()
            bar.shadow.inherit = False
            top = Inches(1.05)
        for el in self.extra_placeholders:  # テンプレートの日付・フッター・ページ番号
            slide.shapes._spTree.append(copy.deepcopy(el))
        if self.footer is not None:
            for ph in list(slide.placeholders):
                if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                    if self.footer:
                        ph.text_frame.text = self.footer
                    else:
                        ph._element.getparent().remove(ph._element)
        bottom = self.H - Inches(0.45)
        if self.extra_placeholders:
            bottom = min(bottom, self.H - Inches(0.5))
        return slide, margin, top, self.W - margin * 2, bottom - top

    def cover(self, story: Story, info: VideoInfo, n_items: int, thumb: np.ndarray | None):
        slide = self.prs.slides.add_slide(self.cover_layout)
        meta = f"{info.path.name}（{fmt_time(info.duration)}・{n_items} シーン）"
        title_ph = next((p for p in slide.placeholders if p.placeholder_format.type in
                         (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)), None)
        sub_ph = next((p for p in slide.placeholders
                       if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE), None)
        if title_ph is not None:
            tf = title_ph.text_frame
            tf.text = story.title
            if story.subtitle:  # サブタイトルはタイトルの上に小さく
                p = tf.paragraphs[0]
                new_p = copy.deepcopy(p._p)
                p._p.addprevious(new_p)
                tf.paragraphs[0].runs[0].text = story.subtitle
                for r in tf.paragraphs[0].runs:
                    r.font.size = Pt(24)
            sub_lines = [self.cover_subtitle] if self.cover_subtitle else []
            sub_lines.append(meta if not self.cover_subtitle else "")
            if sub_ph is not None:
                sub_ph.text_frame.text = "\n".join(l for l in sub_lines if l)
            # 動画情報はノートへ (テンプレートの表紙デザインを崩さない)
            self.notes(slide, f"動画: {info.path.name}\n長さ: {fmt_time(info.duration)}\n"
                              f"作成日: {_dt.date.today():%Y-%m-%d}", story.script)
            return

        # テンプレート無し: 自前で描画
        m = Inches(0.6)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(2.75), self.W, Inches(0.08))
        bar.fill.solid()
        bar.fill.fore_color.rgb = C_ACCENT
        bar.line.fill.background()
        if story.subtitle:
            self.text(slide, m, Inches(0.8), self.W - m * 2, Inches(0.6), story.subtitle, 22,
                      color=C_SUB, anchor=MSO_ANCHOR.BOTTOM)
        self.text(slide, m, Inches(1.4), self.W - m * 2, Inches(1.3), story.title, 36,
                  bold=True, anchor=MSO_ANCHOR.BOTTOM)
        self.text(slide, m, Inches(3.0), Inches(6.5), Inches(1.2),
                  f"動画: {info.path.name}\n長さ: {fmt_time(info.duration)}　/　{n_items} シーン\n"
                  f"作成日: {_dt.date.today():%Y-%m-%d}", 16, color=C_SUB)
        if thumb is not None:
            self.picture(slide, thumb, Inches(7.6), Inches(3.3), Inches(5.2), Inches(3.6),
                         max_px=1280)
        if story.script:
            self.notes(slide, "", story.script)

    def overview(self, items: list[Item]):
        per_page = 24
        for page_start in range(0, len(items), per_page):
            chunk = items[page_start:page_start + per_page]
            label = "全体の流れ" + (f"（{page_start // per_page + 1}）" if len(items) > per_page else "")
            slide, left, top, width, height = self.new_content_slide(label)
            cols = 6 if len(chunk) > 12 else 4 if len(chunk) > 6 else 3
            rows = max(-(-len(chunk) // cols), 2)
            cw, ch = width / cols, height / rows
            for k, it in enumerate(chunk):
                r, c = divmod(k, cols)
                x, y = left + cw * c, top + ch * r
                if it.image is not None:
                    self.picture(slide, it.image, x + Inches(0.06), y, cw - Inches(0.12),
                                 ch - Inches(0.32), max_px=640)
                self.text(slide, x, y + ch - Inches(0.3), cw, Inches(0.28),
                          f"{page_start + k + 1}. {it.title or fmt_time(it.start)}", 10,
                          color=C_SUB, align=PP_ALIGN.CENTER)

    def story_slide(self, spec: SlideSpec, first_number: int):
        """上部にタイトル、本文に静止画 2 枚 (横並び) または 4 枚 (2×2) を配置する.

        各静止画の上に番号・タイトル (18〜22pt)・時刻、下に説明文 (2 枚: 18pt / 4 枚: 12pt) を置く。
        """
        slide, left, top, width, height = self.new_content_slide(spec.title)
        n = len(spec.items)
        cols, rows = (2, 1) if n <= 2 else (2, 2)  # 2 枚: 横並び / 4 枚: 2×2
        size = ITEM_TITLE_PT.get(n, ITEM_TITLE_MIN_PT)
        gap_x = Inches(0.5) if rows == 1 else Inches(0.3)
        gap_y = Inches(0.15)
        cw = (width - gap_x * (cols - 1)) / cols
        ch = (height - gap_y * (rows - 1)) / rows
        badge = Pt(BADGE_PT) * BADGE_SCALE  # 丸の直径 (2 桁の番号も収まる大きさ)
        title_h = max(Pt(size) * 1.5, badge + Pt(4))
        time_w = Inches(1.15)
        max_px = 1600 if rows == 1 else 1100

        # 説明文の文字サイズ: 基本 18pt。長くて収まらないときだけ 16pt → 14pt に縮める
        max_lines = DESC_MAX_LINES[rows]
        steps = DESC_PT_STEPS[rows]
        desc_pt, lines = steps[-1], 1
        for pt_ in steps:
            lines = max((_count_lines(it.description, pt_, cw) for it in spec.items), default=1)
            if lines <= max_lines:
                desc_pt = pt_
                break
        else:
            desc_pt = steps[-1]
        has_desc = any(it.description for it in spec.items)
        desc_h = (Pt(desc_pt) * 1.3 * lines + Inches(0.1)) if has_desc else 0
        ih = ch - title_h - Inches(0.05) - Inches(0.06) - desc_h

        if rows == 1:  # 横 1 列のときは、画像の高さに合わせて上下中央に寄せる
            ph_max = max((min(cw / it.image.shape[1], ih / it.image.shape[0]) * it.image.shape[0]
                          for it in spec.items if it.image is not None), default=ih)
            block = title_h + Inches(0.05) + ph_max + Inches(0.06) + desc_h
            top += max(0, (height - block) / 2) * 0.8

        placed = []
        for k, it in enumerate(spec.items):
            r, c = divmod(k, cols)
            x = left + (cw + gap_x) * c
            y = top + (ch + gap_y) * r
            # 静止画のタイトル行: 番号バッジ + タイトル + 時刻 (右端)
            self.badge(slide, x, y + (title_h - badge) / 2, first_number + k, badge)
            tx = x + badge + Inches(0.08)
            tw = cw - badge - Inches(0.08) - time_w
            t_size = size
            if it.title:  # 長いタイトルは 18pt まで縮めて 1 行に収める
                fit = int(Emu(int(tw)).pt / max(_text_units(it.title), 1))
                t_size = max(ITEM_TITLE_MIN_PT, min(size, fit))
            self.text(slide, tx, y, tw, title_h, it.title or f"シーン {first_number + k}",
                      t_size, bold=True, color=C_TEXT, anchor=MSO_ANCHOR.MIDDLE)
            self.text(slide, x + cw - time_w, y, time_w, title_h,
                      f"{fmt_time(it.start)}–{fmt_time(it.end)}", 10, color=C_SUB,
                      align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            # 静止画
            iy = y + title_h + Inches(0.05)
            if it.image is not None:
                pl, pt, pw, ph = self.picture(slide, it.image, x, iy, cw, ih, max_px=max_px,
                                              align_left=rows == 2)
            else:
                pl, pt, pw, ph = int(x), int(iy), int(cw), int(ih)
            # 静止画の下の説明文
            if it.description:
                self.text(slide, x, pt + ph + Inches(0.06), cw, desc_h, it.description,
                          desc_pt, color=C_TEXT)
            placed.append((pl, pt, pw, ph))

        if rows == 1:  # 横並びのときはストーリーの流れを矢印で示す
            l1, t1, w1, h1 = placed[0]
            if len(placed) > 1 and placed[1][0] - (l1 + w1) > Inches(0.25):
                self.arrow(slide, l1 + w1 + Inches(0.06), t1 + h1 / 2, placed[1][0] - Inches(0.06))

        self.notes(slide, "\n".join(
            f"[{first_number + k}] {fmt_time(it.start)}–{fmt_time(it.end)} {it.title}"
            + (f"\n    {it.description}" if it.description else "")
            for k, it in enumerate(spec.items)), spec.script)

    def save(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(path))


def build_presentation(info: VideoInfo, story: Story, *, template: Path | None = None,
                       overview: bool = False, quality: int = 85, footer: str | None = None):
    deck = Deck(template, quality, footer)
    items = story.items()
    deck.cover(story, info, len(items), items[-1].image if items else None)
    if overview and items:
        deck.overview(items)
    number = 1
    for spec in story.slides:
        deck.story_slide(spec, number)
        number += len(spec.items)
    return deck


# ==========================================================================
# CLI
# ==========================================================================

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="mv2sld",
        description="動画からシーンを切り出し、ストーリーが分かる PowerPoint (.pptx) を生成します。",
    )
    p.add_argument("videos", nargs="+", type=Path, help="入力動画ファイル (複数可)")
    p.add_argument("-o", "--output", type=Path,
                   help="出力 .pptx パス、またはフォルダ (省略時は動画と同じ場所に <動画名>.pptx)")

    g = p.add_argument_group("スライド構成")
    g.add_argument("--template", type=Path,
                   help="テンプレートの .pptx (フォルダを指定するとその中の最初の .pptx)")
    g.add_argument("--per-slide", type=int, choices=list(SLIDE_LAYOUTS), default=4,
                   help="1 スライドの静止画の最大枚数。2: 2 枚ずつ / 4: 4 枚と 2 枚 (既定: 4)")
    g.add_argument("--ai", action="store_true",
                   help="Claude で静止画の内容を読み取り、ストーリーとタイトルを構成する")
    g.add_argument("--ai-model", default=AI_MODEL, help=f"--ai で使うモデル (既定: {AI_MODEL})")
    g.add_argument("--ai-context", help="--ai に渡す補足情報 (動画の目的・対象者など)")
    g.add_argument("--story", type=Path,
                   help="ストーリー JSON から生成する (シーン検出・AI をスキップ)")
    g.add_argument("--save-story", type=Path, metavar="JSON",
                   help="ストーリーを JSON に保存する (--ai 使用時は既定で <出力名>.story.json)")
    g.add_argument("--title", help="表紙のタイトル (既定: 動画ファイル名 / AI の提案)")
    g.add_argument("--punctuation", choices=list(PUNCTUATION), default="comma",
                   help="句読点。comma: 「，」「．」 (既定) / touten: 「、」「。」")
    g.add_argument("--footer",
                   help="テンプレートのフッター文字を置き換える (\"\" で消す。既定: テンプレートのまま)")
    g.add_argument("--overview", action="store_true", help="「全体の流れ」(サムネイル一覧) スライドを追加")

    d = p.add_argument_group("シーン検出")
    d.add_argument("--mode", choices=["scene", "interval"], default="scene",
                   help="scene: 画面の変化でシーン分割 (既定) / interval: 一定間隔で切り出し")
    d.add_argument("--interval", type=float, default=10.0,
                   help="interval モードの切り出し間隔 [秒] (既定: 10)")
    d.add_argument("--threshold", type=float, default=0.08,
                   help="シーン切替とみなす画面変化率 0〜1 (既定: 0.08。小さいほどシーンが増える)")
    d.add_argument("--min-duration", type=float, default=2.0,
                   help="1 シーンの最短長さ [秒] (既定: 2)")
    d.add_argument("--max-scenes", type=int, default=24, help="シーン数の上限 (既定: 24)")
    d.add_argument("--min-scenes", type=int, default=4, help="シーン数の下限 (既定: 4)")
    d.add_argument("--sample-step", type=float, default=0.5,
                   help="解析時のサンプリング間隔 [秒] (既定: 0.5)")

    o = p.add_argument_group("その他")
    o.add_argument("--save-frames", type=Path, metavar="DIR",
                   help="切り出した静止画を JPEG としてこのフォルダにも保存する")
    o.add_argument("--quality", type=int, default=85, help="JPEG 品質 1〜100 (既定: 85)")
    o.add_argument("-q", "--quiet", action="store_true", help="進捗を表示しない")
    o.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def resolve_output(video: Path, output: Path | None, multiple: bool) -> Path:
    if output is None:
        return video.with_suffix(".pptx")
    if output.suffix.lower() == ".pptx" and not multiple:
        return output
    return output / f"{video.stem}.pptx"


def resolve_template(path: Path | None) -> Path | None:
    if path is None:
        return None
    if path.is_dir():
        found = sorted(f for f in path.glob("*.pptx") if not f.name.startswith("~$"))
        if not found:
            raise FileNotFoundError(f"テンプレート (.pptx) が見つかりません: {path}")
        return found[0]
    if not path.exists():
        raise FileNotFoundError(f"テンプレートが見つかりません: {path}")
    return path


def process(video: Path, out: Path, args, template: Path | None) -> Path:
    log = (lambda *a: None) if args.quiet else (lambda *a: print(*a, file=sys.stderr))
    log(f"▶ {video.name}")
    multiple = len(args.videos) > 1
    cap, info = open_video(video)
    try:
        if args.story:
            story = Story.from_json(args.story.read_text(encoding="utf-8"))
            for it in story.items():
                it.image = grab_frame(cap, info, it.time)
            log(f"  ストーリーを読み込みました: {args.story}")
        else:
            if args.mode == "interval":
                scenes = interval_scenes(info.duration, args.interval)
            else:
                times, smalls = sample_video(cap, info, args.sample_step, progress=not args.quiet)
                scenes = detect_scenes(
                    times, smalls, threshold=args.threshold, min_duration=args.min_duration,
                    max_scenes=args.max_scenes, min_scenes=args.min_scenes,
                    end_time=info.duration)
            log(f"  {len(scenes)} シーンを検出")
            grab_frames(cap, info, scenes)
            if args.ai:
                story = ai_story(scenes, video.name, args.per_slide, model=args.ai_model,
                                 extra=args.ai_context, log=log)
            else:
                story = auto_story(scenes, video.stem, args.per_slide)
    finally:
        cap.release()

    if args.title and not multiple:
        story.title = args.title
    story.title = story.title or video.stem
    story = normalize_story(story, args.per_slide, log=log)
    story = apply_punctuation(story, args.punctuation)

    story_path = args.save_story
    if story_path and multiple:
        story_path = story_path.parent / f"{video.stem}.story.json"
    if story_path is None and args.ai:
        story_path = out.with_suffix(".story.json")
    if story_path:
        story_path.parent.mkdir(parents=True, exist_ok=True)
        story_path.write_text(story.to_json(), encoding="utf-8")
        log(f"  ストーリーを保存: {story_path}")

    if args.save_frames:
        d = args.save_frames / video.stem if multiple else args.save_frames
        d.mkdir(parents=True, exist_ok=True)
        for i, it in enumerate(story.items(), 1):
            if it.image is not None:  # 日本語パス対応のため imwrite を使わない
                name = f"{i:03d}_{fmt_time(it.time).replace(':', '-')}.jpg"
                (d / name).write_bytes(encode_jpeg(it.image, 10**6, args.quality))
        log(f"  静止画を保存: {d}")

    deck = build_presentation(info, story, template=template, overview=args.overview,
                              quality=args.quality, footer=args.footer)
    deck.save(out)
    log(f"  保存しました: {out}")
    return out


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):  # 文字コード非対応のコンソールでも落ちないように
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.story and len(args.videos) > 1:
        parser.error("--story は動画 1 本のときだけ指定できます")
    try:
        template = resolve_template(args.template)
    except FileNotFoundError as e:
        parser.error(str(e))
    multiple = len(args.videos) > 1
    failed = 0
    for video in args.videos:
        try:
            process(video, resolve_output(video, args.output, multiple), args, template)
        except Exception as e:  # 1 本失敗しても残りは続ける
            failed += 1
            print(f"エラー: {video}: {e}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
