#!/usr/bin/env python3
"""mv2sld - 動画からシーンを切り出し、ストーリーが分かる PowerPoint スライドを生成する.

使い方:
    python mv2sld.py input.mp4                 # input.pptx を生成
    python mv2sld.py a.mp4 b.mp4 -o out/       # 複数動画をまとめて処理
    python mv2sld.py input.mp4 --layout 3x2 --max-scenes 30
    python mv2sld.py input.mp4 --mode interval --interval 10
"""

from __future__ import annotations

import argparse
import datetime as _dt
import sys
from dataclasses import dataclass, field
from pathlib import Path

import cv2
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

__version__ = "0.1.0"

# --------------------------------------------------------------------------
# シーン検出
# --------------------------------------------------------------------------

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
    # 静止フレームが無ければ動きが最小のもの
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

    # 2) 代表フレーム同士がほぼ同じ隣接シーンは統合 (A→B→A のような往復操作対策)
    def rep(j: int) -> int:
        e = bounds + [n]
        return _pick_stable(e[j], e[j + 1], motion, still)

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
        pick = _pick_stable(lo, hi, motion, still)
        scenes.append(Scene(
            start=times[lo],
            end=times[hi] if hi < n else end_time,
            frame_time=times[pick],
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


def grab_frames(cap: cv2.VideoCapture, info: VideoInfo, scenes: list[Scene]) -> None:
    """代表フレームをフル解像度で取得して Scene.image に格納する."""
    for s in scenes:
        cap.set(cv2.CAP_PROP_POS_FRAMES, int(round(s.frame_time * info.fps)))
        ok, frame = cap.read()
        if not ok:  # 末尾付近のシーク失敗対策
            cap.set(cv2.CAP_PROP_POS_MSEC, max(0.0, s.frame_time - 0.5) * 1000)
            ok, frame = cap.read()
        s.image = frame if ok else None


# --------------------------------------------------------------------------
# PowerPoint 生成
# --------------------------------------------------------------------------

FONT = "Meiryo UI"
C_TEXT = RGBColor(0x22, 0x22, 0x22)
C_SUB = RGBColor(0x66, 0x66, 0x66)
C_ACCENT = RGBColor(0x1F, 0x6F, 0xEB)
C_LINE = RGBColor(0xC8, 0xCE, 0xD6)
C_BG_BAR = RGBColor(0xE8, 0xEC, 0xF1)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN = Inches(0.45)


def fmt_time(sec: float) -> str:
    sec = max(0, int(round(sec)))
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def _set_font(run, size: float, *, bold=False, color=C_TEXT, name=FONT) -> None:
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    f.name = name
    rpr = run._r.get_or_add_rPr()  # 日本語 (East Asian) フォントも指定
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", name)


def add_text(slide, left, top, width, height, text: str, size: float, *,
             bold=False, color=C_TEXT, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        _set_font(r, size, bold=bold, color=color)
    return box


def _encode(img: np.ndarray, max_w: int, quality: int) -> "io.BytesIO":
    import io
    h, w = img.shape[:2]
    if w > max_w:
        img = cv2.resize(img, (max_w, int(h * max_w / w)), interpolation=cv2.INTER_AREA)
    ok, buf = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, quality])
    if not ok:
        raise RuntimeError("画像のエンコードに失敗しました")
    return io.BytesIO(buf.tobytes())


def add_picture_fit(slide, img: np.ndarray, left, top, box_w, box_h, *,
                    max_px: int, quality: int, border=True):
    """アスペクト比を保って枠内に中央配置で画像を貼る. 実際の (left, top, w, h) を返す."""
    h, w = img.shape[:2]
    scale = min(box_w / w, box_h / h)
    pw, ph = int(w * scale), int(h * scale)
    pl, pt = int(left + (box_w - pw) / 2), int(top + (box_h - ph) / 2)
    pic = slide.shapes.add_picture(_encode(img, max_px, quality), pl, pt, pw, ph)
    if border:
        pic.line.color.rgb = C_LINE
        pic.line.width = Pt(0.75)
    return pl, pt, pw, ph


def add_badge(slide, left, top, number: int, size=Inches(0.42)):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    shp.fill.solid()
    shp.fill.fore_color.rgb = C_ACCENT
    shp.line.fill.background()
    shp.shadow.inherit = False
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = str(number)
    _set_font(r, 13 if number < 100 else 10, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))


def add_arrow(slide, x1, y1, x2, y2):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    conn.line.color.rgb = C_ACCENT
    conn.line.width = Pt(2.25)
    ln = conn.line._get_or_add_ln()
    tail = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
    ln.append(tail)
    return conn


def add_timeline(slide, scenes_all: list[Scene], highlight: range, duration: float,
                 top=SLIDE_H - Inches(0.42)):
    """スライド下部に動画全体のタイムラインを描き、このスライドの範囲を強調表示."""
    left = MARGIN
    width = SLIDE_W - MARGIN * 2
    bar_h = Inches(0.1)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, bar_h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_BG_BAR
    bar.line.fill.background()
    bar.shadow.inherit = False
    if duration <= 0:
        return
    for i, s in enumerate(scenes_all):
        x = left + int(width * s.start / duration)
        w = max(Emu(Inches(0.03)), int(width * (s.end - s.start) / duration))
        if i in highlight:
            seg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, top, w, bar_h)
            seg.fill.solid()
            seg.fill.fore_color.rgb = C_ACCENT
            seg.line.fill.background()
            seg.shadow.inherit = False
    add_text(slide, left, top + bar_h, Inches(1), Inches(0.25), "00:00", 8, color=C_SUB)
    add_text(slide, left + width - Inches(1), top + bar_h, Inches(1), Inches(0.25),
             fmt_time(duration), 8, color=C_SUB, align=PP_ALIGN.RIGHT)


def _notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


@dataclass
class DeckOptions:
    cols: int = 2
    rows: int = 2
    title: str | None = None
    overview: bool = True
    img_px: int = 1600
    quality: int = 85


def build_presentation(info: VideoInfo, scenes: list[Scene], opts: DeckOptions) -> Presentation:
    prs = Presentation()
    prs.slide_width, prs.slide_height = SLIDE_W, SLIDE_H
    blank = prs.slide_layouts[6]
    title = opts.title or info.path.stem
    duration = info.duration

    # --- 表紙 -----------------------------------------------------------
    s = prs.slides.add_slide(blank)
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(2.6), SLIDE_W, Inches(0.08))
    band.fill.solid()
    band.fill.fore_color.rgb = C_ACCENT
    band.line.fill.background()
    add_text(s, MARGIN, Inches(1.2), SLIDE_W - MARGIN * 2, Inches(1.3), title, 36,
             bold=True, anchor=MSO_ANCHOR.BOTTOM)
    meta = (f"動画: {info.path.name}\n"
            f"長さ: {fmt_time(duration)}　/　{info.width}×{info.height}　/　{len(scenes)} シーン\n"
            f"作成日: {_dt.date.today():%Y-%m-%d}")
    add_text(s, MARGIN, Inches(2.9), SLIDE_W - MARGIN * 2, Inches(1.5), meta, 16, color=C_SUB)
    if scenes and scenes[0].image is not None:
        # 最後のシーン (= 結果) を表紙のサムネイルに
        add_picture_fit(s, scenes[-1].image, Inches(7.8), Inches(3.9), Inches(5.0), Inches(3.1),
                        max_px=1200, quality=opts.quality)

    # --- 全体の流れ (サムネイル一覧) -----------------------------------
    if opts.overview and scenes:
        n = len(scenes)
        per_page = 24
        for page_start in range(0, n, per_page):
            chunk = scenes[page_start:page_start + per_page]
            s = prs.slides.add_slide(blank)
            label = "全体の流れ" + (f" ({page_start // per_page + 1})" if n > per_page else "")
            add_text(s, MARGIN, Inches(0.25), Inches(8), Inches(0.6), label, 24, bold=True)
            cols = 6 if len(chunk) > 12 else 4 if len(chunk) > 6 else 3
            rows = -(-len(chunk) // cols)
            area_top, area_h = Inches(1.0), SLIDE_H - Inches(1.0) - Inches(0.7)
            cw = (SLIDE_W - MARGIN * 2) / cols
            ch = area_h / max(rows, 2 if cols == 3 else rows)
            for k, sc in enumerate(chunk):
                r, c = divmod(k, cols)
                x, y = MARGIN + cw * c, area_top + ch * r
                if sc.image is not None:
                    add_picture_fit(s, sc.image, x + Inches(0.08), y, cw - Inches(0.16),
                                    ch - Inches(0.3), max_px=640, quality=opts.quality)
                add_text(s, x, y + ch - Inches(0.3), cw, Inches(0.28),
                         f"{page_start + k + 1}.  {fmt_time(sc.start)}", 10, color=C_SUB,
                         align=PP_ALIGN.CENTER)
            add_timeline(s, scenes, range(page_start, page_start + len(chunk)), duration)
            _notes(s, "\n".join(f"{page_start + k + 1}. {fmt_time(sc.start)} - {fmt_time(sc.end)}"
                                for k, sc in enumerate(chunk)))

    # --- シーン詳細 (グリッド + 矢印でストーリーを表現) -------------
    per = opts.cols * opts.rows
    gap_x = Inches(0.55) if opts.cols > 1 else 0  # 矢印を入れる余白
    gap_y = Inches(0.15)
    area_top = Inches(0.95)
    area_bottom = SLIDE_H - Inches(0.6)
    cell_w = (SLIDE_W - MARGIN * 2 - gap_x * (opts.cols - 1)) / opts.cols
    cell_h = (area_bottom - area_top - gap_y * (opts.rows - 1)) / opts.rows
    cap_h = Inches(0.32)
    total_pages = -(-len(scenes) // per)

    for page, page_start in enumerate(range(0, len(scenes), per), 1):
        chunk = scenes[page_start:page_start + per]
        s = prs.slides.add_slide(blank)
        first, last = page_start + 1, page_start + len(chunk)
        head = f"シーン {first}" if first == last else f"シーン {first}–{last}"
        add_text(s, MARGIN, Inches(0.22), Inches(9), Inches(0.6), head, 24, bold=True)
        add_text(s, SLIDE_W - MARGIN - Inches(3.5), Inches(0.3), Inches(3.5), Inches(0.5),
                 f"{title}　{page}/{total_pages}", 11, color=C_SUB, align=PP_ALIGN.RIGHT)

        placed = []
        for k, sc in enumerate(chunk):
            r, c = divmod(k, opts.cols)
            x = MARGIN + (cell_w + gap_x) * c
            y = area_top + (cell_h + gap_y) * r
            if sc.image is not None:
                pl, pt, pw, ph = add_picture_fit(s, sc.image, x, y, cell_w, cell_h - cap_h,
                                                 max_px=opts.img_px, quality=opts.quality)
            else:
                pl, pt, pw, ph = int(x), int(y), int(cell_w), int(cell_h - cap_h)
            add_badge(s, pl - Inches(0.12), pt - Inches(0.12), page_start + k + 1)
            add_text(s, pl, pt + ph + Inches(0.02), pw, cap_h,
                     f"{fmt_time(sc.start)} – {fmt_time(sc.end)}　({sc.end - sc.start:.0f}秒)",
                     11, color=C_SUB)
            placed.append((pl, pt, pw, ph))

        # 読む順に矢印 (同じ行は横矢印、行送りは右端→次行左端へは描かず番号で示す)
        for k in range(len(placed) - 1):
            if (k + 1) % opts.cols == 0:
                continue
            l1, t1, w1, h1 = placed[k]
            l2, t2, w2, h2 = placed[k + 1]
            yy = int(t1 + h1 / 2)
            add_arrow(s, l1 + w1 + Inches(0.08), yy, l2 - Inches(0.08), yy)

        add_timeline(s, scenes, range(page_start, page_start + len(chunk)), duration)
        _notes(s, "\n".join(
            f"[{page_start + k + 1}] {fmt_time(sc.start)} - {fmt_time(sc.end)}: （説明を記入）"
            for k, sc in enumerate(chunk)))

    return prs


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def parse_layout(text: str) -> tuple[int, int]:
    try:
        c, r = (int(v) for v in text.lower().split("x"))
        if c < 1 or r < 1 or c * r > 12:
            raise ValueError
        return c, r
    except ValueError:
        raise argparse.ArgumentTypeError("--layout は 列x行 の形式で指定してください (例: 2x2, 3x2, 1x1)")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="mv2sld",
        description="動画からシーンを切り出し、ストーリーが分かる PowerPoint (.pptx) を生成します。",
    )
    p.add_argument("videos", nargs="+", type=Path, help="入力動画ファイル (複数可)")
    p.add_argument("-o", "--output", type=Path,
                   help="出力 .pptx パス、またはフォルダ (省略時は動画と同じ場所に <動画名>.pptx)")
    p.add_argument("--mode", choices=["scene", "interval"], default="scene",
                   help="scene: 画面の変化でシーン分割 (既定) / interval: 一定間隔で切り出し")
    p.add_argument("--interval", type=float, default=10.0,
                   help="interval モードの切り出し間隔 [秒] (既定: 10)")
    p.add_argument("--threshold", type=float, default=0.08,
                   help="シーン切替とみなす画面変化率 0〜1 (既定: 0.08。小さいほどシーンが増える)")
    p.add_argument("--min-duration", type=float, default=2.0,
                   help="1 シーンの最短長さ [秒] (既定: 2)")
    p.add_argument("--max-scenes", type=int, default=24, help="シーン数の上限 (既定: 24)")
    p.add_argument("--min-scenes", type=int, default=4, help="シーン数の下限 (既定: 4)")
    p.add_argument("--sample-step", type=float, default=0.5,
                   help="解析時のサンプリング間隔 [秒] (既定: 0.5)")
    p.add_argument("--layout", type=parse_layout, default=(2, 2),
                   help="1 スライドあたりの配置 列x行 (既定: 2x2)")
    p.add_argument("--title", help="表紙のタイトル (既定: 動画ファイル名)")
    p.add_argument("--no-overview", action="store_true", help="「全体の流れ」スライドを作らない")
    p.add_argument("--save-frames", type=Path, metavar="DIR",
                   help="切り出した静止画を JPEG としてこのフォルダにも保存する")
    p.add_argument("--quality", type=int, default=85, help="JPEG 品質 1〜100 (既定: 85)")
    p.add_argument("-q", "--quiet", action="store_true", help="進捗を表示しない")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def resolve_output(video: Path, output: Path | None, multiple: bool) -> Path:
    if output is None:
        return video.with_suffix(".pptx")
    if output.suffix.lower() == ".pptx" and not multiple:
        return output
    return output / f"{video.stem}.pptx"


def process(video: Path, out: Path, args) -> Path:
    log = (lambda *a: None) if args.quiet else (lambda *a: print(*a, file=sys.stderr))
    log(f"▶ {video.name}")
    cap, info = open_video(video)
    try:
        if args.mode == "interval":
            scenes = interval_scenes(info.duration, args.interval)
        else:
            times, smalls = sample_video(cap, info, args.sample_step, progress=not args.quiet)
            scenes = detect_scenes(
                times, smalls, threshold=args.threshold, min_duration=args.min_duration,
                max_scenes=args.max_scenes, min_scenes=args.min_scenes, end_time=info.duration)
        log(f"  {len(scenes)} シーンを検出")
        grab_frames(cap, info, scenes)
    finally:
        cap.release()

    if args.save_frames:
        d = args.save_frames / video.stem if len(args.videos) > 1 else args.save_frames
        d.mkdir(parents=True, exist_ok=True)
        for i, sc in enumerate(scenes, 1):
            if sc.image is not None:
                name = f"{i:03d}_{fmt_time(sc.frame_time).replace(':', '-')}.jpg"
                ok, buf = cv2.imencode(".jpg", sc.image, [cv2.IMWRITE_JPEG_QUALITY, args.quality])
                if ok:
                    (d / name).write_bytes(buf.tobytes())  # 日本語パス対応のため imwrite を使わない
        log(f"  静止画を保存: {d}")

    cols, rows = args.layout
    prs = build_presentation(info, scenes, DeckOptions(
        cols=cols, rows=rows, title=args.title if len(args.videos) == 1 else None,
        overview=not args.no_overview, quality=args.quality,
        img_px=1920 if cols * rows == 1 else 1280 if cols * rows <= 4 else 960))
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    log(f"  保存しました: {out}")
    return out


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):  # 文字コード非対応のコンソールでも落ちないように
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    args = build_parser().parse_args(argv)
    multiple = len(args.videos) > 1
    failed = 0
    for video in args.videos:
        try:
            process(video, resolve_output(video, args.output, multiple), args)
        except Exception as e:  # 1 本失敗しても残りは続ける
            failed += 1
            print(f"エラー: {video}: {e}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
