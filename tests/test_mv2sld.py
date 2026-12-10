"""合成動画 (色の異なる画面が切り替わる) を作り、シーン検出と pptx 生成を確認する."""

import json
from pathlib import Path

import cv2
import numpy as np
import pytest
from pptx import Presentation
from pptx.util import Pt

import mv2sld

FPS = 10
SEGMENTS = [  # (秒数, BGR 色)
    (4, (40, 40, 200)),
    (4, (40, 200, 40)),
    (4, (200, 40, 40)),
    (4, (220, 220, 220)),
    (4, (30, 30, 30)),
]


@pytest.fixture
def video(tmp_path: Path) -> Path:
    path = tmp_path / "テスト動画.avi"
    w, h = 320, 180
    writer = cv2.VideoWriter(str(path), cv2.VideoWriter_fourcc(*"MJPG"), FPS, (w, h))
    assert writer.isOpened()
    for sec, color in SEGMENTS:
        for i in range(sec * FPS):
            frame = np.full((h, w, 3), color, np.uint8)
            # 小さな動き (カーソル相当) はシーン切替とみなさないこと
            cv2.circle(frame, (20 + i % 30, 20), 3, (255, 255, 255), -1)
            writer.write(frame)
    writer.release()
    return path


@pytest.fixture
def template(tmp_path: Path) -> Path:
    """表紙スライドとフッター付きスライドを含む 16:9 のテンプレート."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    cover = prs.slides.add_slide(prs.slide_layouts[0])
    cover.shapes.title.text = "テンプレートの表紙"
    cover.placeholders[1].text = "テスト大学 テスト研究室"
    prs.slides.add_slide(prs.slide_layouts[5])
    path = tmp_path / "tpl" / "template.pptx"
    path.parent.mkdir()
    prs.save(str(path))
    return path


def _detect(video: Path, **kw):
    cap, info = mv2sld.open_video(video)
    times, smalls = mv2sld.sample_video(cap, info, 0.5, progress=False)
    params = dict(threshold=0.08, min_duration=1.0, max_scenes=24, min_scenes=1,
                  end_time=info.duration)
    params.update(kw)
    scenes = mv2sld.detect_scenes(times, smalls, **params)
    cap.release()
    return scenes


def test_detect_scenes(video: Path):
    scenes = _detect(video)
    assert len(scenes) == len(SEGMENTS)
    for sc, expected in zip(scenes, [0, 4, 8, 12, 16]):
        assert abs(sc.start - expected) <= 0.6
        assert sc.start <= sc.frame_time < sc.end


def test_max_scenes(video: Path):
    assert len(_detect(video, max_scenes=3)) == 3


def test_interval_scenes():
    scenes = mv2sld.interval_scenes(25, 10)
    assert [(s.start, s.end) for s in scenes] == [(0, 10), (10, 20), (20, 25)]


@pytest.mark.parametrize("n,per,expected", [
    (4, 4, [4]), (6, 4, [4, 2]), (10, 4, [4, 4, 2]), (16, 4, [4, 4, 4, 4]), (6, 2, [2, 2, 2]),
])
def test_even_chunks(n, per, expected):
    assert mv2sld.even_chunks(n, per) == expected


def test_make_even_drops_least_changed_scene():
    scenes = [mv2sld.Scene(start=i, end=i + 1, frame_time=i, score=s)
              for i, s in enumerate([1.0, 0.5, 0.1, 0.9, 0.7])]
    kept = mv2sld.make_even(scenes)
    assert len(kept) == 4
    assert [s.score for s in kept] == [1.0, 0.5, 0.9, 0.7]


def _items(n):
    return [mv2sld.Item(time=i, start=i, end=i + 1, title=f"t{i}") for i in range(n)]


def test_normalize_story_makes_even_slides():
    story = mv2sld.Story("T", "", [
        mv2sld.SlideSpec("多すぎ", _items(6)),
        mv2sld.SlideSpec("1枚だけ", _items(1)),
        mv2sld.SlideSpec("3枚", _items(3)),
        mv2sld.SlideSpec("ちょうど", _items(2)),
    ])
    out = mv2sld.normalize_story(story, 4)
    assert [len(s.items) for s in out.slides] == [4, 2, 4, 2]


def test_story_json_roundtrip():
    story = mv2sld.Story("表紙", "副題", [mv2sld.SlideSpec("見出し", _items(3), "原稿")],
                         script="表紙の原稿")
    again = mv2sld.Story.from_json(story.to_json())
    assert again.title == "表紙" and again.subtitle == "副題"
    assert again.script == "表紙の原稿" and again.slides[0].script == "原稿"
    assert [i.title for i in again.items()] == ["t0", "t1", "t2"]


def _picture_count(slide):
    return sum(1 for sh in slide.shapes if sh.shape_type == 13)  # PICTURE


@pytest.mark.parametrize("per", [2, 4])
def test_cli_creates_pptx(video: Path, tmp_path: Path, per: int):
    out = tmp_path / "out.pptx"
    frames = tmp_path / "frames"
    rc = mv2sld.main([str(video), "-o", str(out), "--per-slide", str(per),
                      "--min-scenes", "1", "--save-frames", str(frames), "-q"])
    assert rc == 0 and out.exists()
    prs = Presentation(str(out))
    slides = list(prs.slides)
    # 表紙 + 詳細スライド。5 シーンは偶数にそろえるため 1 つ省かれ、各スライド 2 枚か 4 枚
    counts = [_picture_count(s) for s in slides[1:]]
    assert sum(counts) == len(SEGMENTS) - 1
    assert all(c in (2, 4) and c <= per for c in counts)
    assert len(list(frames.glob("*.jpg"))) == len(SEGMENTS) - 1


def test_template_and_story(video: Path, template: Path, tmp_path: Path):
    story_path = tmp_path / "story.json"
    story_path.write_text(json.dumps({
        "title": "合成動画の説明", "subtitle": "テスト", "script": "表紙の原稿、です。",
        "slides": [
            {"title": "前半", "script": "前半の原稿です。", "items": [
                {"time": 2, "start": 0, "end": 4, "title": "赤い画面", "description": "説明1"},
                {"time": 6, "start": 4, "end": 8, "title": "緑の画面", "description": "説明2"}]},
            {"title": "後半", "items": [
                {"time": 10, "start": 8, "end": 12, "title": "青い画面", "description": "説明3"},
                {"time": 14, "start": 12, "end": 16, "title": "白い画面", "description": ""},
                {"time": 18, "start": 16, "end": 20, "title": "黒い画面", "description": ""},
                {"time": 19, "start": 16, "end": 20, "title": "最後の画面", "description": ""}]},
        ]}, ensure_ascii=False), encoding="utf-8")
    out = tmp_path / "out.pptx"
    rc = mv2sld.main([str(video), "-o", str(out), "--template", str(template.parent),
                      "--story", str(story_path), "-q"])
    assert rc == 0
    prs = Presentation(str(out))
    slides = list(prs.slides)
    assert len(slides) == 3  # テンプレートの既存スライドは残さない
    assert slides[0].shapes.title.text_frame.text.endswith("合成動画の説明")
    assert "テスト研究室" in slides[0].placeholders[1].text_frame.text  # 所属を引き継ぐ
    assert slides[1].shapes.title.text == "前半"
    assert slides[2].shapes.title.text == "後半"
    assert [_picture_count(s) for s in slides[1:]] == [2, 4]
    texts = [sh.text_frame.text for sh in slides[1].shapes if sh.has_text_frame]
    assert "赤い画面" in texts
    # 静止画の下の説明文は 18pt
    desc = next(sh for sh in slides[1].shapes if sh.has_text_frame and sh.text_frame.text == "説明1")
    assert desc.text_frame.paragraphs[0].runs[0].font.size.pt == 18
    # 丸の中の番号は 18pt
    ovals = [sh for s in slides[1:] for sh in s.shapes
             if sh.shape_type == 1 and sh.has_text_frame and sh.text_frame.text.isdigit()]
    assert [sh.text_frame.text for sh in ovals] == ["1", "2", "3", "4", "5", "6"]
    assert all(sh.text_frame.paragraphs[0].runs[0].font.size.pt == 18 for sh in ovals)
    # 4 枚配置のスライドでは 12pt
    desc4 = next(sh for sh in slides[2].shapes if sh.has_text_frame and sh.text_frame.text == "説明3")
    assert desc4.text_frame.paragraphs[0].runs[0].font.size.pt == 12
    # 静止画のタイトルは 18〜22pt
    for s in slides[1:]:
        for sh in s.shapes:
            if sh.has_text_frame and sh.text_frame.text in {"赤い画面", "緑の画面", "青い画面",
                                                             "白い画面", "黒い画面", "最後の画面"}:
                size = sh.text_frame.paragraphs[0].runs[0].font.size.pt
                assert 18 <= size <= 22
    # ノート欄: 先頭に発表原稿、その後ろに静止画の一覧 (出典メモ) を置く (句読点も統一)
    notes = [s.notes_slide.notes_text_frame.text for s in slides]
    assert notes[0].startswith("【発表原稿】\n表紙の原稿，です．\n\n【出典メモ】\n動画:")
    assert notes[1].startswith("【発表原稿】\n前半の原稿です．\n\n【出典メモ】\n[1] ")
    assert "説明1" in notes[1]
    assert notes[2].startswith("[3] ")
    assert "【発表原稿】" not in notes[2]  # 原稿の無いスライドは一覧だけ


def test_missing_template(video: Path, tmp_path: Path):
    with pytest.raises(SystemExit):
        mv2sld.main([str(video), "--template", str(tmp_path / "nothing.pptx")])


def test_ai_story_parses_response(monkeypatch):
    """Claude API の応答 (構造化出力) からストーリーを組み立てる処理を、通信なしで確認する."""
    import sys
    import types

    payload = {
        "title": "表紙", "subtitle": "副題", "script": "表紙の原稿",
        "slides": [
            {"title": "前半", "script": "前半の原稿", "items": [
                {"scene": 1, "title": "A", "description": "a"},
                {"scene": 2, "title": "B", "description": "b"}]},
            {"title": "後半", "script": "", "items": [
                {"scene": 3, "title": "C", "description": "c"},
                {"scene": 3, "title": "重複", "description": ""},  # 重複は除外される
                {"scene": 99, "title": "範囲外", "description": ""}]},
        ]}
    captured = {}

    class FakeStream:
        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

        def get_final_message(self):
            block = types.SimpleNamespace(type="text", text=json.dumps(payload))
            return types.SimpleNamespace(stop_reason="end_turn", content=[block])

    class FakeMessages:
        def stream(self, **kwargs):
            captured.update(kwargs)
            return FakeStream()

    class FakeClient:
        def __init__(self):
            self.beta = types.SimpleNamespace(messages=FakeMessages())

    monkeypatch.setitem(sys.modules, "anthropic", types.SimpleNamespace(Anthropic=FakeClient))
    img = np.zeros((90, 160, 3), np.uint8)
    scenes = [mv2sld.Scene(start=i * 4, end=i * 4 + 4, frame_time=i * 4 + 2, image=img)
              for i in range(3)]
    story = mv2sld.ai_story(scenes, "video.mp4", 4, log=lambda *a: None)

    assert story.title == "表紙"
    assert [s.title for s in story.slides] == ["前半", "後半"]
    assert [i.title for i in story.items()] == ["A", "B", "C"]
    assert story.script == "表紙の原稿" and story.slides[0].script == "前半の原稿"
    assert captured["model"] == mv2sld.AI_MODEL
    images = [c for c in captured["messages"][0]["content"] if c["type"] == "image"]
    assert len(images) == 3


def test_apply_punctuation():
    story = mv2sld.Story("表紙、題。", "副題、", [mv2sld.SlideSpec("見出し。", [
        mv2sld.Item(time=0, start=0, end=1, title="画像、A", description="道示12.2.5と照合、範囲内。")])])
    mv2sld.apply_punctuation(story, "comma")
    assert story.title == "表紙，題．" and story.subtitle == "副題，"
    assert story.slides[0].title == "見出し．"
    assert story.items()[0].description == "道示12.2.5と照合，範囲内．"  # 半角の . はそのまま
    mv2sld.apply_punctuation(story, "touten")
    assert story.items()[0].description == "道示12.2.5と照合、範囲内。"
