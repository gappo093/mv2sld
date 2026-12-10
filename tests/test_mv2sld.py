"""合成動画 (色の異なる画面が切り替わる) を作り、シーン検出と pptx 生成を確認する."""

from pathlib import Path

import cv2
import numpy as np
import pytest
from pptx import Presentation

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


def test_detect_scenes(video: Path):
    cap, info = mv2sld.open_video(video)
    times, smalls = mv2sld.sample_video(cap, info, 0.5, progress=False)
    scenes = mv2sld.detect_scenes(times, smalls, threshold=0.08, min_duration=1.0,
                                  max_scenes=24, min_scenes=1, end_time=info.duration)
    cap.release()
    assert len(scenes) == len(SEGMENTS)
    for sc, expected in zip(scenes, [0, 4, 8, 12, 16]):
        assert abs(sc.start - expected) <= 0.6
        assert sc.start <= sc.frame_time < sc.end


def test_max_scenes(video: Path):
    cap, info = mv2sld.open_video(video)
    times, smalls = mv2sld.sample_video(cap, info, 0.5, progress=False)
    cap.release()
    scenes = mv2sld.detect_scenes(times, smalls, threshold=0.08, min_duration=1.0,
                                  max_scenes=3, min_scenes=1, end_time=info.duration)
    assert len(scenes) == 3


def test_interval_scenes():
    scenes = mv2sld.interval_scenes(25, 10)
    assert [(s.start, s.end) for s in scenes] == [(0, 10), (10, 20), (20, 25)]


@pytest.mark.parametrize("layout", ["2x2", "1x1", "3x2"])
def test_cli_creates_pptx(video: Path, tmp_path: Path, layout: str):
    out = tmp_path / "out.pptx"
    frames = tmp_path / "frames"
    rc = mv2sld.main([str(video), "-o", str(out), "--layout", layout,
                      "--min-scenes", "1", "--save-frames", str(frames), "-q"])
    assert rc == 0 and out.exists()
    prs = Presentation(str(out))
    cols, rows = (int(v) for v in layout.split("x"))
    per = cols * rows
    # 表紙 + 全体の流れ + 詳細スライド
    assert len(prs.slides) == 2 + -(-len(SEGMENTS) // per)
    assert len(list(frames.glob("*.jpg"))) == len(SEGMENTS)


def test_bad_layout():
    with pytest.raises(SystemExit):
        mv2sld.main(["x.mp4", "--layout", "abc"])
