# mv2sld — Movie to Slides

動画ファイルから場面の切り替わりを自動で検出して静止画を切り出し、
**ストーリー（流れ）が分かる構成の PowerPoint (.pptx)** を生成するツールです。

画面操作の録画、デモ動画、講義動画などを、資料・報告書・手順書に貼りやすい形に変換できます。

## 生成されるスライド

| スライド | 内容 |
|---|---|
| 表紙 | タイトル、動画名、長さ、解像度、シーン数、作成日、最終シーンのサムネイル |
| 全体の流れ | 全シーンのサムネイル一覧（番号・開始時刻付き）で、動画全体を一目で把握 |
| シーン詳細 | 1 枚に 2×2（変更可）で静止画を配置。番号バッジ、シーン間の矢印、時間範囲、動画全体の中での位置を示すタイムライン |

各スライドのノート欄には、シーンごとの時刻と「（説明を記入）」の欄が入っているので、
そのまま説明文を書き足して発表用資料にできます。

## シーン検出のしくみ

1. 0.5 秒ごとにフレームを縮小・グレースケール化して解析
2. シーン開始時点の画面と比べて、一定の割合（既定 8%）以上の画素が変化したら「場面転換」と判定
   - マウスカーソルの移動のような小さな変化は無視
   - アニメーション中は、画面が落ち着くまで待ってから区切る
3. 各シーンの代表画像として **操作が終わって画面が静止した直後のフレーム** を採用
   （画面操作の録画では、操作の「結果」が写った画面が最も分かりやすいため）
4. 内容がほぼ同じ隣接シーンは統合。シーン数が上限を超えるときは、変化の小さい切り替わりから順に統合

## 必要なもの

- Python 3.9 以上
- Windows / macOS / Linux（PowerPoint のインストールは不要です）

## インストール

```bash
git clone https://github.com/<your-account>/mv2sld.git
cd mv2sld
pip install -r requirements.txt
```

`mv2sld` コマンドとして使いたい場合は、代わりに次を実行します。

```bash
pip install .
```

## 使い方

```bash
# 基本: input.mp4 と同じ場所に input.pptx を作成
python mv2sld.py input.mp4

# 出力先を指定
python mv2sld.py input.mp4 -o report.pptx

# 複数の動画をまとめて変換（フォルダ out/ に動画ごとの pptx を出力）
python mv2sld.py *.mp4 -o out/

# 1 スライドに 3 列×2 行で配置し、最大 30 シーン
python mv2sld.py input.mp4 --layout 3x2 --max-scenes 30

# 1 スライド 1 枚の大きな画像で
python mv2sld.py input.mp4 --layout 1x1

# 場面転換ではなく 10 秒おきに切り出す
python mv2sld.py input.mp4 --mode interval --interval 10

# 切り出した静止画（JPEG）もフォルダに保存
python mv2sld.py input.mp4 --save-frames frames/
```

### 主なオプション

| オプション | 既定値 | 説明 |
|---|---|---|
| `-o, --output` | 動画と同じ場所 | 出力 .pptx のパス、またはフォルダ |
| `--mode` | `scene` | `scene`: 場面転換で分割 / `interval`: 一定間隔で切り出し |
| `--interval` | `10` | interval モードの間隔（秒） |
| `--threshold` | `0.08` | 場面転換とみなす画面変化率（0〜1）。**小さくするとシーンが増え**、大きくすると減る |
| `--min-duration` | `2` | 1 シーンの最短の長さ（秒） |
| `--max-scenes` | `24` | シーン数の上限 |
| `--min-scenes` | `4` | シーン数の下限（足りないときは長いシーンを分割） |
| `--layout` | `2x2` | 1 スライドあたりの配置（列x行）。`1x1`、`3x2` など |
| `--title` | 動画ファイル名 | 表紙のタイトル |
| `--no-overview` | — | 「全体の流れ」スライドを作らない |
| `--save-frames DIR` | — | 切り出した静止画を JPEG でも保存 |
| `--quality` | `85` | JPEG 品質（ファイルサイズを小さくしたいときは下げる） |
| `-q, --quiet` | — | 進捗を表示しない |

`python mv2sld.py --help` で一覧を表示できます。

### うまく切り出せないとき

- **シーンが多すぎる / 似た画像が続く** → `--threshold 0.15` のように値を上げる、または `--max-scenes` を減らす
- **重要な場面が抜ける** → `--threshold 0.04` のように値を下げる、`--max-scenes` を増やす
- **動きの多い実写動画** → `--mode interval` のほうが安定することがあります

## 開発

```bash
pip install -e ".[dev]"
pytest
```

テストでは合成動画を生成して、シーン検出と pptx 生成を確認しています。
GitHub Actions で Windows / Ubuntu 上のテストが自動実行されます。

## ライセンス

[MIT License](LICENSE)
