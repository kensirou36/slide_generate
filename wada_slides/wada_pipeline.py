"""
和田歯科 勉強会スライド自動生成 v2
動画からスライド画像と音声解説テキストを抽出し、2カラムPPTXを生成

使い方: python wada_pipeline.py 動画ファイル.mp4

必要ライブラリ:
  pip install google-genai python-pptx opencv-python
"""

import os
import sys
import json
import time
import re
import platform
from pathlib import Path
from datetime import datetime

try:
    import numpy as np
    _NUMPY_AVAILABLE = True
except ImportError:
    _NUMPY_AVAILABLE = False

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# ========== 設定 ==========
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
CLINIC_NAME    = "和田歯科クリニック"
OUTPUT_DIR     = Path("./output_slides")
FRAMES_DIR     = OUTPUT_DIR / "frames"
GEMINI_MODEL       = "gemini-3.1-flash-lite"       # GA 2026/05/07・2.5Flash相当の精度
GEMINI_FALLBACKS   = [                             # 順番にフォールバック
    "gemini-2.5-flash-lite",
    "gemini-2.5-flash",
    "gemini-1.5-flash",
]
MAX_FILE_SIZE_GB   = 3.0
MAX_DURATION_HOURS  = 4.0
NUM_CHUNKS          = 6
SLIDES_PER_CHUNK    = 999
INTER_CHUNK_WAIT_SEC = 30
MASK_TOP_PX        = 225
MASK_BOTTOM_PX     = 85
COMPRESS_BEFORE_UPLOAD = False
COMPRESS_RESOLUTION    = 720
COMPRESS_CRF           = 28
COMPRESS_AUDIO_KBPS    = 64
# ==========================

# OS別フォント（Windows: 游ゴシック / macOS: ヒラギノ）
if platform.system() == "Windows":
    FONT_BOLD    = "Yu Gothic Bold"
    FONT_REGULAR = "Yu Gothic"
    FONT_LATIN   = "Arial"
else:
    FONT_BOLD    = "Hiragino Sans W6"
    FONT_REGULAR = "Hiragino Sans W3"
    FONT_LATIN   = "Arial"


# ──────────────────────────────────────────
# 1. ファイルサイズ確認
# ──────────────────────────────────────────

def check_file_size(video_path: str):
    size_gb = Path(video_path).stat().st_size / (1024 ** 3)
    print(f"      ファイルサイズ: {size_gb:.2f} GB")
    if size_gb > MAX_FILE_SIZE_GB:
        raise ValueError(
            f"ファイルが大きすぎます ({size_gb:.2f} GB)。"
            f"Gemini Files API の上限は {MAX_FILE_SIZE_GB} GB です。"
            "動画を圧縮するか、分割してください。"
        )


def check_video_duration(video_path: str):
    """動画の尺が MAX_DURATION_HOURS 以内か確認"""
    try:
        import cv2
        cap = cv2.VideoCapture(video_path)
        fps        = cap.get(cv2.CAP_PROP_FPS) or 30.0
        frame_count= cap.get(cv2.CAP_PROP_FRAME_COUNT)
        cap.release()
        duration_h = frame_count / fps / 3600
        print(f"      動画の長さ: {duration_h:.2f} 時間 ({duration_h*60:.0f} 分)")
        if duration_h > MAX_DURATION_HOURS:
            raise ValueError(
                f"動画が長すぎます ({duration_h:.2f} 時間)。"
                f"最大 {MAX_DURATION_HOURS} 時間までの動画に対応しています。"
            )
    except ImportError:
        pass


def _get_ffmpeg_exe() -> str | None:
    """ffmpeg の実行ファイルパスを返す。見つからなければ None。"""
    import shutil
    exe = shutil.which("ffmpeg")
    if exe:
        return exe
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except ImportError:
        pass
    return None


def compress_video(video_path: str) -> str:
    import subprocess

    if not COMPRESS_BEFORE_UPLOAD:
        return video_path

    ffmpeg_exe = _get_ffmpeg_exe()
    if not ffmpeg_exe:
        print("      [スキップ] ffmpeg が見つかりません。圧縮なしでアップロードします。")
        return video_path

    input_path = Path(video_path)
    OUTPUT_DIR.mkdir(exist_ok=True)
    compressed_path = OUTPUT_DIR / "_compressed_input.mp4"

    if compressed_path.exists():
        print(f"      圧縮済みファイルが見つかりました。スキップします: {compressed_path.name}")
        return str(compressed_path)

    print(f"      動画を圧縮中 (720p / CRF{COMPRESS_CRF} / 音声{COMPRESS_AUDIO_KBPS}k)...")

    cmd = [
        ffmpeg_exe, "-y",
        "-i", str(input_path),
        "-vf", f"scale=-2:{COMPRESS_RESOLUTION}",
        "-c:v", "libx264", "-crf", str(COMPRESS_CRF),
        "-c:a", "aac", "-b:a", f"{COMPRESS_AUDIO_KBPS}k",
        str(compressed_path)
    ]

    result = subprocess.run(cmd, capture_output=True, text=True, errors="replace")

    if result.returncode != 0:
        print(f"      [警告] 圧縮に失敗しました。元のファイルを使います。")
        return video_path

    original_gb   = input_path.stat().st_size / (1024 ** 3)
    compressed_gb = compressed_path.stat().st_size / (1024 ** 3)
    reduction     = (1 - compressed_gb / original_gb) * 100
    print(f"      {original_gb:.2f} GB → {compressed_gb:.2f} GB ({reduction:.0f}% 削減)")

    return str(compressed_path)


# ──────────────────────────────────────────
# 2. Gemini で動画解析（45分チャンク分割）
# ──────────────────────────────────────────

GEMINI_PROMPT_LAYOUT = """Zoom録画の歯科講義動画です。以下のJSONのみ出力してください（マークダウン不要）。

{"title":"講義全体のタイトル（必ず日本語で）","layout":{"slide_top_ratio":0.0,"slide_bottom_ratio":1.0,"slide_left_ratio":0.0,"slide_right_ratio":1.0}}

【layoutの決め方】画面上に表示されているスライド本体（白背景にテキスト・図がある領域）だけを囲む比率を0.0〜1.0で指定する。以下のUI要素は必ず除外すること:
- 上部: Zoomギャラリービュー（参加者カメラ映像の帯）→ slide_top_ratio を下端に合わせる
- 下部: Windowsタスクバー（画面最下部の帯、高さ約3〜5%）→ slide_bottom_ratio を上端に合わせる
- 下部: Zoomツールバー（ミュート・カメラ・画面共有ボタンの帯）→ タスクバーと合わせて除外
- 右部: Zoomチャット・参加者サイドパネル → slide_right_ratio を左端に合わせる
UI要素が一切なければ全フィールドをデフォルト値(0.0/1.0)のまま。"""


def _build_narration_prompt(slides: list) -> str:
    slide_lines = "\n".join(
        f"{s.get('number', i+1)}: {s.get('time_start','00:00:00')}～{s.get('time_end','00:00:00')}"
        for i, s in enumerate(slides)
    )
    return f"""Zoom録画の歯科講義動画です。各時間帯の画面タイトルと音声内容を以下のJSONのみ出力してください（マークダウン不要）。

{{"slides":[{{"number":1,"title":"この区間の画面に表示されているタイトル（必ず日本語で）","narration":"500字以内・だ・である調"}}]}}

スライド一覧:
{slide_lines}

ルール: numberは上記と一致させる。各time_start～time_endの音声のみ要約する。専門用語は正確に。タイトル・ナレーションは必ず日本語で回答すること。"""


def _seconds_to_hms(sec: float) -> str:
    sec = int(sec)
    return f"{sec//3600:02d}:{(sec%3600)//60:02d}:{sec%60:02d}"


_RETRY_MAX          = 2
_RETRY_MAX_429      = 3
_RETRY_WAIT_SEC     = 30
_RETRY_WAIT_429_SEC = 60

_RETRYABLE_KEYWORDS = (
    "503", "429",
    "unavailable", "resource_exhausted", "overloaded",
    "high demand", "try again", "server error",
    "serviceexception", "internalservererror",
)

_RETRYABLE_TYPES = (
    "ServiceUnavailable", "ResourceExhausted", "InternalServerError",
    "ServerError", "RetryError", "TooManyRequests",
    "GoogleAPICallError",
)


def _repair_truncated_json(text: str) -> str:
    title = ""
    title_m = re.search(r'"title"\s*:\s*"((?:[^"\\]|\\.)*)"', text)
    if title_m:
        try:
            title = json.loads(f'"{title_m.group(1)}"')
        except Exception:
            title = title_m.group(1)

    layout = {}
    layout_m = re.search(r'"layout"\s*:\s*(\{[^{}]*\})', text)
    if layout_m:
        try:
            layout = json.loads(layout_m.group(1))
        except Exception:
            pass

    slides = []
    depth = 0
    buf   = []
    in_slides = False
    for ch in text:
        if not in_slides:
            if '"slides"' in "".join(buf[-10:]):
                in_slides = True
            buf.append(ch)
            if len(buf) > 10:
                buf.pop(0)
            continue
        if ch == "{":
            depth += 1
            buf_obj = [ch] if depth == 1 else buf_obj + [ch]
            if depth == 1:
                buf_obj = [ch]
        elif ch == "}":
            if depth >= 1:
                buf_obj.append(ch)
                depth -= 1
                if depth == 0:
                    try:
                        obj = json.loads("".join(buf_obj))
                        if "number" in obj or "time_start" in obj:
                            slides.append(obj)
                    except Exception:
                        pass
        elif depth >= 1:
            buf_obj.append(ch)

    if not slides:
        return ""

    return json.dumps(
        {"title": title, "layout": layout, "slides": slides},
        ensure_ascii=False
    )


def _parse_gemini_json(text: str, context: str) -> dict:
    raw = (text or "").strip()
    if not raw:
        raise ValueError(f"{context}: Geminiから空のレスポンスが返されました")

    cleaned = re.sub(r"```json\s*|```\s*", "", raw).strip()

    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        pass

    repaired = _repair_truncated_json(cleaned)
    if repaired:
        try:
            result = json.loads(repaired)
            n = len(result.get("slides") or [])
            print(f"      [{context}] ⚠ JSONが途中で切れていたため修復しました（{n}枚回収）")
            return result
        except json.JSONDecodeError:
            pass

    return json.loads(cleaned)


def _is_retryable(exc: Exception) -> bool:
    for cls in type(exc).__mro__:
        if any(t in cls.__name__ for t in _RETRYABLE_TYPES):
            return True
    msg = str(exc).lower()
    return any(k in msg for k in _RETRYABLE_KEYWORDS)


def _upload_and_get_narration(
    client, chunk_path: str, chunk_index: int,
    total_chunks: int, chunk_slides: list,
    get_layout: bool = False,
) -> tuple:
    from google.genai import types as genai_types

    tag           = f"[{chunk_index+1}/{total_chunks}]"
    model_queue   = [GEMINI_MODEL] + list(GEMINI_FALLBACKS)
    last_exc      = None
    lecture_title = ""
    layout        = {}
    narration_map = {}

    for model_name in model_queue:
        for attempt in range(1, _RETRY_MAX + 1):
            vf = None
            try:
                retry_label = f"  リトライ {attempt}/{_RETRY_MAX}" if attempt > 1 else ""
                model_label = f"  [{model_name}]" if model_name != GEMINI_MODEL else ""
                print(f"      {tag} アップロード中: {Path(chunk_path).name}"
                      f"{model_label}{retry_label}")
                with open(chunk_path, "rb") as f:
                    vf = client.files.upload(
                        file=f,
                        config=genai_types.UploadFileConfig(mime_type="video/mp4")
                    )

                print(f"      {tag} 処理中...", end="", flush=True)
                while vf.state.name == "PROCESSING":
                    time.sleep(5)
                    vf = client.files.get(name=vf.name)
                    print(".", end="", flush=True)
                print(" 完了")

                if vf.state.name == "FAILED":
                    raise ValueError(f"チャンク {chunk_index+1} のアップロードに失敗しました")

                video_part = genai_types.Part.from_uri(file_uri=vf.uri, mime_type="video/mp4")
                _gen_cfg   = genai_types.GenerateContentConfig(max_output_tokens=65536)

                if get_layout:
                    print(f"      {tag} レイアウト・タイトル取得中 [{model_name}]...")
                    resp_l = client.models.generate_content(
                        model=model_name,
                        contents=[video_part, GEMINI_PROMPT_LAYOUT],
                        config=_gen_cfg,
                    )
                    data_l        = _parse_gemini_json(resp_l.text, f"チャンク{chunk_index+1}-レイアウト")
                    lecture_title = data_l.get("title") or ""
                    layout        = data_l.get("layout") or {}
                    time.sleep(5)

                if chunk_slides:
                    print(f"      {tag} ナレーション取得中 [{model_name}]"
                          f" ({len(chunk_slides)} 枚)...")
                    resp_n = client.models.generate_content(
                        model=model_name,
                        contents=[video_part, _build_narration_prompt(chunk_slides)],
                        config=_gen_cfg,
                    )
                    data_n = _parse_gemini_json(resp_n.text, f"チャンク{chunk_index+1}-ナレーション")
                    narration_map = {
                        s.get("number"): {
                            "title":    s.get("title", ""),
                            "narration":s.get("narration", ""),
                        }
                        for s in (data_n.get("slides") or [])
                        if s.get("number") is not None
                    }
                    print(f"      {tag} ナレーション取得完了")

                try:
                    client.files.delete(name=vf.name)
                except Exception:
                    pass
                last_exc = None
                break

            except Exception as e:
                last_exc = e
                if vf:
                    try:
                        client.files.delete(name=vf.name)
                    except Exception:
                        pass
                print(f"\n      {tag} ⚠ {type(e).__name__}: {str(e)[:300]}")

                if _is_retryable(e):
                    import random
                    is_429 = "429" in str(e) or "resource_exhausted" in str(e).lower()
                    retry_limit = _RETRY_MAX_429 if is_429 else _RETRY_MAX
                    if attempt < retry_limit:
                        base_sec = _RETRY_WAIT_429_SEC if is_429 else _RETRY_WAIT_SEC
                        base = base_sec * (2 ** (attempt - 1))
                        wait = base + random.uniform(0, base * 0.5)
                        kind = "429 クォータ制限" if is_429 else "503 過負荷"
                        print(f"      {tag}    → {kind}: {wait:.0f}秒後にリトライします...")
                        time.sleep(wait)
                    else:
                        print(f"      {tag}    → [{model_name}] 次のモデルに切り替えます...")
                        break
                else:
                    print(f"      {tag}    → [{model_name}] 次のモデルに切り替えます...")
                    break

        if last_exc is None:
            break

    if last_exc is not None:
        raise last_exc

    return lecture_title, narration_map, layout


def _split_video_into_chunks(video_path: str, num_chunks: int) -> tuple[list[str], float]:
    ffmpeg_exe = _get_ffmpeg_exe()
    if not ffmpeg_exe:
        raise RuntimeError("ffmpeg が見つかりません。pip install imageio-ffmpeg を実行してください。")

    import subprocess
    chunks_dir = OUTPUT_DIR / "_chunks"
    chunks_dir.mkdir(parents=True, exist_ok=True)

    probe = subprocess.run(
        [ffmpeg_exe, "-i", video_path, "-f", "null", "-"],
        capture_output=True, text=True, errors="replace"
    )
    duration_match = re.search(r"Duration:\s*(\d+):(\d+):([\d.]+)", probe.stderr)
    if not duration_match:
        raise RuntimeError("動画の長さを取得できませんでした")
    h, m, s = duration_match.groups()
    total_sec = int(h)*3600 + int(m)*60 + float(s)

    chunk_sec = total_sec / num_chunks
    print(f"      動画を {num_chunks} 等分（各 {chunk_sec/60:.1f} 分）に分割します")

    chunk_paths = []
    for i in range(num_chunks):
        start = i * chunk_sec
        out = chunks_dir / f"chunk_{i:02d}.mp4"
        if out.exists():
            print(f"      チャンク {i+1}/{num_chunks}: 既存ファイルを使用 ({out.name})")
            chunk_paths.append(str(out))
            continue
        cmd = [
            ffmpeg_exe, "-y",
            "-ss", str(start),
            "-i", video_path,
            "-t", str(chunk_sec),
            "-c", "copy",
            str(out)
        ]
        subprocess.run(cmd, capture_output=True, errors="replace")
        chunk_paths.append(str(out))
        print(f"      チャンク {i+1}/{num_chunks}: {_seconds_to_hms(start)} ～ {_seconds_to_hms(min(start+chunk_sec, total_sec))}")

    return chunk_paths, chunk_sec


def _ensure_ascii_path(video_path: str) -> str:
    try:
        video_path.encode("ascii")
        return video_path
    except UnicodeEncodeError:
        pass
    import os
    OUTPUT_DIR.mkdir(exist_ok=True)
    ascii_path = OUTPUT_DIR / "_input_video.mp4"
    if not ascii_path.exists():
        try:
            os.link(video_path, str(ascii_path))
            print(f"      ASCIIハードリンク作成: {ascii_path.name}")
        except OSError:
            import shutil
            print(f"      ハードリンク失敗 → コピー中（時間がかかります）...")
            shutil.copy2(video_path, str(ascii_path))
    return str(ascii_path)


def _detect_slides_with_opencv(video_path: str) -> list:
    try:
        import cv2
    except ImportError:
        print("      [警告] opencv-python 未インストール → スライド検出スキップ")
        return []

    cap          = cv2.VideoCapture(video_path)
    fps          = cap.get(cv2.CAP_PROP_FPS) or 30.0
    total_frames = cap.get(cv2.CAP_PROP_FRAME_COUNT)
    total_sec    = total_frames / fps

    transitions = _scan_all_slide_transitions(cap, fps, total_sec)
    cap.release()

    if not transitions:
        print("      [OpenCV] 切り替わり未検出 → 動画全体を1スライドとして扱います")
        return [{
            "number": 1,
            "time_start": "00:00:00",
            "time_end":   _seconds_to_hms(total_sec),
            "title": "", "narration": "",
        }]

    all_times = ([0.0] + transitions) if transitions[0] > 3.0 else transitions

    slides = []
    for i, t_start in enumerate(all_times):
        t_end = all_times[i + 1] if i + 1 < len(all_times) else total_sec
        slides.append({
            "number":     i + 1,
            "time_start": _seconds_to_hms(t_start),
            "time_end":   _seconds_to_hms(t_end),
            "title":      "",
            "narration":  "",
        })

    print(f"      [OpenCV] {len(slides)} 枚のスライドを検出")
    return slides


def analyze_video_with_gemini(video_path: str, short_mode: bool = False) -> dict:
    if not GEMINI_API_KEY:
        raise RuntimeError(
            "GEMINI_API_KEY が設定されていません。\n"
            "wada_slides/.env ファイルに GEMINI_API_KEY=AIzaSy... を記入してください。\n"
            "キーの取得: https://aistudio.google.com/apikey"
        )
    check_video_duration(video_path)
    upload_path = compress_video(video_path)
    upload_path = _ensure_ascii_path(upload_path)
    check_file_size(upload_path)

    from google import genai
    client = genai.Client(api_key=GEMINI_API_KEY)

    print("[1/4] OpenCVでスライド切り替わりを検出中...")
    all_slides = _detect_slides_with_opencv(video_path)

    print("[2/4] 動画をチャンク分割中...")
    chunk_paths, chunk_sec = _split_video_into_chunks(upload_path, NUM_CHUNKS)

    if short_mode:
        active_paths = chunk_paths[:1]
        chunk_end_sec = chunk_sec
        print(f"      ⚡ 短縮モード: チャンク 1/{len(chunk_paths)}（約{chunk_sec/60:.0f}分）のみ処理します")
        all_slides = [s for s in all_slides
                      if time_to_seconds(s["time_start"]) < chunk_end_sec]
    else:
        active_paths = chunk_paths

    print(f"[3/4] Geminiでナレーションを取得中"
          f"（{len(active_paths)}/{len(chunk_paths)} チャンク、計{len(all_slides)}枚）...")
    lecture_title = ""
    video_layout: dict = {}

    for i, chunk_path in enumerate(active_paths):
        offset_sec    = i * chunk_sec
        chunk_end_sec = offset_sec + chunk_sec

        chunk_slides = [s for s in all_slides
                        if offset_sec <= time_to_seconds(s["time_start"]) < chunk_end_sec]

        cache_path = OUTPUT_DIR / f"_cache_chunk_{i:02d}.json"
        if cache_path.exists():
            cached = json.loads(cache_path.read_text(encoding="utf-8"))
            if not lecture_title and cached.get("title"):
                lecture_title = cached["title"]
            if not video_layout and cached.get("layout"):
                video_layout = cached["layout"]
            cached_map = {s["number"]: s for s in cached.get("slides", [])}
            for s in chunk_slides:
                if s["number"] in cached_map:
                    s["title"]    = cached_map[s["number"]].get("title", "")
                    s["narration"]= cached_map[s["number"]].get("narration", "")
            print(f"      [{i+1}/{len(active_paths)}] キャッシュから読み込み: {cache_path.name} ({len(chunk_slides)}枚)")
            continue

        if not chunk_slides:
            print(f"      [{i+1}/{len(active_paths)}] スライドなし → スキップ")
            continue

        if i > 0:
            print(f"      [{i+1}/{len(active_paths)}] {INTER_CHUNK_WAIT_SEC}秒待機中...")
            time.sleep(INTER_CHUNK_WAIT_SEC)

        get_layout    = not video_layout
        title, narration_map, layout = _upload_and_get_narration(
            client, chunk_path, i, len(active_paths),
            chunk_slides, get_layout=get_layout,
        )

        if not lecture_title and title:
            lecture_title = title
        if not video_layout and layout:
            video_layout = layout

        for s in chunk_slides:
            info = narration_map.get(s["number"], {})
            s["title"]     = info.get("title", "")     or s.get("title", "")
            s["narration"] = info.get("narration", "") or s.get("narration", "")

        cache_path.write_text(
            json.dumps({"title": title, "slides": chunk_slides, "layout": layout},
                       ensure_ascii=False, indent=2),
            encoding="utf-8"
        )
        print(f"      [{i+1}/{len(active_paths)}] 中間保存: {cache_path.name}")

    for i in range(len(chunk_paths)):
        (OUTPUT_DIR / f"_cache_chunk_{i:02d}.json").unlink(missing_ok=True)
    for p in chunk_paths:
        Path(p).unlink(missing_ok=True)
    if chunk_paths:
        try:
            Path(chunk_paths[0]).parent.rmdir()
        except OSError:
            pass
    if upload_path != video_path and Path(upload_path).exists():
        Path(upload_path).unlink()

    for i, s in enumerate(all_slides, 1):
        s["number"] = i

    data = {"title": lecture_title, "slides": all_slides, "layout": video_layout}
    print(f"      タイトル: {lecture_title}")
    print(f"      スライド合計: {len(all_slides)} 枚"
          + (f"（短縮モード）" if short_mode else ""))
    return data


# ──────────────────────────────────────────
# 3. 各スライドのフレームを動画から抽出
# ──────────────────────────────────────────

def time_to_seconds(time_str: str) -> float:
    """HH:MM:SS -> float seconds"""
    parts = time_str.strip().split(":")
    if len(parts) == 3:
        h, m, s = parts
        return int(h) * 3600 + int(m) * 60 + float(s)
    elif len(parts) == 2:
        m, s = parts
        return int(m) * 60 + float(s)
    return float(parts[0])


# ── クロップ自動校正ヘルパー ──────────────────────────────────────

def _auto_detect_slide_crop_variance(gray):
    import numpy as np
    h, w = gray.shape[:2]

    row_var = np.var(gray.astype(float), axis=1)
    col_var = np.var(gray.astype(float), axis=0)

    k_r = max(3, h // 40)
    k_c = max(3, w // 40)
    row_var_s = np.convolve(row_var, np.ones(k_r) / k_r, mode="same")
    col_var_s = np.convolve(col_var, np.ones(k_c) / k_c, mode="same")

    row_thresh = row_var_s.max() * 0.12
    col_thresh = col_var_s.max() * 0.12

    content_rows = np.where(row_var_s > row_thresh)[0]
    content_cols = np.where(col_var_s > col_thresh)[0]

    if len(content_rows) < 10 or len(content_cols) < 10:
        return 0, h, 0, w

    return int(content_rows[0]), int(content_rows[-1]) + 1, \
           int(content_cols[0]), int(content_cols[-1]) + 1


def _auto_detect_slide_crop_brightness(gray):
    import numpy as np
    h, w = gray.shape[:2]

    row_mean = gray.astype(float).mean(axis=1)
    col_mean = gray.astype(float).mean(axis=0)

    row_thresh = max(row_mean.mean() * 0.6, 30.0)
    col_thresh = max(col_mean.mean() * 0.6, 30.0)

    content_rows = np.where(row_mean > row_thresh)[0]
    content_cols = np.where(col_mean > col_thresh)[0]

    if len(content_rows) < 10 or len(content_cols) < 10:
        return 0, h, 0, w

    return int(content_rows[0]), int(content_rows[-1]) + 1, \
           int(content_cols[0]), int(content_cols[-1]) + 1


def _auto_detect_slide_crop_edges(gray):
    import cv2, numpy as np
    h, w = gray.shape[:2]

    edges = cv2.Canny(gray, 30, 100)
    row_edge = edges.astype(float).mean(axis=1)
    col_edge = edges.astype(float).mean(axis=0)

    k_r = max(3, h // 40)
    k_c = max(3, w // 40)
    row_edge_s = np.convolve(row_edge, np.ones(k_r) / k_r, mode="same")
    col_edge_s = np.convolve(col_edge, np.ones(k_c) / k_c, mode="same")

    row_thresh = max(row_edge_s.max() * 0.08, 0.5)
    col_thresh = max(col_edge_s.max() * 0.08, 0.5)

    content_rows = np.where(row_edge_s > row_thresh)[0]
    content_cols = np.where(col_edge_s > col_thresh)[0]

    if len(content_rows) < 10 or len(content_cols) < 10:
        return 0, h, 0, w

    return int(content_rows[0]), int(content_rows[-1]) + 1, \
           int(content_cols[0]), int(content_cols[-1]) + 1


def _scan_all_slide_transitions(
    cap, fps: float, total_sec: float,
    t_range_start: float = 0.0,
    t_range_end: float = None,
    sample_interval: float = 0.5,
    diff_threshold: float = 20.0,
    min_gap_sec: float = 5.0,
) -> list:
    import cv2, numpy as np

    if t_range_end is None or t_range_end <= 0:
        t_range_end = total_sec
    t_range_end   = min(t_range_end, total_sec)
    t_range_start = max(0.0, t_range_start)

    scan_sec      = t_range_end - t_range_start
    n_samples_est = max(1, int(scan_sec / sample_interval))
    print(f"      [切り替わりスキャン] {_seconds_to_hms(t_range_start)}～{_seconds_to_hms(t_range_end)}"
          f" を {sample_interval:.1f}秒間隔でスキャン（約{n_samples_est}点）...")

    frames_per_sample = max(1, int(sample_interval * fps))
    start_frame_idx   = int(t_range_start * fps)
    end_frame_idx     = int(t_range_end   * fps)
    thumb_size        = (64, 64)

    cap.set(cv2.CAP_PROP_POS_FRAMES, start_frame_idx)
    cur_idx    = start_frame_idx
    prev_thumb = None
    candidates = []

    def _to_thumb(frm):
        return cv2.resize(cv2.cvtColor(frm, cv2.COLOR_BGR2GRAY), thumb_size).astype(float)

    ret, frame = cap.read()
    if ret:
        prev_thumb = _to_thumb(frame)
        cur_idx += 1

    while cur_idx < end_frame_idx:
        skip_end = min(cur_idx + frames_per_sample - 1, end_frame_idx - 1)
        while cur_idx < skip_end:
            if not cap.grab():
                cur_idx = end_frame_idx
                break
            cur_idx += 1

        if cur_idx >= end_frame_idx:
            break

        ret, frame = cap.read()
        if not ret:
            break

        t           = (cur_idx) / fps
        curr_thumb  = _to_thumb(frame)
        cur_idx    += 1

        if prev_thumb is not None:
            diff = float(np.abs(curr_thumb - prev_thumb).mean())
            if diff >= diff_threshold:
                candidates.append((t, diff))

        prev_thumb = curr_thumb

    if not candidates:
        lower = diff_threshold * 0.5
        print(f"      [切り替わりスキャン] 閾値を {lower:.1f} に緩めて再スキャン...")
        cap.set(cv2.CAP_PROP_POS_FRAMES, start_frame_idx)
        cur_idx    = start_frame_idx
        prev_thumb = None

        ret, frame = cap.read()
        if ret:
            prev_thumb = _to_thumb(frame)
            cur_idx += 1

        while cur_idx < end_frame_idx:
            skip_end = min(cur_idx + frames_per_sample - 1, end_frame_idx - 1)
            while cur_idx < skip_end:
                if not cap.grab():
                    cur_idx = end_frame_idx
                    break
                cur_idx += 1
            if cur_idx >= end_frame_idx:
                break
            ret, frame = cap.read()
            if not ret:
                break
            t          = cur_idx / fps
            curr_thumb = _to_thumb(frame)
            cur_idx   += 1
            if prev_thumb is not None:
                diff = float(np.abs(curr_thumb - prev_thumb).mean())
                if diff >= lower:
                    candidates.append((t, diff))
            prev_thumb = curr_thumb

    if not candidates:
        print("      [切り替わりスキャン] 切り替わり候補が見つかりません")
        return []

    candidates.sort(key=lambda x: x[0])
    merged = [list(candidates[0])]
    for t, diff in candidates[1:]:
        if t - merged[-1][0] < min_gap_sec:
            if diff > merged[-1][1]:
                merged[-1] = [t, diff]
        else:
            merged.append([t, diff])

    transitions = [t for t, _ in merged]
    print(f"      [切り替わりスキャン] {len(transitions)} 箇所の切り替わりを検出")
    return transitions


def _is_duplicate_frame(frame_a, frame_b, diff_threshold: float = 4.0) -> bool:
    import cv2, numpy as np
    if frame_a is None or frame_b is None:
        return False
    size = (64, 64)
    thumb_a = cv2.resize(cv2.cvtColor(frame_a, cv2.COLOR_BGR2GRAY), size).astype(float)
    thumb_b = cv2.resize(cv2.cvtColor(frame_b, cv2.COLOR_BGR2GRAY), size).astype(float)
    mean_diff = float(np.abs(thumb_a - thumb_b).mean())
    return mean_diff < diff_threshold


def _trim_black_borders(frame, threshold: int = 20, margin_px: int = 4):
    import cv2, numpy as np
    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape

    row_max = gray.max(axis=1)
    col_max = gray.max(axis=0)

    bright_rows = np.where(row_max > threshold)[0]
    bright_cols = np.where(col_max > threshold)[0]

    if len(bright_rows) == 0 or len(bright_cols) == 0:
        return 0, h, 0, w

    top    = max(0, int(bright_rows[0])  - margin_px)
    bottom = min(h, int(bright_rows[-1]) + 1 + margin_px)
    left   = max(0, int(bright_cols[0])  - margin_px)
    right  = min(w, int(bright_cols[-1]) + 1 + margin_px)

    return top, bottom, left, right


def _score_crop(frame, top, bottom, left, right) -> float:
    import cv2, numpy as np
    if bottom <= top or right <= left:
        return 0.0

    cropped = frame[top:bottom, left:right]
    gray_c  = cv2.cvtColor(cropped, cv2.COLOR_BGR2GRAY)

    var          = float(np.var(gray_c))
    edges        = cv2.Canny(gray_c, 50, 150)
    edge_density = float(edges.mean())

    mean_bright       = float(gray_c.mean())
    # 黒背景スライドでも brightness_factor を下げすぎないよう最低値を設定
    brightness_factor = max(0.3, min(1.0, mean_bright / 60.0))

    h_orig, w_orig = frame.shape[:2]
    area_r     = (bottom - top) * (right - left) / (h_orig * w_orig)
    area_bonus = max(0.1, 1.0 - abs(area_r - 0.70) * 0.5)

    ch, cw    = gray_c.shape
    edge_h    = max(8, ch // 10)
    edge_w    = max(8, cw // 10)

    # エッジペナルティ: 固定値80の代わりにクロップ全体の平均輝度を基準に相対評価。
    # 黒背景スライドではクロップ全体が暗いため、エッジも暗くて当然 → ペナルティしない。
    # ZoomバーはZoom以外の部分（スライド）より相対的に暗い場合のみ検出する。
    bright_ref = max(mean_bright * 0.75, 40.0)
    top_p      = min(1.0, gray_c[:edge_h, :].mean()  / bright_ref)
    bottom_p   = min(1.0, gray_c[-edge_h:, :].mean() / bright_ref)
    left_p     = min(1.0, gray_c[:, :edge_w].mean()  / bright_ref)
    right_p    = min(1.0, gray_c[:, -edge_w:].mean() / bright_ref)
    edge_penalty = top_p * bottom_p * left_p * right_p

    return (var + edge_density * 3.0) * area_bonus * brightness_factor * edge_penalty


def _detect_ui_crop_pixel(frame) -> tuple:
    """
    ZoomのUIバーを検出してクロップ比率を返す。
    Returns: (top_r, bottom_r, left_r, right_r)
    """
    import cv2, numpy as np

    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY).astype(float)
    hsv  = cv2.cvtColor(frame, cv2.COLOR_BGR2HSV)
    h, w = gray.shape

    sat = hsv[:, :, 1].astype(float)
    val = hsv[:, :, 2].astype(float)

    row_sat_med = np.median(sat,  axis=1)
    row_val_med = np.median(val,  axis=1)

    cy0 = int(h * 0.25)
    cy1 = int(h * 0.75)
    col_content     = np.median(gray[cy0:cy1, :], axis=0)
    col_val_content = np.median(val [cy0:cy1, :], axis=0)
    col_sat_content = np.median(sat [cy0:cy1, :], axis=0)

    mid_sat = float(np.median(row_sat_med[int(h*0.30):int(h*0.70)]))
    mid_val = float(np.median(row_val_med[int(h*0.30):int(h*0.70)]))
    mid_col = float(np.median(col_content[int(w*0.20):int(w*0.80)]))

    WIN = 5
    WCOL = 8

    # ── 上端: 3手法の最大値でギャラリー境界を検出 ──────────────────────────
    top_candidates = []

    # 手法①: Sobelエッジ（中央値基準・閾値2.0でより検出しやすく）
    import cv2 as _cv2
    gray_u8      = np.clip(gray, 0, 255).astype(np.uint8)
    sobel_dy     = _cv2.Sobel(gray_u8.astype(np.float32), _cv2.CV_64F, 0, 1, ksize=15)
    row_energy   = np.abs(sobel_dy).mean(axis=1)
    k_s          = max(3, h // 40)
    row_energy_s = np.convolve(row_energy, np.ones(k_s) / k_s, mode='same')
    top_search   = int(h * 0.50)
    peak_row     = int(np.argmax(row_energy_s[:top_search]))
    energy_median = float(np.median(row_energy_s))   # 外れ値に強い中央値を基準
    if row_energy_s[peak_row] > energy_median * 2.0 and peak_row > h * 0.04:
        top_candidates.append(peak_row)

    # 手法②: 上部輝度比較（ギャラリーはスライドより暗い）
    top_mean   = float(val[:int(h * 0.35), :].mean())
    slide_mean = float(val[int(h * 0.35):int(h * 0.70), :].mean())
    if slide_mean > 150 and top_mean < slide_mean * 0.82:
        # 上35%がスライド領域より暗い → ギャラリーあり、境界を上から探す
        br2 = 0
        for i in range(0, int(h * 0.55)):
            if float(val[i, :].mean()) > slide_mean * 0.82:
                br2 += 1
                if br2 >= WIN:
                    top_candidates.append(max(0, i - WIN + 1))
                    break
            else:
                br2 = 0

    # 手法③: 暗い行・高彩度行スキャン（フォールバック）
    bar_thr_top = max(mid_val * 0.55, 70.0)
    sat_thr_top = min(max(mid_sat * 2.5, 30.0), 80.0)
    t3 = 0
    br3 = 0
    for i in range(0, int(h * 0.50)):
        is_dark     = float(row_val_med[i]) < bar_thr_top
        is_colorful = float(row_sat_med[i]) > sat_thr_top
        if is_dark or is_colorful:
            t3 = i + 1
            br3 = 0
        else:
            br3 += 1
            if br3 >= WIN:
                break
    if t3 > 0:
        top_candidates.append(t3)

    # 3手法の結果から最大値（最も多くカットする値）を採用
    top = max(top_candidates) if top_candidates else 0

    # ── 下端: タスクバー・ツールバーのみ除去（低閾値で暗い行だけ検出）──
    # タスクバーは val ≈ 20〜60 と非常に暗い。スライドの暗いコンテンツ（val > 70）は残す。
    # 過剰カット防止として最大8%カットに制限する。
    bar_thr_bot = max(mid_val * 0.25, 50.0)
    bot = h
    bright_run_bot = 0
    for i in range(h - 1, int(h * 0.70), -1):
        if float(row_val_med[i]) < bar_thr_bot:
            bot = i
            bright_run_bot = 0
        else:
            bright_run_bot += 1
            if bright_run_bot >= WIN:
                break

    # ── 左端: 右端と同じ方式（val中央値 ≤ 35 の暗い列はパネル、WCOL列連続で明るくなったら停止）──
    LEFT_THR = 35
    left = 0
    bright_streak_l = 0
    for i in range(0, int(w * 0.50)):
        col_med = float(col_val_content[i])
        if col_med <= LEFT_THR:
            left = i + 1
            bright_streak_l = 0
        else:
            bright_streak_l += 1
            if bright_streak_l >= WCOL:
                break

    # ── 右端: Zoomパネル（人物映像・サイドバー）= 暗い背景の列が続く間カット ──
    RIGHT_THR = 35
    rgt = w
    bright_streak = 0
    for i in range(w - 1, int(w * 0.50), -1):
        col_med = float(col_val_content[i])
        if col_med <= RIGHT_THR:
            rgt = i
            bright_streak = 0
        else:
            bright_streak += 1
            if bright_streak >= WCOL:
                break

    # 過剰カット防止（上端は最大35%・下端は最大5%）
    top  = min(top,  int(h * 0.35))
    bot  = max(bot,  int(h * 0.95))
    left = min(left, int(w * 0.40))
    rgt  = max(rgt,  int(w * 0.60))

    return top / h, bot / h, left / w, rgt / w


def _calibrate_crop_from_pilot(
    cap, slides: list, fps: float, total_sec: float,
    gemini_layout: dict | None = None, n_pilot: int = 10
) -> tuple:
    """
    最初の n_pilot 枚のフレームで10通りのクロップ手法を試し、スコア最良を採用する。

    Returns: (top_r, bottom_r, left_r, right_r) — 画像全体に対する 0〜1 の比率
    """
    import cv2, numpy as np

    PILOT_START = 7   # 8枚目（0始まりインデックス7）
    PILOT_END   = 18  # 18枚目まで
    pilot_slides = slides[PILOT_START:PILOT_END]
    if not pilot_slides:
        pilot_slides = slides[:n_pilot]
    n = len(pilot_slides)
    print(f"      [キャリブレーション] {PILOT_START+1}〜{PILOT_START+n}枚目でUIバーを検出中...")

    # ── ① ピクセル解析 ──────────────────────────────────────────────
    _px_tops, _px_bots, _px_lefts, _px_rights = [], [], [], []
    for slide in pilot_slides:
        _t = min(time_to_seconds(slide.get("time_start", "00:00:00")), total_sec - 1)
        _e = min(time_to_seconds(slide.get("time_end", slide.get("time_start", "00:00:00"))), total_sec - 1)
        _c = _t + min(max(_e - _t, 1.0) * 0.3, 3.0)
        cap.set(cv2.CAP_PROP_POS_FRAMES, int(_c * fps))
        _ret, _frame = cap.read()
        if _ret:
            _pt, _pb, _pl, _pr = _detect_ui_crop_pixel(_frame)
            _px_tops.append(_pt);   _px_bots.append(_pb)
            _px_lefts.append(_pl);  _px_rights.append(_pr)

    if _px_tops:
        # 上端: 1枚でもギャラリーを検出したフレームがあれば採用（median→max）
        tops_nonzero = [t for t in _px_tops if t > 0.02]
        _med_top   = min(float(np.median(tops_nonzero)), 0.35) if tops_nonzero else 0.0
        # 下端: カット上限を5%に制限（スライドへの食い込みを防ぐ）
        _med_bot   = max(float(np.median(_px_bots)), 0.95)
        _med_left  = float(np.median(_px_lefts))
        _med_right = float(np.median(_px_rights))
        # 上端が検出できた場合のみ早期採用。
        if _med_top > 0.02:
            final = (_med_top, _med_bot, _med_left, _med_right)
            print(f"      [キャリブレーション] ✅ ピクセル解析採用: "
                  f"上{final[0]:.3f} 下{final[1]:.3f} 左{final[2]:.3f} 右{final[3]:.3f}")
            return final
        if _med_bot < 0.99 or _med_left > 0.01 or _med_right < 0.99:
            print(f"      [キャリブレーション] 上端未検出 → スコア比較で上端を決定")
        else:
            print(f"      [キャリブレーション] ピクセル解析: バー未検出 → スコア比較へ")

    # ── ② Gemini layout ────────────────────────────────────────────────
    _layout   = gemini_layout or {}
    g_top_r   = float(_layout.get("slide_top_ratio",    0.0))
    g_bot_r   = float(_layout.get("slide_bottom_ratio", 1.0))
    g_left_r  = float(_layout.get("slide_left_ratio",   0.0))
    g_right_r = float(_layout.get("slide_right_ratio",  1.0))
    has_gemini = bool(_layout)

    _SIG = 0.01
    if has_gemini and (
        g_top_r > _SIG or g_bot_r < 1.0 - _SIG or
        g_left_r > _SIG or g_right_r < 1.0 - _SIG
    ):
        final = (g_top_r, g_bot_r, g_left_r, g_right_r)
        print(f"      [キャリブレーション] ✅ Gemini layout 採用: "
              f"上{final[0]:.3f} 下{final[1]:.3f} 左{final[2]:.3f} 右{final[3]:.3f}")
        return final

    # ── ③ 固定クロップ候補のスコア比較 ──────────────────────────────
    # 下端カットなし(1.0)を基本とし、下カットは最大5%に抑える。
    # スコアリングが暗いツールバー行にペナルティをかけるため、
    # ツールバーがなければ bottom_r=1.0 が自然に選ばれる。
    # 上端は15〜30%のカット候補を用意し、ギャラリーがある場合に選択される。
    FIXED_CROPS = [
        # 上カットなし・下カットなし〜小
        ("A_t0_b100",   0.00, 1.00, 0.10, 0.90),  # カットなし
        ("B_t0_b97",    0.00, 0.97, 0.10, 0.90),  # 下3%
        ("C_t0_b95",    0.00, 0.95, 0.10, 0.90),  # 下5%
        # 上カットあり・下カットなし〜小（Zoomギャラリーあり）
        ("D_t15_b100",  0.15, 1.00, 0.10, 0.90),  # 上15%
        ("E_t20_b100",  0.20, 1.00, 0.10, 0.90),  # 上20%
        ("F_t25_b100",  0.25, 1.00, 0.10, 0.90),  # 上25%
        ("G_t30_b100",  0.30, 1.00, 0.10, 0.90),  # 上30%
        ("H_t20_b97",   0.20, 0.97, 0.10, 0.90),  # 上20%・下3%
        ("I_t25_b97",   0.25, 0.97, 0.10, 0.90),  # 上25%・下3%
        ("J_t30_b97",   0.30, 0.97, 0.10, 0.90),  # 上30%・下3%
    ]

    methods = {
        "A_variance":   {"crops": [], "scores": []},
        "B_brightness": {"crops": [], "scores": []},
        "C_edges":      {"crops": [], "scores": []},
    }
    if has_gemini:
        methods["D_gemini"] = {"crops": [], "scores": []}
    for label, *_ in FIXED_CROPS:
        methods[label] = {"crops": [], "scores": []}

    for slide in pilot_slides:
        t_start   = min(time_to_seconds(slide.get("time_start", "00:00:00")), total_sec - 1)
        t_end     = min(time_to_seconds(slide.get("time_end", slide.get("time_start", "00:00:00"))), total_sec - 1)
        t_capture = t_start + min(max(t_end - t_start, 1.0) * 0.3, 3.0)

        cap.set(cv2.CAP_PROP_POS_FRAMES, int(t_capture * fps))
        ret, frame = cap.read()
        if not ret:
            continue

        h, w = frame.shape[:2]
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)

        t, b, l, r = _auto_detect_slide_crop_variance(gray)
        methods["A_variance"]["crops"].append((t/h, b/h, l/w, r/w))
        methods["A_variance"]["scores"].append(_score_crop(frame, t, b, l, r))

        t, b, l, r = _auto_detect_slide_crop_brightness(gray)
        methods["B_brightness"]["crops"].append((t/h, b/h, l/w, r/w))
        methods["B_brightness"]["scores"].append(_score_crop(frame, t, b, l, r))

        t, b, l, r = _auto_detect_slide_crop_edges(gray)
        methods["C_edges"]["crops"].append((t/h, b/h, l/w, r/w))
        methods["C_edges"]["scores"].append(_score_crop(frame, t, b, l, r))

        if has_gemini:
            gt = int(h * g_top_r); gb = int(h * g_bot_r)
            gl = int(w * g_left_r); gr = int(w * g_right_r)
            methods["D_gemini"]["crops"].append((g_top_r, g_bot_r, g_left_r, g_right_r))
            methods["D_gemini"]["scores"].append(_score_crop(frame, gt, gb, gl, gr))

        for label, ft, fb, fl, fr in FIXED_CROPS:
            methods[label]["crops"].append((ft, fb, fl, fr))
            methods[label]["scores"].append(
                _score_crop(frame, int(h*ft), int(h*fb), int(w*fl), int(w*fr))
            )

    print("      [キャリブレーション] 手法別スコア（中央値）:")
    best_method = None
    best_score  = -1.0
    max_score   = max(
        (float(np.median(v["scores"])) for v in methods.values() if v["scores"]),
        default=0.0
    )
    for name, data in methods.items():
        if not data["scores"]:
            continue
        med_score = float(np.median(data["scores"]))
        tag = " ← 最良" if med_score == max_score else ""
        print(f"        {name}: {med_score:,.0f}{tag}")
        if med_score > best_score:
            best_score  = med_score
            best_method = name

    if best_method is None or not methods[best_method]["crops"]:
        print("      [キャリブレーション] 検出失敗 → 黒ボーダー自動トリムのみ適用")
        return 0.0, 1.0, 0.0, 1.0

    crops_arr = np.array(methods[best_method]["crops"])
    final = (
        float(np.median(crops_arr[:, 0])),
        float(np.median(crops_arr[:, 1])),
        float(np.median(crops_arr[:, 2])),
        float(np.median(crops_arr[:, 3])),
    )
    print(f"      [キャリブレーション] ✅ 採用: {best_method}  "
          f"上{final[0]:.3f} 下{final[1]:.3f} 左{final[2]:.3f} 右{final[3]:.3f}")

    calib_path = OUTPUT_DIR / "_crop_calibration.json"
    OUTPUT_DIR.mkdir(exist_ok=True)
    calib_path.write_text(
        json.dumps({
            "method": best_method,
            "score":  best_score,
            "top_r":    final[0],
            "bottom_r": final[1],
            "left_r":   final[2],
            "right_r":  final[3],
            "pilot_n":  n,
        }, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )

    return final


def extract_slide_frames(video_path: str, slides: list, layout: dict | None = None) -> list:
    """
    各スライドの代表フレームをPNGとして保存。
    """
    try:
        import cv2
    except ImportError:
        print("      [警告] opencv-python が未インストール → フレーム抽出をスキップ")
        return [None] * len(slides)

    if not _NUMPY_AVAILABLE:
        print("      [警告] numpy が未インストール → 自動校正をスキップ")

    N_PILOT = 10

    print("[3/4] スライドフレームを抽出中...")
    FRAMES_DIR.mkdir(parents=True, exist_ok=True)

    cap = cv2.VideoCapture(video_path)
    if not cap.isOpened():
        print("      [警告] 動画ファイルを開けませんでした → フレーム抽出をスキップ")
        return [None] * len(slides)

    fps = cap.get(cv2.CAP_PROP_FPS)
    if fps <= 0:
        fps = 30.0
    total_frames = cap.get(cv2.CAP_PROP_FRAME_COUNT)
    total_sec    = total_frames / fps

    if _NUMPY_AVAILABLE and slides:
        top_r, bottom_r, left_r, right_r = _calibrate_crop_from_pilot(
            cap, slides, fps, total_sec,
            gemini_layout=layout, n_pilot=N_PILOT
        )
    else:
        _l       = layout or {}
        top_r    = float(_l.get("slide_top_ratio",    0.0))
        bottom_r = float(_l.get("slide_bottom_ratio", 1.0))
        left_r   = float(_l.get("slide_left_ratio",   0.0))
        right_r  = float(_l.get("slide_right_ratio",  1.0))

    print(f"      [クロップ確定] 上{top_r:.3f} 下{bottom_r:.3f} 左{left_r:.3f} 右{right_r:.3f}")

    STABLE_OFFSET   = 1.5   # トランジション（フェード）をスキップする秒数
    N_SHARP_SAMPLES = 5     # シャープネス比較のサンプル数

    frame_paths  = []
    prev_cropped = None
    dup_count    = 0

    for slide in slides:
        num     = slide.get("number", len(frame_paths) + 1)
        t_start = min(time_to_seconds(slide.get("time_start", "00:00:00")), total_sec - 1)
        t_end   = min(time_to_seconds(slide.get("time_end",   slide.get("time_start", "00:00:00"))), total_sec - 1)

        # STABLE_OFFSET 以降の区間で最もシャープなフレームを選択
        # フェードトランジション中のぼやけフレームを自動回避する
        t_s0 = min(t_start + STABLE_OFFSET, t_end - 0.3, total_sec - 0.1)
        t_s0 = max(t_s0, t_start)
        t_s1 = max(t_end - 0.3, t_s0 + 0.1)
        t_s1 = min(t_s1, total_sec - 0.1)

        best_frame     = None
        best_sharpness = -1.0
        for si in range(N_SHARP_SAMPLES):
            frac = si / max(N_SHARP_SAMPLES - 1, 1)
            t_s  = t_s0 + (t_s1 - t_s0) * frac
            cap.set(cv2.CAP_PROP_POS_FRAMES, int(t_s * fps))
            ret_s, frame_s = cap.read()
            if ret_s:
                gray_s    = cv2.cvtColor(frame_s, cv2.COLOR_BGR2GRAY)
                sharpness = float(cv2.Laplacian(gray_s, cv2.CV_64F).var())
                if sharpness > best_sharpness:
                    best_sharpness = sharpness
                    best_frame     = frame_s

        ret   = best_frame is not None
        frame = best_frame

        out_path = FRAMES_DIR / f"slide_{num:03d}.png"
        if ret:
            h, w    = frame.shape[:2]
            cropped = frame[int(h*top_r):int(h*bottom_r),
                           int(w*left_r):int(w*right_r)]

            if _NUMPY_AVAILABLE and prev_cropped is not None \
                    and _is_duplicate_frame(prev_cropped, cropped, diff_threshold=2.0):
                dup_count += 1
                frame_paths.append(None)
                print(f"      スライド {num:02d}: ⚠ 重複フレーム → スキップ ({slide.get('time_start')})")
                continue

            cv2.imwrite(str(out_path), cropped)
            prev_cropped = cropped
            frame_paths.append(str(out_path))
            print(f"      スライド {num:02d}: {slide.get('time_start')} → {out_path.name}")
        else:
            frame_paths.append(None)
            print(f"      スライド {num:02d}: フレーム取得失敗")

    if dup_count > 0:
        print(f"      [重複除去] {dup_count} 枚の重複フレームをスキップしました")

    cap.release()
    return frame_paths


# ──────────────────────────────────────────
# 4. PPTX生成（左=スライド画像 / 右=解説テキスト）
# ──────────────────────────────────────────

def generate_pptx(data: dict, frame_paths: list) -> Path:
    """
    2カラムレイアウトのPPTXを生成。
    左 (8.0"): 動画から抽出したスライド画像
    右 (5.0"): 音声解説テキスト
    """
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    print("[4/4] PPTXを生成中...")

    NAVY     = RGBColor(0x0B, 0x1F, 0x3A)
    NAVY_MID = RGBColor(0x1A, 0x33, 0x58)
    GOLD     = RGBColor(0xC8, 0xA9, 0x6A)
    WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
    DARK_TEXT= RGBColor(0x1E, 0x1E, 0x1E)
    GRAY     = RGBColor(0x88, 0x88, 0x88)
    LIGHT_BG = RGBColor(0xEE, 0xF0, 0xF4)

    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    IMG_X, IMG_Y = 0.15, 1.12
    IMG_W, IMG_H = 10.5, 5.7   # スライド画像を広げ、解説列を約半分に縮小

    def _add_text(slide, text, x, y, w, h, size=11, bold=False,
                  color=DARK_TEXT, align=PP_ALIGN.LEFT, italic=False):
        tb  = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf  = tb.text_frame
        tf.word_wrap = True
        p   = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text or ""
        run.font.size   = Pt(size)
        run.font.bold   = bold
        run.font.italic = italic
        run.font.color.rgb = color
        run.font.name = FONT_BOLD if bold else FONT_REGULAR
        return tb

    slides_data = data.get("slides", [])
    for i, (slide_data, frame_path) in enumerate(zip(slides_data, frame_paths)):
        num   = slide_data.get("number", i + 1)
        slide = prs.slides.add_slide(blank)

        # ヘッダー帯
        hdr = slide.shapes.add_shape(
            1, Inches(0), Inches(0), Inches(13.33), Inches(1.0)
        )
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = NAVY
        hdr.line.fill.background()

        # スライド番号
        _add_text(slide, f"{num:02d}", 0.15, 0.05, 0.8, 0.9,
                  size=36, bold=True, color=GOLD)
        # タイトル
        _add_text(slide, slide_data.get("title", ""), 0.9, 0.2, 10.5, 0.7,
                  size=22, bold=True, color=WHITE)

        # 左列: スライド画像
        if frame_path and Path(frame_path).exists():
            slide.shapes.add_picture(
                frame_path,
                Inches(IMG_X), Inches(IMG_Y),
                Inches(IMG_W), Inches(IMG_H)
            )
        else:
            ph = slide.shapes.add_shape(
                1, Inches(IMG_X), Inches(IMG_Y), Inches(IMG_W), Inches(IMG_H)
            )
            ph.fill.solid()
            ph.fill.fore_color.rgb = LIGHT_BG
            ph.line.fill.background()
            _add_text(slide, "（画像取得不可）",
                      IMG_X + 2.5, IMG_Y + 2.3, 3, 0.6,
                      size=14, color=GRAY, align=PP_ALIGN.CENTER)

        # 右列: ナレーションテキスト
        narr_x = IMG_X + IMG_W + 0.2
        narr_w = 13.33 - narr_x - 0.15

        # 縦区切り線
        line = slide.shapes.add_shape(
            1, Inches(narr_x - 0.05), Inches(1.05),
            Inches(0.03), Inches(6.3)
        )
        line.fill.solid()
        line.fill.fore_color.rgb = GOLD
        line.line.fill.background()

        _add_text(slide, "NARRATION", narr_x, 1.15, narr_w, 0.35,
                  size=9, bold=True, color=GOLD)

        narration = slide_data.get("narration", "") or ""
        _add_text(slide, narration, narr_x, 1.55, narr_w, 5.6,
                  size=9, color=DARK_TEXT)

        # フッター
        footer = slide.shapes.add_shape(
            1, Inches(0), Inches(7.2), Inches(13.33), Inches(0.3)
        )
        footer.fill.solid()
        footer.fill.fore_color.rgb = NAVY_MID
        footer.line.fill.background()
        _add_text(slide, CLINIC_NAME, 0.2, 7.22, 6, 0.25, size=9, color=GRAY)
        _add_text(slide, f"Slide {num} / {len(slides_data)}",
                  11.0, 7.22, 2.0, 0.25,
                  size=9, color=GRAY, align=PP_ALIGN.RIGHT)

    OUTPUT_DIR.mkdir(exist_ok=True)
    timestamp  = datetime.now().strftime("%Y%m%d_%H%M")
    title_safe = re.sub(r'[\\/:*?"<>|]', '_', data.get("title", "slide"))[:30]
    filename   = f"{timestamp}_{title_safe}.pptx"
    out        = OUTPUT_DIR / filename
    prs.save(str(out))
    print(f"      保存: {out}")
    return out


# ──────────────────────────────────────────
# 5. メタデータ保存
# ──────────────────────────────────────────

def save_metadata(data: dict, pptx_path: Path):
    meta = {
        "title":        data.get("title"),
        "slides":       data.get("slides", []),
        "layout":       data.get("layout", {}),
        "slide_count":  len(data.get("slides", [])),
        "pptx_file":    str(pptx_path.name),
        "created_at":   datetime.now().isoformat(),
    }
    meta_path = pptx_path.with_suffix(".json")
    meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"      メタデータ: {meta_path}")
    return meta


# ──────────────────────────────────────────
# 6. メインパイプライン
# ──────────────────────────────────────────

def run_pipeline(video_path: str, short_mode: bool = False, progress=None):
    """動画からスライドPPTXを生成するメインパイプライン"""
    video_path = str(Path(video_path).resolve())

    if not Path(video_path).exists():
        raise FileNotFoundError(f"動画ファイルが見つかりません: {video_path}")

    if progress:
        progress(1, "動画を解析中（Gemini + OpenCV）...")

    # Step 1-3: Gemini解析（OpenCVでスライド検出 + Geminiでナレーション取得）
    data = analyze_video_with_gemini(video_path, short_mode=short_mode)

    if progress:
        progress(2, "フレームを抽出中...")

    # Step 4: フレーム抽出
    frame_paths = extract_slide_frames(
        video_path,
        data["slides"],
        layout=data.get("layout"),
    )

    if progress:
        progress(3, "PPTXを生成中...")

    # Step 5: PPTX生成
    pptx_path = generate_pptx(data, frame_paths)

    # Step 6: メタデータ保存
    save_metadata(data, pptx_path)

    if progress:
        progress(4, f"完了: {pptx_path.name}")

    print(f"\n✅ 完了!")
    print(f"   スライド: {pptx_path}")
    print(f"   タイトル: {data.get('title')}")
    print(f"   枚数: {len(data.get('slides', []))}枚")
    return pptx_path


def main():
    if len(sys.argv) < 2:
        print("使い方: python wada_pipeline.py 動画ファイル.mp4 [--short]")
        sys.exit(1)

    video_path = sys.argv[1]
    short_mode = "--short" in sys.argv

    print("=" * 50)
    print("  和田歯科 勉強会スライド自動生成 v2")
    print("=" * 50)

    run_pipeline(video_path, short_mode=short_mode)


if __name__ == "__main__":
    main()
