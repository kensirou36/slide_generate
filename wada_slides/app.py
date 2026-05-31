"""
スライド自動生成 Web アプリ
起動: python app.py
ブラウザで http://127.0.0.1:8000 を開く
"""

import os
import sys
import time
import uuid
import subprocess
import threading
import shutil
from pathlib import Path
from datetime import datetime

sys.path.insert(0, str(Path(__file__).parent))

from fastapi import FastAPI, UploadFile, File, Form
from fastapi.responses import FileResponse, JSONResponse, HTMLResponse, Response

app = FastAPI(title="和田歯科 スライド自動生成", docs_url=None, redoc_url=None)

BASE_DIR   = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "output_slides"
UPLOAD_DIR = OUTPUT_DIR / "_uploads"
OUTPUT_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)

jobs: dict[str, dict] = {}
_lock = threading.Lock()


class _Tee:
    """pipeline の print をキャプチャしつつ元の stdout にも流す"""
    def __init__(self, job_id: str, orig):
        self._job_id = job_id
        self._orig   = orig
        self._buf    = ""

    def write(self, text: str):
        self._orig.write(text)
        self._buf += text

        # 改行なしのドット進捗（Gemini処理待ち）をそのまま表示
        if text == "." :
            current = jobs[self._job_id].get("message", "")
            # ドットが増えすぎたらリセット
            dots = (current.split("…")[-1] if "…" in current else "") + "."
            base = current.split("…")[0].rstrip() if "…" in current else current
            jobs[self._job_id]["message"] = f"{base}… {dots}"
            return

        # 改行で区切られた通常の行を処理
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            line = line.strip()
            if line:
                jobs[self._job_id]["message"] = line
                logs = jobs[self._job_id].setdefault("logs", [])
                logs.append(line)
                if len(logs) > 30:
                    jobs[self._job_id]["logs"] = logs[-30:]

    def flush(self):
        self._orig.flush()


def _run(job_id: str, video_path: str, short_mode: bool = False):
    orig = sys.stdout
    sys.stdout = _Tee(job_id, orig)
    try:
        from wada_pipeline import (
            analyze_video_with_gemini,
            extract_slide_frames,
            generate_pptx,
            save_metadata,
        )

        jobs[job_id]["status"] = "processing"

        data        = analyze_video_with_gemini(video_path, short_mode=short_mode)
        frame_paths = extract_slide_frames(video_path, data.get("slides", []), data.get("layout"))
        pptx_path   = generate_pptx(data, frame_paths)
        save_metadata(data, pptx_path)

        n = len(data.get("slides", []))
        suffix = "（短縮モード）" if short_mode else ""
        jobs[job_id].update(
            status  = "done",
            message = f"完了 — {n} 枚のスライドを生成しました{suffix}",
            pptx    = pptx_path.name,
        )
    except Exception as e:
        jobs[job_id].update(status="error", message=str(e))
    finally:
        sys.stdout = orig
        _lock.release()
        # アップロードされた元動画を削除
        Path(video_path).unlink(missing_ok=True)
        # 途中失敗時に残る一時ファイルをクリーンアップ
        from wada_pipeline import OUTPUT_DIR as _OUT
        import shutil as _shutil
        _shutil.rmtree(_OUT / "_chunks",  ignore_errors=True)
        _shutil.rmtree(_OUT / "_uploads", ignore_errors=True)  # 失敗時の動画コピーを削除
        (_OUT / "_uploads").mkdir(exist_ok=True)               # 次回用に空フォルダを再作成
        (_OUT / "_input_video.mp4").unlink(missing_ok=True)
        (_OUT / "_compressed_input.mp4").unlink(missing_ok=True)
        # キャッシュJSONも削除
        for f in _OUT.glob("_cache_chunk_*.json"):
            f.unlink(missing_ok=True)


@app.get("/favicon.ico")
async def favicon():
    return Response(status_code=204)


@app.get("/", response_class=HTMLResponse)
async def index():
    return (BASE_DIR / "templates" / "index.html").read_text(encoding="utf-8")


@app.get("/files")
async def list_files():
    files = sorted(OUTPUT_DIR.glob("*.pptx"), key=lambda f: f.stat().st_mtime, reverse=True)
    return [
        {
            "name":    f.name,
            "size_mb": round(f.stat().st_size / 1024 / 1024, 1),
            "date":    datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y/%m/%d %H:%M"),
        }
        for f in files
    ]


@app.post("/upload")
async def upload(
    video: UploadFile = File(...),
    short_mode: bool  = Form(False),
):
    if not _lock.acquire(blocking=False):
        return JSONResponse(
            {"error": "現在別の動画を処理中です。完了後に再試行してください。"},
            status_code=409,
        )

    job_id    = uuid.uuid4().hex[:8]
    save_path = UPLOAD_DIR / f"{job_id}.mp4"

    with open(save_path, "wb") as f:
        shutil.copyfileobj(video.file, f)

    mode_label = "短縮モードで処理を開始しています..." if short_mode else "処理を開始しています..."
    jobs[job_id] = {
        "status":     "queued",
        "message":    mode_label,
        "short_mode": short_mode,
        "logs":       [],
        "pptx":       None,
        "name":       video.filename,
    }

    threading.Thread(
        target=_run, args=(job_id, str(save_path), short_mode), daemon=True
    ).start()
    return {"job_id": job_id, "short_mode": short_mode}


@app.get("/status/{job_id}")
async def status(job_id: str):
    job = jobs.get(job_id)
    if not job:
        return JSONResponse({"error": "not found"}, status_code=404)
    return job


@app.post("/server/stop")
async def server_stop():
    threading.Thread(target=lambda: (time.sleep(0.5), os._exit(0)), daemon=True).start()
    return {"message": "サーバーを停止します"}


@app.post("/server/restart")
async def server_restart():
    def _restart():
        time.sleep(1)
        subprocess.Popen([sys.executable] + sys.argv, cwd=str(BASE_DIR))
        os._exit(0)
    threading.Thread(target=_restart, daemon=True).start()
    return {"message": "サーバーを再起動します"}


@app.get("/download/{filename}")
async def download(filename: str):
    path = OUTPUT_DIR / Path(filename).name
    if not path.exists() or path.suffix != ".pptx":
        return JSONResponse({"error": "ファイルが見つかりません"}, status_code=404)
    return FileResponse(
        path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


if __name__ == "__main__":
    import uvicorn
    print("=" * 50)
    print("  スライド自動生成 Web アプリ")
    print("  http://127.0.0.1:8000 をブラウザで開いてください")
    print("  終了: Ctrl+C")
    print("=" * 50)
    uvicorn.run(app, host="127.0.0.1", port=8000, log_level="warning")
