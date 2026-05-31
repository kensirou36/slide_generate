"""
フレーム修復スクリプト（Gemini API不使用）
欠損しているスライド画像を再抽出してPPTXを更新する

使い方: python repair_frames.py
"""

import json
import sys
import cv2
import numpy as np
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# ========== パス設定 ==========
OUTPUT_DIR  = Path("./output_slides")
FRAMES_DIR  = OUTPUT_DIR / "frames"

def _find_video():
    """動画を探す: 圧縮済み → output_slides内 → コマンドライン引数"""
    # 1. コマンドライン引数
    if len(sys.argv) > 1:
        p = Path(sys.argv[1])
        if p.exists():
            return p
    # 2. output_slides内の圧縮済み
    compressed = sorted(OUTPUT_DIR.glob("_compressed_*.mp4"))
    if compressed:
        return compressed[-1]
    # 3. output_slides内の任意のmp4
    any_mp4 = sorted(OUTPUT_DIR.glob("*.mp4"))
    if any_mp4:
        return any_mp4[-1]
    return None

VIDEO_PATH = _find_video()

# ========== レイアウト定数（wada_pipeline.pyと揃える）==========
IMG_X, IMG_Y = 0.15, 1.12
IMG_W, IMG_H = 8.0,  5.7
NAVY_MID = RGBColor(0x1A, 0x33, 0x58)

# ========== クロップ設定 ==========
# wada_pipeline.py のキャリブレーション結果 (_crop_calibration.json) があれば優先して使用。
# なければ以下のピクセル値をフォールバックとして使用する。
CROP_TOP    = 20    # 上部の残った参加者ギャラリーを除去
CROP_BOTTOM = 35    # 下部のタスクバーを除去
CROP_LEFT   = 0
CROP_RIGHT  = 0

def _load_calib_ratios():
    """_crop_calibration.json から比率を読み込む。なければ None を返す。"""
    calib_path = OUTPUT_DIR / "_crop_calibration.json"
    if calib_path.exists():
        try:
            d = json.load(open(calib_path, encoding="utf-8"))
            return d["top_r"], d["bottom_r"], d["left_r"], d["right_r"]
        except Exception:
            pass
    return None


def time_to_seconds(time_str: str) -> float:
    parts = time_str.strip().split(":")
    if len(parts) == 3:
        h, m, s = parts
        return int(h)*3600 + int(m)*60 + float(s)
    return 0.0


def find_meta_and_pptx():
    """output_slides から最新のJSONとPPTXを取得（Officeの一時ファイルは除外）"""
    jsons = sorted(p for p in OUTPUT_DIR.glob("*.json") if not p.name.startswith("~$"))
    pptxs = sorted(p for p in OUTPUT_DIR.glob("*.pptx") if not p.name.startswith("~$"))
    if not jsons or not pptxs:
        print("エラー: JSONまたはPPTXが見つかりません")
        sys.exit(1)
    return jsons[-1], pptxs[-1]


def extract_missing_frames(slides_meta: list, total_sec: float, cap, fps: float):
    """欠損フレームを再抽出して保存。抽出成功したスライド番号リストを返す"""
    FRAMES_DIR.mkdir(exist_ok=True)
    recovered = []

    for s in slides_meta:
        num = s["number"]
        out_path = FRAMES_DIR / f"slide_{num:03d}.png"

        if out_path.exists():
            continue  # すでに存在するフレームはスキップ

        # タイムスタンプを動画時間内にクランプ
        t_start = min(time_to_seconds(s.get("time_start", "00:00:00")), total_sec - 1)
        t_end   = min(time_to_seconds(s.get("time_end",   s.get("time_start", "00:00:00"))), total_sec - 1)
        duration = max(t_end - t_start, 1.0)
        t_capture = t_start + min(duration * 0.3, 3.0)

        cap.set(cv2.CAP_PROP_POS_FRAMES, int(t_capture * fps))
        ret, frame = cap.read()

        if ret:
            h, w = frame.shape[:2]
            # キャリブレーション結果があれば比率で、なければピクセル定数でクロップ
            calib = _load_calib_ratios()
            if calib:
                top_r, bot_r, left_r, right_r = calib
                top    = int(h * top_r)
                bottom = int(h * bot_r)
                left   = int(w * left_r)
                right  = int(w * right_r)
            else:
                top    = CROP_TOP
                bottom = h - CROP_BOTTOM
                left   = CROP_LEFT
                right  = w - CROP_RIGHT if CROP_RIGHT > 0 else w
            frame  = frame[top:bottom, left:right]
            cv2.imwrite(str(out_path), frame)
            print(f"  スライド {num:03d} ({s.get('time_start')}) → 抽出成功")
            recovered.append(num)
        else:
            print(f"  スライド {num:03d} ({s.get('time_start')}) → 取得失敗")

    return recovered


def repair_pptx(pptx_path: Path, recovered_nums: list):
    """PPTXの該当スライドのプレースホルダーを実際の画像に差し替え"""
    if not recovered_nums:
        print("差し替えるスライドがありません")
        return

    prs = Presentation(str(pptx_path))

    for num in recovered_nums:
        slide_idx = num - 1
        if slide_idx >= len(prs.slides):
            continue

        frame_path = FRAMES_DIR / f"slide_{num:03d}.png"
        if not frame_path.exists():
            continue

        slide = prs.slides[slide_idx]

        # 画像エリア内にあるプレースホルダー矩形と「画像取得不可」テキストを削除
        to_remove = []
        for shape in slide.shapes:
            left_in = shape.left / 914400
            top_in  = shape.top  / 914400
            w_in    = shape.width  / 914400
            h_in    = shape.height / 914400

            in_img_area = (
                abs(left_in - IMG_X) < 1.0 and
                abs(top_in  - IMG_Y) < 1.0 and
                w_in > 3.0 and h_in > 2.0
            )

            has_placeholder_text = (
                hasattr(shape, "text") and "画像取得不可" in (shape.text or "")
            )

            if in_img_area or has_placeholder_text:
                to_remove.append(shape)

        for shape in to_remove:
            shape._element.getparent().remove(shape._element)

        # 実際のフレーム画像を追加
        slide.shapes.add_picture(
            str(frame_path),
            Inches(IMG_X), Inches(IMG_Y),
            Inches(IMG_W), Inches(IMG_H)
        )
        print(f"  スライド {num:03d}: 画像を差し替え完了")

    prs.save(str(pptx_path))
    print(f"\n保存: {pptx_path}")


def crop_existing_frames():
    """
    既存フレームにクロップを適用。
    _crop_calibration.json があれば比率で、なければピクセル定数でクロップする。
    全フレームが既に同じサイズならスキップ。
    """
    existing = sorted(FRAMES_DIR.glob("slide_*.png"))
    if not existing:
        print("      フレームファイルが見つかりません → スキップ")
        return

    calib = _load_calib_ratios()
    if calib:
        top_r, bot_r, left_r, right_r = calib
        # 1枚目から期待サイズを計算
        sample = cv2.imread(str(existing[0]))
        if sample is not None:
            h0, w0 = sample.shape[:2]
            expected_h = int(h0 * bot_r) - int(h0 * top_r)
            expected_w = int(w0 * right_r) - int(w0 * left_r)
        else:
            expected_h = expected_w = -1
        mode_label = f"比率 上{top_r:.3f}/下{bot_r:.3f}/左{left_r:.3f}/右{right_r:.3f}"
    else:
        top_r = bot_r = left_r = right_r = None
        expected_h = 825 - CROP_TOP - CROP_BOTTOM
        expected_w = -1  # 幅チェックなし
        mode_label = f"ピクセル 上{CROP_TOP}px/下{CROP_BOTTOM}px"

    need_crop = []
    for p in existing:
        img = cv2.imread(str(p))
        if img is None:
            continue
        h, w = img.shape[:2]
        if h != expected_h or (expected_w > 0 and w != expected_w):
            need_crop.append((p, img))

    if not need_crop:
        print(f"      全フレーム既にクロップ済み（{expected_h}px）→ スキップ")
        return

    print(f"      {len(need_crop)} 枚にクロップを適用中...（{mode_label}）")
    for p, img in need_crop:
        h, w = img.shape[:2]
        if calib:
            top    = int(h * top_r)
            bottom = int(h * bot_r)
            left   = int(w * left_r)
            right  = int(w * right_r)
        else:
            top    = CROP_TOP
            bottom = h - CROP_BOTTOM
            left   = CROP_LEFT
            right  = w - CROP_RIGHT if CROP_RIGHT > 0 else w
        cv2.imwrite(str(p), img[top:bottom, left:right])
    print(f"      クロップ完了: {mode_label}")


def main():
    meta_path, pptx_path = find_meta_and_pptx()
    print(f"メタデータ: {meta_path.name}")
    print(f"PPTX: {pptx_path.name}")

    if not VIDEO_PATH or not VIDEO_PATH.exists():
        print(f"エラー: 圧縮済み動画が見つかりません（output_slides/_compressed_*.mp4）")
        sys.exit(1)
    print(f"動画: {VIDEO_PATH.name}")

    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    slides_meta = meta.get("slides", [])

    # 欠損チェック
    missing = [s for s in slides_meta
               if not (FRAMES_DIR / f"slide_{s['number']:03d}.png").exists()]

    # フレーム抽出（欠損分）
    cap = cv2.VideoCapture(str(VIDEO_PATH))
    fps       = cap.get(cv2.CAP_PROP_FPS) or 30.0
    total_sec = cap.get(cv2.CAP_PROP_FRAME_COUNT) / fps
    print(f"動画: {total_sec/60:.1f} 分 / {fps:.1f} fps")

    if missing:
        print(f"\n[1/3] 欠損フレームを再抽出中（{len(missing)}枚）...")
        recovered = extract_missing_frames(slides_meta, total_sec, cap, fps)
        print(f"      抽出成功: {len(recovered)} 枚")
    else:
        recovered = []
        print("\n欠損フレームなし")
    cap.release()

    # 既存フレームにクロップ適用
    print(f"\n[2/3] 全フレームにクロップを適用中...")
    crop_existing_frames()

    # PPTX全スライドの画像を差し替え
    all_nums = [s["number"] for s in slides_meta]
    print(f"\n[3/3] PPTXを全スライド更新中（{len(all_nums)}枚）...")
    repair_pptx(pptx_path, all_nums)

    print(f"\n✅ 完了！ クロップ適用済みPPTXを保存しました")


if __name__ == "__main__":
    main()
