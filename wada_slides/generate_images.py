#!/usr/bin/env python3
"""画像生成スクリプト（Gemini 3.1 Flash Image / Imagen）"""
import os, sys, json, time
from pathlib import Path
from google import genai
from google.genai import types

API_KEY = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
if not API_KEY:
    print("エラー: GEMINI_API_KEY を設定してください")
    sys.exit(1)

client = genai.Client(api_key=API_KEY)

def generate_image(prompt, filename):
    try:
        response = client.models.generate_content(
            model="gemini-3.1-flash-image-preview",
            contents=f"Generate an illustration: {prompt}",
            config=types.GenerateContentConfig(response_modalities=["IMAGE", "TEXT"]),
        )
        if response.candidates and response.candidates[0].content.parts:
            for part in response.candidates[0].content.parts:
                if part.inline_data and part.inline_data.mime_type.startswith("image/"):
                    img_bytes = part.inline_data.data
                    if isinstance(img_bytes, str):
                        import base64
                        img_bytes = base64.b64decode(img_bytes)
                    Path(filename).write_bytes(img_bytes)
                    print(f"✅ {filename}")
                    return True
        print(f"⚠️ スキップ: {filename}")
        return False
    except Exception as e:
        print(f"⚠️ {filename}: {str(e)[:80]}")
        return False

# stdin からJSON配列を受け取る
data = json.loads(sys.stdin.read())
for item in data:
    generate_image(item["prompt"], item["filename"])
    time.sleep(2)
