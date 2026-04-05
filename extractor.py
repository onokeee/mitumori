import openai
import base64
import json
import time
import fitz  # PyMuPDF


def pdf_to_images_base64(pdf_bytes: bytes) -> list[dict]:
    """PDFの各ページを画像（base64）に変換する"""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    images = []
    for page in doc:
        pix = page.get_pixmap(dpi=150)
        img_bytes = pix.tobytes("png")
        b64 = base64.standard_b64encode(img_bytes).decode("utf-8")
        images.append({
            "type": "image_url",
            "image_url": {
                "url": f"data:image/png;base64,{b64}",
                "detail": "high"
            }
        })
    doc.close()
    return images


def extract_quote_info(pdf_bytes: bytes, retries: int = 3, wait: float = 5.0) -> list[dict]:
    """
    OpenAI Vision APIを使ってPDFからメーカー名・明細情報をすべて自動抽出する。
    retries: APIエラー時のリトライ回数
    wait:    リトライ前の待機秒数
    戻り値: [{"メーカー名": ..., "商品名": ..., "数量": ..., "金額": ...}, ...]
    """
    client = openai.OpenAI()
    images = pdf_to_images_base64(pdf_bytes)

    content = images + [
        {
            "type": "text",
            "text": """この見積書PDFを解析してください。

まずメーカー名（発行会社名・差出人の会社名）をPDFから読み取ってください。
次に、見積書に記載されている全ての明細行（商品・サービス）を抽出してください。

必ずJSON配列のみを返してください。説明文や```json```などのマークダウンは不要です。

[
  {
    "メーカー名": "PDFから読み取った発行会社名",
    "商品名": "商品名や品番",
    "数量": 数値のみ（単位なし、不明な場合は1）,
    "金額": 数値のみ（税込または税抜の明記がある場合は税抜を優先、円記号・カンマ不要）
  }
]

注意事項：
- メーカー名はPDFの発行元・差出人の会社名を読み取ってください（宛先ではありません）
- 全明細行で同じメーカー名を使用してください
- 小計・合計・消費税などの集計行は除外してください
- 金額が明記されていない行は除外してください
- 数量・金額は必ず数値型（文字列不可）で返してください
"""
        }
    ]

    last_error = None
    for attempt in range(retries):
        try:
            response = client.chat.completions.create(
                model="gpt-4o",
                messages=[{"role": "user", "content": content}],
                max_tokens=4000,
                timeout=60,
            )

            raw = response.choices[0].message.content.strip()

            # マークダウンコードブロックを除去
            if raw.startswith("```"):
                raw = raw.split("```")[1]
                if raw.startswith("json"):
                    raw = raw[4:]
            raw = raw.strip()

            items = json.loads(raw)

            result = []
            for item in items:
                try:
                    result.append({
                        "メーカー名": str(item.get("メーカー名", "不明")),
                        "商品名": str(item.get("商品名", "")),
                        "数量": float(item.get("数量", 1)),
                        "金額": float(item.get("金額", 0)),
                    })
                except (ValueError, TypeError):
                    continue

            return result

        except openai.RateLimitError as e:
            last_error = e
            wait_time = wait * (attempt + 1)  # 待機時間を段階的に増やす
            time.sleep(wait_time)

        except openai.APITimeoutError as e:
            last_error = e
            time.sleep(wait)

        except (openai.APIError, json.JSONDecodeError) as e:
            last_error = e
            time.sleep(wait)

    raise RuntimeError(f"APIエラー（{retries}回リトライ後）: {last_error}")
