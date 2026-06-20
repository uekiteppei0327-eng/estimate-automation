"""PDF text extraction and Gemini API parsing."""

import json
import re
import pdfplumber
from google import genai
from google.genai import types

SYSTEM_PROMPT = """あなたは建築・内装業の見積書を解析するAIアシスタントです。
提供されたPDFテキストから見積書の情報を抽出し、必ず以下のJSON形式のみを返してください。
説明文や前置きは一切不要です。JSONだけを返してください。

{
  "vendor_name": "業者名（不明な場合は空文字）",
  "project_name": "工事名・件名（不明な場合は空文字）",
  "items": [
    {
      "category": "工事カテゴリ（例：床工事、壁工事、天井工事、電気工事、建具工事など。不明な場合は「その他」）",
      "name": "工事項目名",
      "spec": "規格・仕様・材料名（なければ空文字）",
      "quantity": 数量（数値。不明な場合はnull）,
      "unit": "単位（m2, m, 本, 式, 枚, 箇所など。不明な場合は「式」）",
      "unit_price": 単価（数値。不明な場合はnull）,
      "amount": 金額（数値。不明な場合はnull）,
      "notes": "備考（なければ空文字）"
    }
  ],
  "subtotal": 小計（数値。不明な場合はnull）,
  "tax": 消費税額（数値。不明な場合はnull）,
  "total": 合計（数値。不明な場合はnull）
}

注意事項：
- 数値はカンマなし・円記号なしの純粋な数値として返す
- セクション見出し行・小計行・合計行は items に含めない
- 実際の工事項目のみを抽出する
- 数量×単価＝金額 の整合性が取れるように確認する"""


def extract_text_from_pdf(pdf_path: str) -> str:
    texts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            # Plain text
            text = page.extract_text()
            if text:
                texts.append(text)

            # Tables (captures structured data better)
            for table in page.extract_tables():
                for row in table:
                    if row:
                        cleaned = [str(cell or '').strip() for cell in row]
                        if any(cleaned):
                            texts.append('\t'.join(cleaned))

    return '\n'.join(texts)


def parse_with_gemini(text: str, api_key: str) -> dict:
    client = genai.Client(api_key=api_key)

    response = client.models.generate_content(
        model='gemini-2.0-flash',
        contents=f'以下の見積書テキストを解析してください:\n\n{text[:10000]}',
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_PROMPT,
            max_output_tokens=4096,
        ),
    )

    response_text = response.text.strip()

    # Extract JSON block (handles cases where Gemini adds extra text)
    match = re.search(r'\{[\s\S]*\}', response_text)
    if match:
        return json.loads(match.group())
    return json.loads(response_text)


def _clean_number(val):
    if val is None:
        return None
    try:
        return float(str(val).replace(',', '').replace('¥', '').replace('￥', '').strip())
    except (ValueError, TypeError):
        return None


def extract_estimate_from_pdf(pdf_path: str, api_key: str) -> dict:
    text = extract_text_from_pdf(pdf_path)
    if not text.strip():
        raise ValueError(
            'PDFからテキストを抽出できませんでした。'
            'スキャン画像PDFの場合はテキストPDFに変換してください。'
        )

    data = parse_with_gemini(text, api_key)

    if 'items' not in data:
        data['items'] = []

    for item in data['items']:
        for field in ['quantity', 'unit_price', 'amount']:
            item[field] = _clean_number(item.get(field))
        item.setdefault('category', 'その他')
        item.setdefault('name', '')
        item.setdefault('spec', '')
        item.setdefault('unit', '式')
        item.setdefault('notes', '')

    for field in ['subtotal', 'tax', 'total']:
        data[field] = _clean_number(data.get(field))

    return data
