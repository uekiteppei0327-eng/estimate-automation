"""サンプル業者見積PDFを生成するスクリプト（動作確認用）"""

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont

pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
FONT = 'HeiseiKakuGo-W5'


def make_sample(filename, vendor, items, subtotal):
    c = canvas.Canvas(filename, pagesize=A4)
    W, H = A4

    def text(x, y, s, size=10, bold=False):
        c.setFont(FONT, size)
        c.drawString(x * mm, H - y * mm, str(s))

    text(20, 20, '見　積　書', size=18)
    text(20, 32, f'業者名：{vendor}')
    text(20, 40, '工事名：渋谷区〇〇ビル内装工事')
    text(20, 48, '提出先：株式会社〇〇　御中')

    # Table header
    y = 60
    c.setFillColorRGB(0.18, 0.23, 0.36)
    c.rect(20*mm, H - y*mm - 6*mm, 170*mm, 7*mm, fill=1, stroke=0)
    c.setFillColorRGB(1, 1, 1)
    for label, x in [('項目名', 20), ('仕様', 70), ('数量', 110), ('単位', 122), ('単価', 135), ('金額', 158)]:
        c.setFont(FONT, 9)
        c.drawString(x*mm, H - y*mm - 4*mm, label)
    c.setFillColorRGB(0, 0, 0)

    y = 70
    for i, (name, spec, qty, unit, price) in enumerate(items):
        amount = qty * price
        bg = 0.96 if i % 2 == 0 else 1.0
        c.setFillColorRGB(bg, bg, bg)
        c.rect(20*mm, H - y*mm - 5*mm, 170*mm, 6*mm, fill=1, stroke=0)
        c.setFillColorRGB(0, 0, 0)
        c.setFont(FONT, 9)
        c.drawString(20*mm, H - y*mm - 2*mm, name)
        c.drawString(70*mm, H - y*mm - 2*mm, spec)
        c.drawRightString(120*mm, H - y*mm - 2*mm, str(qty))
        c.drawString(122*mm, H - y*mm - 2*mm, unit)
        c.drawRightString(153*mm, H - y*mm - 2*mm, f'{price:,}')
        c.drawRightString(188*mm, H - y*mm - 2*mm, f'{amount:,}')
        y += 7

    tax = int(subtotal * 0.1)
    total = subtotal + tax
    y += 5
    text(130, y,      f'小計：{subtotal:,} 円')
    text(130, y + 8,  f'消費税（10%）：{tax:,} 円')
    text(130, y + 16, f'合計：{total:,} 円', size=11)

    c.showPage()
    c.save()
    print(f'サンプルPDF生成: {filename}')


if __name__ == '__main__':
    import os
    os.makedirs('sample_pdfs', exist_ok=True)

    make_sample('sample_pdfs/業者A_床工事見積.pdf', '有限会社フロアテック', [
        ('フローリング張替え',   'オーク無垢材 12mm',     85, 'm2',  4500),
        ('フローリング張替え',   'クッションフロア',       20, 'm2',  1800),
        ('巾木取付',             'MDF巾木 60mm',          42, 'm',   800),
        ('養生シート',           '床面養生',               1,  '式',  35000),
        ('廃材処分費',           '',                       1,  '式',  25000),
    ], subtotal=85 * 4500 + 20 * 1800 + 42 * 800 + 35000 + 25000)

    make_sample('sample_pdfs/業者B_壁天井見積.pdf', '株式会社インテリアワーク', [
        ('クロス貼替（壁）',     'サンゲツRE-55678',      320, 'm2',  950),
        ('クロス貼替（天井）',   'サンゲツSP-2875',       85,  'm2',  1100),
        ('パテ処理',             '全面パテ処理',           1,   '式',  85000),
        ('見切り材取付',         'アルミ見切り',           18,  'm',   1200),
        ('養生・清掃',           '',                       1,   '式',  30000),
    ], subtotal=320 * 950 + 85 * 1100 + 85000 + 18 * 1200 + 30000)

    make_sample('sample_pdfs/業者C_電気工事見積.pdf', '東京電設株式会社', [
        ('照明器具取付',         'ダウンライト Φ100',     24,  '個',  8000),
        ('スイッチ・コンセント', 'パナソニック製',         18,  '箇所', 5500),
        ('配線工事',             'VVF2.0mm×3C',          1,   '式',  180000),
        ('分電盤増設',           '20回路',                 1,   '式',  95000),
        ('検査・試験',           '',                       1,   '式',  30000),
    ], subtotal=24 * 8000 + 18 * 5500 + 180000 + 95000 + 30000)

    print('\nサンプルPDFを sample_pdfs/ フォルダーに生成しました。')
    print('アプリでこのフォルダーを選択してテストしてください。')
