"""Excel estimate generation from parsed vendor data."""

from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FONT = 'メイリオ'

# Color palette
C_HEADER  = '1A3A5C'
C_ACCENT  = '2E6DA4'
C_LIGHT   = 'E8F0F8'
C_SECTION = 'DCE6F1'
C_ALT     = 'F5F7FA'
C_WHITE   = 'FFFFFF'
C_WARN    = 'FFF3CD'


def _thin(color='CCCCCC'):
    s = Side(style='thin', color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _side(left=None, right=None, top=None, bottom=None):
    def _s(c): return Side(style='thin', color=c) if c else Side(style=None)
    return Border(left=_s(left), right=_s(right), top=_s(top), bottom=_s(bottom))


def _fill(color): return PatternFill('solid', fgColor=color)


def _font(bold=False, size=10, color='000000'):
    return Font(name=FONT, bold=bold, size=size, color=color)


def _align(h='left', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _set(cell, value=None, bold=False, size=10, color='000000',
         bg=None, h='left', v='center', wrap=False, fmt=None):
    if value is not None:
        cell.value = value
    cell.font = _font(bold, size, color)
    if bg:
        cell.fill = _fill(bg)
    cell.alignment = _align(h, v, wrap)
    if fmt:
        cell.number_format = fmt
    cell.border = _thin()


def _pre_calculate(all_estimates, settings):
    """First pass: compute all amounts with markups."""
    profit_rate     = settings['profit_rate']
    management_rate = settings['management_rate']
    tax_rate        = settings['tax_rate']
    labor_hours     = settings['labor_hours']
    labor_rate      = settings['labor_rate']

    processed = []
    for est in all_estimates:
        data      = est['data']
        vendor    = data.get('vendor_name') or Path(est['file']).stem
        proj_name = data.get('project_name', '')
        enriched  = []

        for item in data.get('items', []):
            qty = item.get('quantity')
            up  = item.get('unit_price')
            amt = item.get('amount')

            if qty is not None and up is not None:
                vendor_amt = round(qty * up)
            elif amt is not None:
                vendor_amt = round(amt)
            else:
                vendor_amt = 0

            our_up  = round(up  * (1 + profit_rate)) if up  else None
            our_amt = round(vendor_amt * (1 + profit_rate)) if vendor_amt else 0

            enriched.append({
                **item,
                'vendor_amount': vendor_amt,
                'our_unit_price': our_up,
                'our_amount': our_amt,
            })

        vendor_subtotal = sum(i['our_amount'] for i in enriched)
        processed.append({
            'file': est['file'],
            'vendor': vendor,
            'project_name': proj_name,
            'items': enriched,
            'vendor_subtotal': vendor_subtotal,
        })

    vendor_grand  = sum(p['vendor_subtotal'] for p in processed)
    mgmt_fee      = round(vendor_grand * management_rate)
    labor_total   = round(labor_hours * labor_rate)
    subtotal      = vendor_grand + mgmt_fee + labor_total
    tax           = round(subtotal * tax_rate)
    total         = subtotal + tax

    totals = {
        'vendor_grand': vendor_grand,
        'mgmt_fee': mgmt_fee,
        'labor_total': labor_total,
        'subtotal': subtotal,
        'tax': tax,
        'total': total,
    }
    return processed, totals


def build_excel_estimate(all_estimates: list, settings: dict, output_path: str):
    processed, totals = _pre_calculate(all_estimates, settings)

    wb = openpyxl.Workbook()
    ws_main   = wb.active
    ws_main.title = '自社見積書'
    ws_detail = wb.create_sheet('業者別原価明細')

    _build_main_sheet(ws_main,   processed, settings, totals)
    _build_detail_sheet(ws_detail, processed, settings)

    wb.save(output_path)


# ─────────────────────────────────────────────────────────────────────────────
# Main sheet (client-facing)
# ─────────────────────────────────────────────────────────────────────────────

def _build_main_sheet(ws, processed, settings, totals):
    tax_rate        = settings['tax_rate']
    management_rate = settings['management_rate']
    labor_hours     = settings['labor_hours']
    labor_rate      = settings['labor_rate']
    company_name    = settings.get('company_name', '株式会社〇〇')
    today           = datetime.now().strftime('%Y年%m月%d日')

    # Column layout: No / 工事項目 / 規格仕様 / 数量 / 単位 / 単価 / 金額 / 備考
    COL_W = [6, 32, 22, 9, 7, 16, 16, 18]
    NCOLS = len(COL_W)
    for i, w in enumerate(COL_W, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    last_col = get_column_letter(NCOLS)  # 'H'

    # ── Row 1: title ────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 36
    ws.merge_cells(f'A1:{last_col}1')
    _set(ws['A1'], '見　積　書', bold=True, size=20, color='FFFFFF', bg=C_HEADER, h='center')

    # ── Row 2: issue date (left) / company name (right) ─────────────────
    ws.row_dimensions[2].height = 18
    ws.merge_cells('A2:D2')
    _set(ws['A2'], f'発行日：{today}　　有効期限：発行日より30日間', size=9)
    ws.merge_cells('E2:H2')
    _set(ws['E2'], company_name, bold=True, size=12, h='right')

    # ── Row 3: total amount banner ───────────────────────────────────────
    ws.row_dimensions[3].height = 28
    ws.merge_cells('A3:H3')
    _set(ws['A3'],
         f'御見積金額　￥{totals["total"]:,}　（消費税込）',
         bold=True, size=14, color=C_ACCENT, bg=C_LIGHT, h='center')

    # ── Row 4: spacer ───────────────────────────────────────────────────
    ws.row_dimensions[4].height = 6

    # ── Row 5: column headers ───────────────────────────────────────────
    ws.row_dimensions[5].height = 22
    for col, label in enumerate(
        ['No.', '工事項目', '規格・仕様', '数量', '単位', '単価（税抜）', '金額（税抜）', '備考'], 1
    ):
        _set(ws.cell(5, col), label, bold=True, size=9, color='FFFFFF', bg=C_ACCENT, h='center')

    # ── Data rows ────────────────────────────────────────────────────────
    r = 6
    item_no = 0

    for est in processed:
        vendor = est['vendor']

        # Vendor section header
        ws.row_dimensions[r].height = 18
        ws.merge_cells(f'A{r}:{last_col}{r}')
        _set(ws[f'A{r}'], f'【 {vendor} 】', bold=True, size=10, color=C_ACCENT, bg=C_SECTION)
        # Borders for merged row
        for c in range(1, NCOLS + 1):
            ws.cell(r, c).border = _thin(C_ACCENT)
        r += 1

        for item in est['items']:
            item_no += 1
            qty     = item.get('quantity')
            our_up  = item.get('our_unit_price')
            our_amt = item.get('our_amount')
            bg = C_WHITE if item_no % 2 == 1 else C_ALT

            row_vals = [
                (item_no,                  'center', '0'),
                (item.get('name', ''),     'left',   None),
                (item.get('spec', ''),     'left',   None),
                (qty,                      'right',  '0.##'),
                (item.get('unit', '式'),   'center', None),
                (our_up,                   'right',  '#,##0'),
                (our_amt if our_amt else None, 'right', '#,##0'),
                (item.get('notes', ''),    'left',   None),
            ]
            ws.row_dimensions[r].height = 15
            for c, (v, align, fmt) in enumerate(row_vals, 1):
                _set(ws.cell(r, c), v, size=9, bg=bg, h=align, fmt=fmt)
            r += 1

    # ── Our costs section ────────────────────────────────────────────────
    ws.row_dimensions[r].height = 18
    ws.merge_cells(f'A{r}:{last_col}{r}')
    _set(ws[f'A{r}'], '【 自社費用 】', bold=True, size=10, color=C_ACCENT, bg=C_SECTION)
    for c in range(1, NCOLS + 1):
        ws.cell(r, c).border = _thin(C_ACCENT)
    r += 1

    # Management fee
    item_no += 1
    mgmt_spec = f'工事費合計の {int(management_rate * 100)}%'
    for c, (v, align, fmt) in enumerate([
        (item_no,          'center', '0'),
        ('管理費',          'left',   None),
        (mgmt_spec,        'left',   None),
        (1,                'right',  '0'),
        ('式',             'center', None),
        (totals['mgmt_fee'], 'right', '#,##0'),
        (totals['mgmt_fee'], 'right', '#,##0'),
        ('',               'left',   None),
    ], 1):
        _set(ws.cell(r, c), v, size=9, bg=C_WHITE, h=align, fmt=fmt)
    ws.row_dimensions[r].height = 15
    r += 1

    # Labor
    item_no += 1
    labor_spec = f'{labor_hours}時間 × {labor_rate:,}円/時間'
    for c, (v, align, fmt) in enumerate([
        (item_no,            'center', '0'),
        ('自社工数費',        'left',   None),
        (labor_spec,         'left',   None),
        (labor_hours,        'right',  '0.##'),
        ('時間',             'center', None),
        (labor_rate,         'right',  '#,##0'),
        (totals['labor_total'], 'right', '#,##0'),
        ('',                 'left',   None),
    ], 1):
        _set(ws.cell(r, c), v, size=9, bg=C_ALT, h=align, fmt=fmt)
    ws.row_dimensions[r].height = 15
    r += 2  # spacer

    # ── Summary rows ─────────────────────────────────────────────────────
    summary = [
        ('小　計',                          totals['subtotal'], False),
        (f'消費税（{int(tax_rate * 100)}%）', totals['tax'],     False),
        ('合　計',                          totals['total'],    True),
    ]
    for label, amount, is_total in summary:
        ws.row_dimensions[r].height = 22 if is_total else 18
        ws.merge_cells(f'A{r}:F{r}')
        ws.merge_cells(f'G{r}:H{r}')
        bg   = C_WARN  if is_total else C_WHITE
        size = 12      if is_total else 10
        col  = C_ACCENT if is_total else '333333'
        _set(ws[f'A{r}'], label,  bold=is_total, size=size, color=col, bg=bg, h='right')
        _set(ws[f'G{r}'], amount, bold=is_total, size=size, color=col, bg=bg, h='right', fmt='#,##0')
        for c in range(1, NCOLS + 1):
            ws.cell(r, c).border = _thin(C_ACCENT if is_total else 'AAAAAA')
        r += 1

    ws.freeze_panes = 'A6'
    ws.print_area = f'A1:{last_col}{r}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.orientation = 'portrait'


# ─────────────────────────────────────────────────────────────────────────────
# Detail sheet (internal — shows vendor original + our prices)
# ─────────────────────────────────────────────────────────────────────────────

def _build_detail_sheet(ws, processed, settings):
    col_widths = [20, 30, 20, 9, 7, 15, 15, 15, 15]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Title
    ws.row_dimensions[1].height = 28
    ws.merge_cells('A1:I1')
    _set(ws['A1'], '業者別原価明細（社内資料）', bold=True, size=14,
         color='FFFFFF', bg=C_HEADER, h='center')

    # Headers
    ws.row_dimensions[2].height = 18
    headers = ['業者名', '工事項目', '規格・仕様', '数量', '単位',
               '業者単価', '業者金額', '自社単価', '自社金額']
    for c, h in enumerate(headers, 1):
        _set(ws.cell(2, c), h, bold=True, size=9, color='FFFFFF', bg=C_ACCENT, h='center')

    r = 3
    for est in processed:
        vendor = est['vendor']
        for i, item in enumerate(est['items']):
            bg = C_WHITE if i % 2 == 0 else C_ALT
            vals = [
                (vendor,                        'left',   None),
                (item.get('name', ''),          'left',   None),
                (item.get('spec', ''),          'left',   None),
                (item.get('quantity'),          'right',  '0.##'),
                (item.get('unit', '式'),        'center', None),
                (item.get('unit_price'),        'right',  '#,##0'),
                (item.get('vendor_amount'),     'right',  '#,##0'),
                (item.get('our_unit_price'),    'right',  '#,##0'),
                (item.get('our_amount'),        'right',  '#,##0'),
            ]
            ws.row_dimensions[r].height = 15
            for c, (v, align, fmt) in enumerate(vals, 1):
                _set(ws.cell(r, c), v, size=9, bg=bg, h=align, fmt=fmt)
            r += 1

    # Grand total row
    ws.row_dimensions[r].height = 20
    ws.merge_cells(f'A{r}:H{r}')
    _set(ws[f'A{r}'], '自社合計（税抜）', bold=True, size=10, color='FFFFFF', bg=C_ACCENT, h='right')
    grand = sum(i['our_amount'] for e in processed for i in e['items'])
    _set(ws.cell(r, 9), grand, bold=True, size=10, color='FFFFFF', bg=C_ACCENT, h='right', fmt='#,##0')

    ws.freeze_panes = 'A3'
