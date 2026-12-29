# -*- coding: utf-8 -*-
"""Core processing for Hamgam Saz OK (HIS inventory + MDP)."""
import re
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TRANS = str.maketrans({
    'ي':'ی','ى':'ی','ك':'ک','ؤ':'و','أ':'ا','إ':'ا','ۀ':'ه','ة':'ه',
    '۰':'0','۱':'1','۲':'2','۳':'3','۴':'4','۵':'5','۶':'6','۷':'7','۸':'8','۹':'9'
})

def norm(v):
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    s = str(v).translate(TRANS).replace('\u200c', ' ').replace('\u200f', ' ').replace('\ufeff', ' ')
    return re.sub(r'\s+', ' ', s).strip().lower()

def compact(v):
    return re.sub(r'\s+', '', norm(v))

def code5(v):
    s = norm(v)
    s = re.sub(r'\.0+$', '', s)
    if not re.fullmatch(r'\d+', s) or int(s) == 0:
        return ''
    return s.zfill(5) if len(s) <= 5 else ''

def num(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, str) and not v.strip():
        return None
    if isinstance(v, (int, float)):
        try:
            return float(v)
        except (TypeError, ValueError):
            return None
    s = norm(v).replace(',', '').replace('٬', '').replace('٫', '.')
    s = re.sub(r'[^0-9.\-]', '', s)
    if not s:
        return None
    # HIS exports sometimes use dots as thousands separators (150.000 or 2.800.000).
    if re.fullmatch(r'\d{1,3}(?:\.\d{3})+', s):
        s = s.replace('.', '')
    elif s.count('.') > 1:
        s = s.replace('.', '')
    try:
        return float(s)
    except ValueError:
        return None

def his_sale(v):
    """Normalize HIS sale price to Rials; some exports store thousands of Rials."""
    n = num(v)
    if n is None:
        return None
    return n * 1000 if 0 < abs(n) < 10000 else n

def clean_text(v):
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    s = str(v).replace('_x000D_', ' ').replace('\r', ' ').replace('\n', ' ')
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', s)
    return re.sub(r'\s+', ' ', s).strip()

def clean_num(v):
    if v is None:
        return None
    return int(v) if float(v).is_integer() else v

MDP_FIELDS = {
    'row': ['ردیف', 'رديف'],
    'code': ['کد ژنریک', 'کد ژنريک'],
    'name': ['عنوان', 'نام دارو', 'نام دارو/خدمت'],
    'form': ['شکل', 'فرم', 'شکل دارویی'],
    'dose': ['دوز', 'قدرت'],
    'subsidy': ['یارانه ارزی', 'يارانه ارزي'],
    'org_total': ['مبلغ سهم سازمان با احتساب یارانه ارزی', 'مبلغ سهم سازمان با احتساب يارانه ارزي'],
    'price': ['قیمت', 'قيمت'],
    'total': ['قیمت کل مورد در تعهد با احتساب یارانه ارزی', 'قیمت کل مورد درتعهد با احتساب یارانه ارزی', 'قيمت کل مورد درتعهد با احتساب يارانه ارزي'],
    'share': ['سهم سازمان'],
    'date': ['تاریخ اعمال', 'تاريخ اعمال'],
}
HIS_FIELDS = {
    'national_code': ['کد ملی', 'كد ملي', 'کدملی', 'كدملی'],
    'drug_code': ['کد دارو', 'كد دارو'],
    'sale': ['قیمت فروش', 'قيمت فروش', 'قيمت فروش داروخانه'],
    'name': ['نام دارو', 'نام کالا', 'نام داروخانه'],
}

def read_sheets(path):
    ext = Path(path).suffix.lower()
    engine = 'xlrd' if ext == '.xls' else 'openpyxl'
    return pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine=engine)

def find_header(df, fields, required, scan=60):
    for ri in range(min(len(df), scan)):
        vals = [compact(x) for x in df.iloc[ri].tolist()]
        found = {}
        for key, aliases in fields.items():
            for alias in aliases:
                a = compact(alias)
                if a in vals:
                    found[key] = vals.index(a)
                    break
        if all(k in found for k in required):
            return ri, found
    return None, {}

def choose_sheet(path, fields, required, label):
    for sn, df in read_sheets(path).items():
        hr, cols = find_header(df, fields, required)
        if hr is not None:
            return sn, df, hr, cols
    required_labels = {'national_code':'کد ملی', 'drug_code':'کد دارو', 'sale':'قیمت فروش',
                       'code':'کد ژنریک', 'name':'عنوان', 'subsidy':'یارانه ارزی',
                       'price':'قیمت', 'total':'قیمت کل مورد در تعهد', 'share':'سهم سازمان'}
    missing = '، '.join(required_labels.get(k, k) for k in required)
    raise ValueError(f'ستون‌های ضروری در فایل {label} پیدا نشد: {missing}')

def cell(row, cols, key):
    i = cols.get(key)
    return row.iloc[i] if i is not None and i < len(row) else None

def load_his(path):
    _, df, hr, cols = choose_sheet(path, HIS_FIELDS, ['national_code', 'drug_code', 'sale'], 'HIS')
    # Some HIS exports repeat «کد ملی» across O:Q; use the first valid code in those columns.
    code_aliases = {compact(x) for x in HIS_FIELDS['national_code']}
    code_cols = [i for i, value in enumerate(df.iloc[hr].tolist()) if compact(value) in code_aliases]
    items = []
    invalid = 0
    for _, r in df.iloc[hr + 1:].iterrows():
        candidates = [r.iloc[i] for i in code_cols if i < len(r)]
        raw_code = next((v for v in candidates if code5(v)), candidates[0] if candidates else cell(r, cols, 'national_code'))
        code = code5(raw_code)
        if not code:
            if any(clean_text(v) for v in candidates):
                invalid += 1
            continue
        items.append({
            'code': code,
            'drug_code': clean_text(cell(r, cols, 'drug_code')),
            'sale': his_sale(cell(r, cols, 'sale')),
            'name': clean_text(cell(r, cols, 'name')),
        })
    if not items:
        raise ValueError('هیچ ردیف معتبر با «کد ملی» پنج‌رقمی در فایل HIS پیدا نشد.')
    return items, invalid

def load_mdp(path):
    _, df, hr, cols = choose_sheet(path, MDP_FIELDS,
        ['code', 'name', 'subsidy', 'org_total', 'price', 'total', 'share', 'date'], 'MDP')
    headers = [clean_text(v) for v in df.iloc[hr].tolist()]
    rows = []
    for _, r in df.iloc[hr + 1:].iterrows():
        code = code5(cell(r, cols, 'code'))
        if not code:
            continue
        values = [v for v in r.tolist()]
        rows.append({
            'code': code,
            'values': values,
            'name': clean_text(cell(r, cols, 'name')),
            'price': num(cell(r, cols, 'price')),
            'total': num(cell(r, cols, 'total')),
        })
    if not rows:
        raise ValueError('در فایل MDP هیچ ردیف دارای کد ژنریک معتبر پیدا نشد.')
    return headers, rows

def make_workbook(his_items, mdp_headers, mdp_rows, invalid_his=0):
    by_code = {}
    for m in mdp_rows:
        by_code.setdefault(m['code'], []).append(m)

    code_col_idx = next((i for i, h in enumerate(mdp_headers)
                         if compact(h) in {compact(x) for x in MDP_FIELDS['code']}), 1)
    row_col_idx = next((i for i, h in enumerate(mdp_headers)
                        if compact(h) in {compact(x) for x in MDP_FIELDS['row']}), 0)

    wb = Workbook()
    ws = wb.active
    ws.title = 'گزارش همگام‌سازی'
    output_headers = list(mdp_headers)
    output_headers.insert(code_col_idx + 1, 'کد دارو')
    output_headers.extend(['قیمت فروش', 'گروه خاص'])
    ws.append(output_headers)

    unmatched = []
    counts = {'matched_rows': 0, 'yellow': 0, 'red': 0, 'green': 0, 'group_special': 0}
    fills = {
        'yellow': PatternFill('solid', fgColor='FFFFF2CC'),
        'red': PatternFill('solid', fgColor='FFF4CCCC'),
        'green': PatternFill('solid', fgColor='FFD9EAD3'),
    }
    output_rows = []
    for h in his_items:
        candidates = by_code.get(h['code'], [])
        if not candidates:
            unmatched.append([h['code'], h['drug_code'], h['name'], clean_num(h['sale']), 'کد ملی در MDP پیدا نشد'])
            continue
        for m in candidates:
            sale = h['sale']
            total = m['total']
            special = None
            color = None
            if sale is not None and total is not None:
                if total > sale:
                    color = 'yellow'
                    counts['yellow'] += 1
                elif total < sale:
                    color = 'red'
                    counts['red'] += 1
                    special = m['price'] * 3 if m['price'] is not None else None
                    if special is not None:
                        counts['group_special'] += 1
                else:
                    color = 'green'
                    counts['green'] += 1
            row = list(m['values'])
            if len(row) < len(mdp_headers):
                row.extend([None] * (len(mdp_headers) - len(row)))
            row = row[:len(mdp_headers)]
            row[code_col_idx] = m['code']
            row.insert(code_col_idx + 1, h['drug_code'])
            row.extend([clean_num(sale), clean_num(special)])
            output_rows.append(((m.get('name') or '').strip().casefold(), row, color))
            counts['matched_rows'] += 1

    output_rows.sort(key=lambda item: item[0])
    for sequence, (_, row, color) in enumerate(output_rows, start=1):
        if row_col_idx is not None:
            row[row_col_idx] = sequence
        ws.append(row)
        if color:
            for c in ws[ws.max_row]:
                c.fill = fills[color]

    header_fill = PatternFill('solid', fgColor='FF17365D')
    header_font = Font(name='Tahoma', bold=True, color='FFFFFFFF')
    thin = Side(style='hair', color='FFD9E1F2')
    for c in ws[1]:
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 38
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    widths = [10, 15, 18, 38, 42, 16, 22, 16, 30, 18, 34, 16, 18, 18, 18]
    for i in range(1, len(output_headers) + 1):
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1] if i <= len(widths) else 18
    sale_col = len(output_headers) - 1
    special_col = len(output_headers)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = Border(bottom=thin)
        for col_idx in (sale_col, special_col):
            row[col_idx - 1].number_format = '#,##0'

    summary = wb.create_sheet('خلاصه گزارش')
    summary.append(['شاخص', 'مقدار'])
    stats = [
        ('ردیف‌های معتبر HIS', len(his_items)),
        ('ردیف‌های تطبیق‌یافته خروجی', counts['matched_rows']),
        ('زرد؛ مبلغ تعهد بیشتر از قیمت فروش', counts['yellow']),
        ('قرمز؛ مبلغ تعهد کمتر از قیمت فروش', counts['red']),
        ('سبز؛ مبالغ برابر', counts['green']),
        ('ردیف‌های گروه خاص', counts['group_special']),
        ('کدهای HIS بدون تطبیق', len(unmatched)),
        ('کدهای نامعتبر/غیرقابل‌خواندن HIS', invalid_his),
    ]
    for item in stats:
        summary.append(list(item))
    for c in summary[1]:
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal='center', vertical='center')
    summary.freeze_panes = 'A2'
    summary.column_dimensions['A'].width = 48
    summary.column_dimensions['B'].width = 20
    summary.sheet_view.rightToLeft = True
    summary.sheet_view.showGridLines = False

    no_match = wb.create_sheet('بدون تطبیق')
    no_match.append(['کد ژنریک (کد ملی HIS)', 'کد دارو HIS', 'نام دارو در HIS', 'قیمت فروش', 'علت'])
    for item in unmatched:
        no_match.append(item)
    for c in no_match[1]:
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    no_match.freeze_panes = 'A2'
    no_match.auto_filter.ref = no_match.dimensions
    no_match.sheet_view.rightToLeft = True
    no_match.sheet_view.showGridLines = False
    for col, width in {'A':22,'B':18,'C':38,'D':18,'E':32}.items():
        no_match.column_dimensions[col].width = width
    for row in no_match.iter_rows(min_row=2):
        row[3].number_format = '#,##0'
        for c in row:
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    return wb, counts, len(unmatched)
