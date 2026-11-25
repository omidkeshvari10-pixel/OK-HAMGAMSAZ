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
    if not re.fullmatch(r'\d+', s):
        return ''
    if int(s) == 0:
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
        except Exception:
            return None
    s = norm(v).replace(',', '').replace('٬', '').replace('٫', '.')
    s = re.sub(r'[^0-9.\-]', '', s)
    try:
        return float(s) if s else None
    except Exception:
        return None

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

HIS_OUTPUT_HEADERS = ['کد دارو', 'قیمت فروش', 'گروه خاص']

def read_sheets(path):
    ext = Path(path).suffix.lower()
    engine = 'xlrd' if ext == '.xls' else 'openpyxl'
    return pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine=engine)

def find_header(df, fields, required, scan=50):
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

def safe_text(value):
    if value is None:
        return ''
    try:
        if pd.isna(value):
            return ''
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def load_his(path):
    _, df, hr, cols = choose_sheet(path, HIS_FIELDS, ['national_code', 'drug_code', 'sale'], 'HIS')
    items = []
    invalid = 0
    for _, r in df.iloc[hr + 1:].iterrows():
        raw_code = cell(r, cols, 'national_code')
        code = code5(raw_code)
        if not code:
            if safe_text(raw_code) and norm(raw_code) not in ('nan', 'none'):
                invalid += 1
            continue
        items.append({
            'code': code,
            'drug_code': cell(r, cols, 'drug_code'),
            'sale': num(cell(r, cols, 'sale')),
            'name': safe_text(cell(r, cols, 'name')),
        })
    if not items:
        raise ValueError('هیچ ردیف معتبر با «کد ملی» پنج‌رقمی در فایل HIS پیدا نشد.')
    return items, invalid


def load_mdp(path):
    _, df, hr, cols = choose_sheet(path, MDP_FIELDS, ['code', 'name', 'subsidy', 'org_total', 'price', 'total', 'share', 'date'], 'MDP')
    # تمام ستون‌های فایل MDP، نه فقط ستون‌های شناخته‌شده، عیناً و به همان ترتیب حفظ می‌شوند.
    headers = [safe_text(v) for v in df.iloc[hr].tolist()]
    rows = []
    for _, r in df.iloc[hr + 1:].iterrows():
        code = code5(cell(r, cols, 'code'))
        if not code:
            continue
        values = [v for v in r.tolist()]
        rows.append({
            'code': code,
            'values': values,
            'name': safe_text(cell(r, cols, 'name')),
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

    wb = Workbook()
    ws = wb.active
    ws.title = 'گزارش همگام‌سازی'
    output_headers = mdp_headers + HIS_OUTPUT_HEADERS
    ws.append(output_headers)

    unmatched = []
    counts = {'matched_rows': 0, 'yellow': 0, 'red': 0, 'green': 0, 'group_special': 0}
    fills = {
        'yellow': PatternFill('solid', fgColor='FFF2CC'),
        'red': PatternFill('solid', fgColor='F4CCCC'),
        'green': PatternFill('solid', fgColor='D9EAD3'),
    }
    output_rows = []
    row_col_idx = next((i for i, header in enumerate(mdp_headers)
                        if compact(header) in (compact('ردیف'), compact('رديف'))), None)

    for h in his_items:
        candidates = by_code.get(h['code'], [])
        if not candidates:
            unmatched.append([h['code'], h['drug_code'], h['name'], clean_num(h['sale']), 'کد ملی در MDP پیدا نشد'])
            continue
        # کد ژنریک پنج‌رقمی تنها معیار تطبیق است؛ تمام ردیف‌های MDP برای آن کد حفظ می‌شوند.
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
            row.extend([h['drug_code'], clean_num(sale), clean_num(special)])
            # مرتب‌سازی الفبایی انگلیسی بر اساس عنوان دارو؛ مرتب‌سازی پایدار است.
            sort_name = (m.get('name') or '').strip().casefold()
            output_rows.append((sort_name, row, color))
            counts['matched_rows'] += 1

    output_rows.sort(key=lambda item: item[0])
    for sequence, (_, row, color) in enumerate(output_rows, start=1):
        # شماره ردیف خروجی همیشه از ۱ شروع شده و پیوسته افزایش می‌یابد.
        if row_col_idx is not None:
            row[row_col_idx] = sequence
        ws.append(row)
        if color:
            for c in ws[ws.max_row]:
                c.fill = fills[color]

    header_fill = PatternFill('solid', fgColor='17365D')
    header_font = Font(name='Tahoma', bold=True, color='FFFFFF')
    thin = Side(style='hair', color='D9E1F2')
    for c in ws[1]:
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 52
    ws.sheet_view.rightToLeft = True
    widths = [14] * len(output_headers)
    if widths:
        widths[0] = 9
    if len(widths) > 2:
        widths[2] = 38
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = Border(bottom=thin)
        for idx in (6,7,8,9,len(mdp_headers)+2,len(mdp_headers)+3):
            if idx <= len(row):
                row[idx-1].number_format = '#,##0.##'

    summary = wb.create_sheet('خلاصه گزارش')
    summary.append(['شاخص', 'مقدار'])
    stats = [
        ('زمان تولید', datetime.now().strftime('%Y-%m-%d %H:%M')),
        ('ردیف‌های معتبر HIS', len(his_items)),
        ('ردیف‌های تطبیق‌یافته خروجی', counts['matched_rows']),
        ('زرد؛ مبلغ تعهد بیشتر از قیمت فروش', counts['yellow']),
        ('قرمز؛ مبلغ تعهد کمتر از قیمت فروش', counts['red']),
        ('سبز؛ مبالغ برابر', counts['green']),
        ('ردیف‌های گروه خاص', counts['group_special']),
        ('کدهای HIS بدون تطبیق', len(unmatched)),
        ('ردیف‌های HIS با کد نامعتبر/غیرقابل‌خواندن', invalid_his),
    ]
    for item in stats:
        summary.append(list(item))
    for c in summary[1]:
        c.fill = header_fill
        c.font = header_font
    summary.column_dimensions['A'].width = 52
    summary.column_dimensions['B'].width = 24
    summary.sheet_view.rightToLeft = True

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
    for col, width in {'A':22,'B':20,'C':38,'D':20,'E':32}.items():
        no_match.column_dimensions[col].width = width

    for sh in wb.worksheets:
        sh.sheet_view.showGridLines = False
    return wb, counts, len(unmatched)
