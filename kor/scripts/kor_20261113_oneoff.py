"""
KOR 20261113 일회성 정제 스크립트 (2026-11-13)

입력 양식(붙여넣기): No | Code | TYPE | Brand | Product name | ETC | Shaft | Material | Flex | PRICE | BOX
  - Product name = 모델 + 세트구성 (예: 'G430 4,5,6,7,8,9,W')
  - Material 별도 컬럼 (Shaft 문자열에 소재 없음)

사용자 확인 사항 (2026-11-13):
  - Code 컬럼을 NO로 간주 → 출력 6컬럼 BOX | NO(=Code) | TYPE | PRODUCT NAME | SPECIFICATION | PRICE
  - 'M2  5,6,...' 이중공백 → 모델 'M2' / 세트 '5,6,7,...' 분리
  - PING GLe2 드라이버(로프트 미기재) → 11.5° 로 등록
  - 'P790(3)' (3세대) → 'P790(2021)' (연도 규칙으로 'P790 (2021)' 표기)
  - 'mizuno pro243' → 'Mizuno Pro 243'
  - PRICE: CAD 원본 값 그대로

기존 kor_refine.py / kor_raw_reader.py 는 수정하지 않음.
표기 규칙은 kor_mapping / shared.common 모듈과 20260912 일회성 로직을 그대로 재사용.
"""
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..')))

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

from kor_mapping import fix_brand, get_flex_short, get_flex_full, apply_xxio_rule, MODEL_FALLBACK
from shared.common.flex import resolve_flex_short
from shared.common.set_contents import normalize_club_token

# ── 원본 데이터 (붙여넣기 그대로) ───────────────────────────────
# No, Code, TYPE, Brand, Product name, ETC, Shaft, Material, Flex, PRICE, BOX
RAW = [
    (1, '26115001', 'Iron', 'Ping', 'G430 4,5,6,7,8,9,W', 'Lefty', 'N.S.PRO 950GH neo', 'Steel', 'S', 668, 'A'),
    (2, '26115004', 'Iron', 'TaylorMade', 'SIM2 5,6,7,8,9,P,A,S', '', 'KBS MAX MT 85', 'Steel', 'R', 431, 'A'),
    (3, '26115006', 'Iron', 'Mizuno', 'JPX923 4,5,6,7,8,9,P', '', 'N.S.PRO MODUS3 TOUR105', 'Steel', 'S', 560, 'A'),
    (4, '26115007', 'Iron', 'Mizuno', 'JPX923 5,6,7,8,9,P', '', 'Dynamic Gold 105 S200', 'Steel', 'S', 539, 'A'),
    (5, '26115009', 'Iron', 'TaylorMade', 'STEALTH HD 6,7,8,9,P,A,S', 'Women', 'TM40', 'Graphite', 'L', 485, 'A'),
    (6, '26115011', 'Iron', 'TaylorMade', 'P790(3) 5,6,7,8,9,P', '', 'N.S.PRO MODUS3 TOUR105', 'Steel', 'S', 625, 'A'),
    (7, '26115013', 'Iron', 'TaylorMade', 'P770 5,6,7,8,9,P', '', 'N.S.PRO MODUS3 TOUR105', 'Steel', 'S', 485, 'A'),
    (8, '26115014', 'Iron', 'SRIXON', 'ZX5 MK2 4,5,6,7,8,9,P', '', 'N.S.PRO 950GH neo DST', 'Steel', 'S', 593, 'A'),
    (9, '26115002', 'Iron', 'TaylorMade', 'M2  5,6,7,8,9,P,S', 'Lefty', 'REAX 88', 'Steel', 'R', 323, 'B'),
    (10, '26115003', 'Iron', 'Mizuno', 'JPX850  4,5,6,7,8,9,P', 'Lefty', 'N.S.PRO 950GH', 'Steel', 'R', 366, 'B'),
    (11, '26115005', 'Iron', 'Mizuno', 'JPX923 4,5,6,7,8,9,P', '', 'Dynamic Gold 120 S200', 'Steel', 'S', 582, 'B'),
    (12, '26115008', 'Iron', 'TaylorMade', 'Qi 5,6,7,8,9,P,A,S', '', 'N.S.PRO 820GH', 'Steel', 'R', 636, 'B'),
    (13, '26115010', 'Iron', 'TaylorMade', 'STEALTH 7,8,9,P,A,S', 'Women', 'TM40', 'Graphite', 'L', 485, 'B'),
    (14, '26115012', 'Iron', 'TaylorMade', 'M2 5,6,7,8,9,P,S', '', 'REAX 88', 'Steel', 'R', 302, 'B'),
    (15, '26115015', 'Iron', 'Mizuno', 'mizuno pro243 5,6,7,8,9,P', '', 'N.S.PRO MODUS3 TOUR105', 'Steel', 'S', 506, 'B'),
    (16, '26115016', 'Iron', 'Mizuno', 'JPX925 5,6,7,8,9,P', '', 'N.S.PRO MODUS3 TOUR105', 'Steel', 'R', 636, 'B'),
    (17, '26115017', 'Driver', 'Ping', 'GLe2 1W', 'Women', 'ULT240J', 'Graphite', 'L', 215, 'B'),
    (18, '26115018', 'Driver', 'Ping', 'GLe2 1W', 'Women', 'ULT240J', 'Graphite', 'L', 215, 'B'),
]

COLUMNS = ['No', 'Code', 'TYPE', 'Brand', 'Product name', 'ETC', 'Shaft', 'Material', 'Flex', 'PRICE', 'BOX']

# 사용자 확인 보정 (2026-11-13)
MODEL_FIX = {
    'P790(3)': 'P790(2021)',          # 3세대 → 연도 표기
    'mizuno pro243': 'Mizuno Pro 243',
}
DRIVER_LOFT = {'GLe2': 11.5}         # 로프트 미기재 → 사용자 지정

MATERIAL_RE = re.compile(r'(?i)\s*\b(steel|graphite)\b\s*$')
LOFT_BARE_RE = re.compile(r'^\d{2}$')   # '48' → '48*' → '48°' (2026-08-22 표준)
SET_TAIL_RE = re.compile(r'\s+([0-9A-Za-z*#]+(?:\s*,\s*[0-9A-Za-z*#]+)+)\s*$')


def split_shaft(shaft_raw):
    """'N.S.PRO 950GH Neo Steel' → ('N.S.PRO 950GH Neo', 'Steel')"""
    s = str(shaft_raw).strip()
    m = MATERIAL_RE.search(s)
    if m:
        return MATERIAL_RE.sub('', s).strip(), m.group(1).capitalize()
    return s, 'Steel'


def split_model_year(model_raw):
    """'T300(2021)' → ('T300', '2021')"""
    s = re.sub(r'\s+', ' ', str(model_raw).strip())
    yr = re.search(r'\((\d{4})\)', s)
    year = yr.group(1) if yr else ''
    s = re.sub(r'\s*\(\d{4}\)', '', s).strip()
    return (s or MODEL_FALLBACK), year


def parse_iron_pcs(v):
    """'6pcs (#6,7,8,9,P,48)' → (6, ['6','7','8','9','P','48'])"""
    s = str(v).strip()
    if not s:
        return 0, []
    mn = re.match(r'\s*(\d+)\s*pcs', s, re.I)
    mi = re.search(r'\((.*?)\)', s)
    toks = [t.strip().lstrip('#') for t in mi.group(1).split(',') if t.strip()] if mi else []
    n = int(mn.group(1)) if mn else len(toks)
    return n, toks


def format_set(toks):
    """표준 세트 표기 '#6,7,8,9,PW,48°'  (2자리 숫자 단독 → 도수 표기)"""
    out = []
    for t in toks:
        t2 = t + '*' if LOFT_BARE_RE.match(t) else t
        out.append(normalize_club_token(t2))
    return ('#' + ','.join(out)) if out else ''


def build_iron(r):
    brand = fix_brand(r['Brand'])
    model, year = split_model_year(r['Model'])
    model = apply_xxio_rule(brand, model)
    n, toks = parse_iron_pcs(r['Iron pcs'])

    gen = str(r['Gen']).strip().lower()
    flex_raw = str(r['Flex']).strip().upper()
    women = ('women' in gen) or ('lad' in gen) or flex_raw == 'L'
    lefty = 'left' in gen

    flex_short = get_flex_short(flex_raw)
    if not women:
        flex_short = resolve_flex_short(flex_short, 'Iron Set')
    flex_full = get_flex_full(flex_short)

    shaft_name, material = split_shaft(r['Shaft'])

    # PRODUCT NAME
    year_disp = f" ({year})" if year and int(year) >= 2020 else ''
    parts = [f"{brand} Iron Set", f"{model}{year_disp}"]
    if n:
        parts.append(f"{n}pcs")
    if lefty:
        parts.append('Lefty')
    if not women:
        parts.append(flex_short)
    name = ' / '.join([p for p in parts if p and p.strip()])
    if women:
        name += ' / Women'

    # SPECIFICATION : shaft → flex → set → gender/hand
    shaft_disp = f"{shaft_name} {material} shaft" if shaft_name else f"{material} shaft"
    spec = [shaft_disp]
    if flex_full:
        spec.append(flex_full)
    clubs = format_set(toks)
    if clubs:
        spec.append(f"{n}pcs({clubs})")
    elif n:
        spec.append(f"{n}pcs")
    spec.append(f"{'Women' if women else 'Men'}'s {'left' if lefty else 'right'}-handed")

    return 'Iron Set', name, ', '.join(spec)




def split_product(pn):
    """'G430 4,5,6,7,8,9,W' → ('G430', ['4','5',...,'W']); 'M2  5,6' 이중공백 정리"""
    s = re.sub(r'\s+', ' ', str(pn).strip())
    m = SET_TAIL_RE.search(s)
    toks = []
    if m:
        toks = [t.strip() for t in m.group(1).split(',') if t.strip()]
        s = s[:m.start()].strip()
    s = MODEL_FIX.get(s, s)
    return s, toks


def iron_from_row(r):
    """붙여넣기 행 → 20260912 build_iron 입력 형태로 변환"""
    model, toks = split_product(r['Product name'])
    shaft = f"{str(r['Shaft']).strip()} {str(r['Material']).strip()}".strip()
    return {
        'Brand': r['Brand'], 'Model': model,
        'Iron pcs': f"{len(toks)}pcs (#{','.join(toks)})" if toks else '',
        'Gen': r['ETC'], 'Flex': r['Flex'], 'Shaft': shaft,
    }


def build_driver(r):
    """Driver — NAME '{Brand} Driver / {Model} / {loft}° / [Lefty /] {Flex} [/ Women]'
    SPEC '{Shaft} {Material} shaft, {loft} degrees, {flex-full}, {gender}'s {hand}-handed'"""
    brand = fix_brand(r['Brand'])
    s = re.sub(r'\s+', ' ', str(r['Product name']).strip())
    s = re.sub(r'(?i)\s*\b1W\b', '', s).strip()
    model, year = split_model_year(MODEL_FIX.get(s, s))
    model = apply_xxio_rule(brand, model)
    loft = DRIVER_LOFT.get(model, 0.0)

    gen = str(r['ETC']).strip().lower()
    flex_raw = str(r['Flex']).strip().upper()
    women = ('women' in gen) or ('lad' in gen) or flex_raw == 'L'
    lefty = 'left' in gen
    flex_short = get_flex_short(flex_raw)
    if not women:
        flex_short = resolve_flex_short(flex_short, 'Driver')
    flex_full = get_flex_full(flex_short)

    year_disp = f" ({year})" if year and int(year) >= 2020 else ''
    parts = [f"{brand} Driver", f"{model}{year_disp}"]
    if loft > 0:
        parts.append(f"{loft:.1f}°")
    if lefty:
        parts.append('Lefty')
    if not women:
        parts.append(flex_short)
    name = ' / '.join([p for p in parts if p and p.strip()])
    if women:
        name += ' / Women'

    shaft_name = str(r['Shaft']).strip()
    material = str(r['Material']).strip() or 'Graphite'
    spec = [f"{shaft_name} {material} shaft" if shaft_name else f"{material} shaft"]
    if loft > 0:
        spec.append(f"{loft:.1f} degrees")
    if flex_full:
        spec.append(flex_full)
    spec.append(f"{'Women' if women else 'Men'}'s {'left' if lefty else 'right'}-handed")
    return 'Driver', name, ', '.join(spec)


def save_excel(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Shopify_Ready'

    thin = Side(style='thin', color='CCCCCC')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    hdr_fill = PatternFill('solid', start_color='1F4E79')
    no_fill = PatternFill(fill_type=None)
    data_font = Font(name='Arial', size=10)
    center_a = Alignment(horizontal='center', vertical='center')
    left_a = Alignment(horizontal='left', vertical='center', wrap_text=True)

    headers = ['BOX', 'NO', 'TYPE', 'PRODUCT NAME', 'SPECIFICATION', 'PRICE']
    widths = [8, 12, 12, 60, 90, 12]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, center_a, border
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, row in enumerate(rows, 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.font, c.border, c.fill = data_font, border, no_fill
            c.alignment = left_a if ci in (4, 5) else center_a
        ws.row_dimensions[ri].height = 30
    ws.freeze_panes = 'A2'
    wb.save(path)
    print(f"저장 완료: {path}")



def main():
    here = os.path.dirname(os.path.abspath(__file__))
    in_path = os.path.abspath(os.path.join(here, '..', 'input', '20261113_KOR_raw.xlsx'))
    out_path = os.path.abspath(os.path.join(here, '..', 'excel-results', 'KOR_Shopify_Ready_20261113.xlsx'))

    df_in = pd.DataFrame(RAW, columns=COLUMNS)
    df_in.to_excel(in_path, sheet_name='KOR_raw', index=False)
    print(f"입력 원본 저장: {in_path} ({len(df_in)}행)")

    out_rows = []
    for _, r in df_in.iterrows():
        typ = str(r['TYPE']).strip().lower()
        if typ == 'driver':
            t, name, spec = build_driver(r)
        else:
            t, name, spec = build_iron(iron_from_row(r))
        out_rows.append([str(r['BOX']), str(r['Code']), t, name, spec, float(r['PRICE'])])

    save_excel(out_rows, out_path)

    try:
        from shared.common.validate import validate_file
        issues = validate_file(out_path)
        print(f"출력 검증: {'통과 ✓' if not issues else str(len(issues)) + '건 경고'}")
        for it in issues[:20]:
            print('   -', it)
    except Exception as e:
        print(f"검증 스킵: {e}")

    print()
    for row in out_rows:
        print(f"{row[0]} | {row[1]} | {row[2]:<8} | {row[3]}")
        print(f"        └ {row[4]}   [${row[5]:g}]")


if __name__ == '__main__':
    main()
