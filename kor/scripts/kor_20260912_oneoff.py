"""
KOR 20260912 일회성 정제 스크립트 (2026-09-12)

사용자 확인 사항:
  - 입력만 변환: 붙여넣기 데이터 → KOR_raw 유사 양식(+Code/Gen) 입력 xlsx 생성
  - 출력 7컬럼: BOX | NO | CODE | TYPE | PRODUCT NAME | SPECIFICATION | PRICE
  - Wedge: 샤프트/플렉스 포함
  - PRICE: P_CAD 원본 그대로 (No.7 = 50 유지)

기존 kor_refine.py / kor_raw_reader.py 는 수정하지 않음.
표기 규칙은 kor_mapping / shared.common 모듈을 그대로 재사용.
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
# NO, Code, Type, Gen, Brand, Product, Model, Iron pcs, Shaft(소재포함), Flex, P_CAD, BOX, P_KWN
RAW = [
    (1, '26095002', 'Iron', '', 'Titleist', 'T300(2021)  6,7,8,9,P,48*', 'T300(2021)', '6pcs (#6,7,8,9,P,48)', 'N.S.PRO 950GH Neo Steel', 'R', 419, 1, 400000),
    (2, '26095006', 'Iron', '', 'TaylorMade', 'P770(2020)  5,6,7,8,9,P', 'P770(2020)', '6pcs (#5,6,7,8,9,P)', 'N.S.PRO MODUS3 TOUR105 Steel', 'S', 492, 1, 470000),
    (3, '26095007', 'Iron', 'Women', 'TaylorMade', 'M6 6,7,8,9,P,A,S', 'M6', '7pcs (#6,7,8,9,P,A,S)', 'TM4 Graphite', 'L', 345, 1, 330000),
    (4, '26095008', 'Iron', '', 'Ping', 'G400 5,6,7,8,9,P,W,U,S', 'G400', '9pcs (#5,6,7,8,9,P,W,U,S)', 'AWT T2.0 LITE Steel', 'R', 356, 1, 340000),
    (5, '26095011', 'Iron', '', 'Ping', 'G430 6,7,8,9,P,W', 'G430', '6pcs (#6,7,8,9,P,W)', 'AWT T2.0 LITE Steel', 'S', 523, 1, 500000),
    (6, '26095015', 'Iron', '', 'Mizuno', 'JPX850 5,6,7,8,9,P,A,S', 'JPX850', '8pcs (#5,6,7,8,9,P,A,S)', 'N.S.PRO 950GH Steel', 'R', 262, 1, 250000),
    (7, '26095016', 'Wedge', '', 'SPOTIN', '52.0 Wedge', '52.0', '', 'Dynamic Gold S200 Steel', 'S', 50, 1, 500000),
    (8, '26095022', 'Iron', '', 'Mizuno', 'JPX921 5,6,7,8,9,P', 'JPX921', '6pcs (#5,6,7,8,9,P)', 'Dynamic Gold 95 R300 Steel', 'R', 377, 1, 360000),
    (9, '26095001', 'Iron', '', 'TaylorMade', 'P790  5,6,7,8,9,P', 'P790', '6pcs (#5,6,7,8,9,P)', 'KBS TOUR C-TAPER 95 Steel', 'S', 513, 2, 490000),
    (10, '26095005', 'Iron', '', 'TaylorMade', 'P7MB(2023)  5,6,7,8,9,P', 'P7MB(2023)', '6pcs (#5,6,7,8,9,P)', 'Dynamic Gold EX S200 Steel', 'S', 534, 2, 510000),
    (11, '26095014', 'Iron', '', 'Titleist', 'T200 5,6,7,8,9,P', 'T200', '6pcs (#5,6,7,8,9,P)', 'N.S.PRO 880AMC Steel', 'R', 387, 2, 370000),
    (12, '26095017', 'Wedge', '', 'SPOTIN', '56* Wedge 10EX', '56.0', '', 'Dynamic Gold S200 Steel', 'S', 523, 2, 500000),
    (13, '26095018', 'Iron', 'Women', 'Mizuno', 'JPX900 6,7,8,9,P,A,S', 'JPX900', '7pcs (#6,7,8,9,P,A,S)', 'i45 Graphite', 'L', 335, 2, 320000),
    (14, '26095019', 'Iron', '', 'Callaway', 'APEX DCB  5,6,7,8,9,P', 'APEX DCB', '6pcs (#5,6,7,8,9,P)', 'Dynamic Gold S200 Steel', 'S', 335, 2, 320000),
    (15, '26095021', 'Iron', '', 'Mizuno', 'JPX919 5,6,7,8,9,P', 'JPX919', '6pcs (#5,6,7,8,9,P)', 'Dynamic Gold 120 S200 Steel', 'S', 366, 2, 350000),
    (16, '26095024', 'Iron', 'Lefty', 'Mizuno', 'JPX921 5,6,7,8,9,P,A,S', 'JPX921', '8pcs (#5,6,7,8,9,P,A,S)', 'N.S.PRO 950GH Steel', 'R', 481, 2, 460000),
    (17, '26095003', 'Iron', '', 'TaylorMade', 'P790  4,5,6,7,8,9,P', 'P790', '7pcs (#4,5,6,7,8,9,P)', 'Dynamic Gold S200 Steel', 'S', 523, 3, 500000),
    (18, '26095004', 'Iron', '', 'TaylorMade', 'P790  5,6,7,8,9,P', 'P790', '6pcs (#5,6,7,8,9,P)', 'N.S.PRO 950GH Steel', 'R', 513, 3, 490000),
    (19, '26095009', 'Iron', '', 'Ping', 'G400 5,6,7,8,9,P,W,U,S', 'G400', '9pcs (#5,6,7,8,9,P,W,U,S)', 'AWT T2.0 LITE Steel', 'R', 356, 3, 340000),
    (20, '26095010', 'Iron', '', 'Ping', 'G425 5,6,7,8,9,P,W,U,S', 'G425', '9pcs (#5,6,7,8,9,P,W,U,S)', 'AWT T2.0 LITE Steel', 'S', 555, 3, 530000),
    (21, '26095012', 'Iron', 'Lefty', 'Ping', 'G410 4,5,6,7,8,9,P,W', 'G410', '8pcs (#4,5,6,7,8,9,P,W)', 'AWT T2.0 LITE Steel', 'SR', 408, 3, 390000),
    (22, '26095013', 'Iron', '', 'Titleist', 'CB718 5,6,7,8,9,P', 'CB718', '6pcs (#5,6,7,8,9,P)', 'N.S.PRO 950GH Steel', 'S', 314, 3, 300000),
    (23, '26095020', 'Iron', 'Lefty', 'Titleist', 'AP2 716 5,6,7,8,9,P', 'AP2 716', '6pcs (#5,6,7,8,9,P)', 'N.S.PRO 950GH Steel', 'R', 387, 3, 370000),
    (24, '26095023', 'Iron', 'Lefty', 'Mizuno', 'JPX900 5,6,7,8,9,P,A,S', 'JPX900', '8pcs (#5,6,7,8,9,P,A,S)', 'N.S.PRO 950GH Steel', 'R', 387, 3, 370000),
]

COLUMNS = ['No', 'Code', 'Type', 'Gen', 'Brand', 'Product', 'Model',
           'Iron pcs', 'Shaft', 'Flex', 'P_CAD', 'Box', 'P_KWN']

MATERIAL_RE = re.compile(r'(?i)\s*\b(steel|graphite)\b\s*$')
LOFT_BARE_RE = re.compile(r'^\d{2}$')   # '48' → '48*' → '48°' (2026-08-22 표준)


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


def build_wedge(r):
    """Wedge — 사용자 확인(2026-09-12): 샤프트/플렉스 포함"""
    brand = fix_brand(r['Brand'])
    m = re.search(r'([\d.]+)', str(r['Model']) or str(r['Product']))
    loft = float(m.group(1)) if m else 0.0
    loft_disp = f"{loft:.1f}°" if loft > 0 else ''

    flex_short = resolve_flex_short(get_flex_short(str(r['Flex']).strip().upper()), 'Wedge')
    flex_full = get_flex_full(flex_short)
    shaft_name, material = split_shaft(r['Shaft'])

    name = ' / '.join([p for p in [f"{brand} Wedge", loft_disp, flex_short] if p])

    spec = []
    if shaft_name or material:
        spec.append(f"{shaft_name} {material} shaft" if shaft_name else f"{material} shaft")
    if flex_full:
        spec.append(flex_full)
    if loft > 0:
        spec.append(f"{loft:.1f} degrees")
    spec.append("Men's right-handed")
    return 'Wedge', name, ', '.join(spec)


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

    headers = ['BOX', 'NO', 'CODE', 'TYPE', 'PRODUCT NAME', 'SPECIFICATION', 'PRICE']
    widths = [8, 8, 14, 12, 60, 90, 12]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, center_a, border
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, row in enumerate(rows, 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.font, c.border, c.fill = data_font, border, no_fill
            c.alignment = left_a if ci in (5, 6) else center_a
        ws.row_dimensions[ri].height = 30
    ws.freeze_panes = 'A2'
    wb.save(path)
    print(f"저장 완료: {path}")


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    in_path = os.path.abspath(os.path.join(here, '..', 'input', '20260912_KOR_raw.xlsx'))
    out_path = os.path.abspath(os.path.join(here, '..', 'excel-results', 'KOR_Shopify_Ready_20260912.xlsx'))

    df_in = pd.DataFrame(RAW, columns=COLUMNS)
    df_in.to_excel(in_path, sheet_name='KOR_raw', index=False)
    print(f"입력 원본 저장: {in_path} ({len(df_in)}행)")

    out_rows = []
    for _, r in df_in.iterrows():
        if str(r['Type']).strip().lower() == 'wedge':
            t, name, spec = build_wedge(r)
        else:
            t, name, spec = build_iron(r)
        out_rows.append([int(r['Box']), int(r['No']), str(r['Code']), t, name, spec, float(r['P_CAD'])])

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
        print(f"{row[0]} | {row[1]:>2} | {row[2]} | {row[3]:<8} | {row[4]}")
        print(f"        └ {row[5]}   [${row[6]:g}]")


if __name__ == '__main__':
    main()
