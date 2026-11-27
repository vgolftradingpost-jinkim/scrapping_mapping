"""
KOR INVOICE → Shopify 6컬럼 정제 스크립트
사용법: python kor_refine.py <input.xls/xlsx> <output.xlsx>
생성일: 2026-06-26

입력: 한국 INVOICE 엑셀의 '패킹리스트' 시트 (Iron Set 위주, Wedge 혼재 가능)
출력: Shopify 6컬럼 (BOX / NO / TYPE / PRODUCT NAME / SPECIFICATION / PRICE)

정제 규칙:
  - BOX           : 원본 Box NO (박스 첫 행 값을 forward fill로 전 행에 채움)
  - NO            : 원본 No (Iron은 순번, Wedge는 '**' → 빈칸)
  - TYPE          : Type 컬럼으로 분기 — 'wedge' → Wedge, 그 외 → Iron Set
  - PRICE         : Price (won) 그대로 (KRW, 정수)
  - PRODUCT NAME  : {Brand} Iron Set / {Model}[ (year≥2020)] / {N}pcs / [Lefty /] {Flex} [/ Women]
                    · 모델명 없으면 'Classic'
                    · L flex 또는 FLEX가 'L'로 시작 → Women 간주: Flex 생략 + '/ Women'
                    · FLEX에 'Left hand'/'Lefty' → '/ Lefty' (Flex 앞)
                    · XXIO 브랜드 + mp### 모델 → 'XXIO N' (mp_mapping, ÷100)
  - SPECIFICATION : {ShaftModel} {Material} shaft, {flex-full}, {N}pcs (#...), {gender}'s {hand}-handed
                    · 샤프트 모델명 없으면 '{Material} shaft' (소재만)
                    · 소재(Steel/Graphite)는 모델명 뒤, 'shaft' 바로 앞
  - Wedge(간단형) : PRODUCT NAME '{Brand} Wedge / {loft}.0°', SPEC '{loft}.0 degrees, Men's right-handed'
"""
import sys, os
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(__file__))
from kor_mapping import (
    fix_brand, split_name, count_pcs, format_set_contents,
    parse_flex, get_flex_short, get_flex_full, apply_xxio_rule,
)
from shared.common.flex import resolve_flex_short
from shared.common.single_iron import (  # 단품 아이언 (2026-11-27)
    TYPE_SINGLE_IRON, resolve_single_iron, iron_spec_label,
)

SHEET_NAME = '패킹리스트'
HEADER_ROW = 1   # 0-based: 2번째 행이 헤더 (Box NO / No / Type / Brand / ...)


import re


def _price(price_raw):
    try:
        return int(round(float(price_raw)))
    except (TypeError, ValueError):
        return ''


def _box_no(box_raw, no_raw):
    """
    원본 패킹리스트의 Box NO / No → (box, no) 문자열로 정리
    - Box NO: forward fill로 채워진 값 (1.0 → '1')
    - No: Iron은 번호, Wedge는 '**' → 빈칸
    """
    box = str(box_raw).strip()
    if box.lower() in ('nan', '', 'total'):
        box = ''
    else:
        try:
            box = str(int(float(box)))
        except (TypeError, ValueError):
            pass

    no = str(no_raw).strip()
    if no.lower() in ('nan', '', '**', '-'):
        no = ''
    else:
        try:
            no = str(int(float(no)))
        except (TypeError, ValueError):
            pass

    return box, no


# ============================================================
# Iron Set 행 생성
# ============================================================
def build_iron_row(brand_raw, product_name_raw, flex_raw, price_raw, box='', no=''):
    """Iron Set 또는 단품(Single Iron / Wedge) 행 생성.

    단품 판정 (2026-11-27 확정): 세트 구성 개수(pcs)가 **1개일 때만** 단품.
    Type 컬럼은 보조 판단용 — KOR_raw v2 양식은 아이언 세트도 Type을 'Iron'으로
    보내므로 Type만으로 판정하면 세트가 단품으로 오분류된다.
    """
    brand = fix_brand(brand_raw)
    model, year, setc = split_name(product_name_raw)
    model = apply_xxio_rule(brand, model)   # XXIO mp### → XXIO N
    n = count_pcs(setc)
    material, shaft_name, flex, women, lefty = parse_flex(flex_raw)
    if flex == 'L':
        women = True

    # 단품 판정: pcs 1개 → 번호가 웨지 라벨이면 Wedge, 아니면 Single Iron
    is_single = (n == 1)
    if is_single:
        type_, num_f = resolve_single_iron(setc)
    else:
        type_, num_f = 'Iron Set', f"{n}pcs"

    flex_short = get_flex_short(flex)
    if not women:
        flex_short = resolve_flex_short(flex_short, type_)  # 미상 → '??' (2026-07-18)
    flex_full = get_flex_full(flex_short)

    # ── PRODUCT NAME ──────────────────────────────
    # {Brand} {Type} / {Model}[ (year)] / {번호필드} / [Lefty /] {Flex} [/ Women]
    year_disp = f" ({year})" if year and int(year) >= 2020 else ''
    pn_parts = [f"{brand} {type_}", f"{model}{year_disp}", num_f]
    if lefty:
        pn_parts.append('Lefty')
    if not women:
        pn_parts.append(flex_short)
    pn_parts = [p for p in pn_parts if p and p.strip()]
    product_name = ' / '.join(pn_parts)
    if women:
        product_name += ' / Women'

    # ── SPECIFICATION ─────────────────────────────
    if is_single:
        # 단품 아이언은 '#7 Single Iron' 라벨, 단품 웨지는 라벨 없음
        set_label = iron_spec_label(setc) if type_ == TYPE_SINGLE_IRON else ''
    else:
        set_label = f"{n}pcs({format_set_contents(setc)})" if setc else f"{n}pcs"
    shaft_disp = f"{shaft_name} {material} shaft" if shaft_name else f"{material} shaft"
    gender = "Women's" if women else "Men's"
    hand = 'left' if lefty else 'right'
    spec_parts = [shaft_disp]
    if flex_full:
        spec_parts.append(flex_full)
    if set_label:
        spec_parts.append(set_label)
    spec_parts.append(f"{gender} {hand}-handed")
    specification = ', '.join(spec_parts)

    return {
        'box': box,
        'no': no,
        'type_': type_,
        'product_name': product_name,
        'specification': specification,
        'price': _price(price_raw),
    }


# ============================================================
# Wedge 행 생성 (간단형: 로프트만)
# ============================================================
def build_wedge_row(brand_raw, product_name_raw, price_raw, box='', no=''):
    brand = fix_brand(brand_raw)
    m = re.search(r'([\d.]+)', str(product_name_raw))
    loft = float(m.group(1)) if m else 0.0

    loft_disp = f"{loft:.1f}°" if loft > 0 else ''
    pn_parts = [f"{brand} Wedge", loft_disp]
    product_name = ' / '.join([p for p in pn_parts if p])

    spec_parts = []
    if loft > 0:
        spec_parts.append(f"{loft:.1f} degrees")
    spec_parts.append("Men's right-handed")
    specification = ', '.join(spec_parts)

    return {
        'box': box,
        'no': no,
        'type_': 'Wedge',
        'product_name': product_name,
        'specification': specification,
        'price': _price(price_raw),
    }


def build_row(row):
    """Type에 따라 Iron Set / Wedge 분기.

    Type이 'wedge'면 기존 간단형 웨지, 그 외는 build_iron_row가
    세트 구성 개수로 Iron Set / Single Iron / Wedge 를 판정한다 (2026-11-27).
    """
    box, no = _box_no(row.get('Box NO', ''), row.get('No', ''))
    t = str(row.get('Type', '')).strip().lower()
    if t == 'wedge':
        return build_wedge_row(row.get('Brand', ''), row.get('Product name', ''),
                               row.get('Price (won)', ''), box, no)
    # 기본: Iron Set
    return build_iron_row(row.get('Brand', ''), row.get('Product name', ''),
                          row.get('FLEX', ''), row.get('Price (won)', ''), box, no)


# ============================================================
# Excel 저장 (데이터 셀 무색 배경)
# ============================================================
def save_shopify_excel(df_out, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Shopify_Ready'

    thin = Side(style='thin', color='CCCCCC')
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font  = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    hdr_fill  = PatternFill('solid', start_color='1F4E79')
    no_fill   = PatternFill(fill_type=None)   # 무색 (배경 없음)
    data_font = Font(name='Arial', size=10)
    center_a  = Alignment(horizontal='center', vertical='center')
    left_a    = Alignment(horizontal='left',   vertical='center', wrap_text=True)

    headers    = ['BOX', 'NO', 'TYPE', 'PRODUCT NAME', 'SPECIFICATION', 'PRICE']
    col_widths = [8, 8, 12, 60, 90, 12]

    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = center_a; cell.border = border
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, row_data in enumerate(df_out.itertuples(index=False), 2):
        values = [row_data.box, row_data.no, row_data.type_,
                  row_data.product_name, row_data.specification, row_data.price]
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = data_font; cell.border = border
            cell.fill = no_fill   # 배경색 없음
            # BOX/NO/TYPE/PRICE 가운데, PRODUCT NAME/SPECIFICATION 왼쪽
            cell.alignment = center_a if ci in [1, 2, 3, 6] else left_a
        ws.row_dimensions[ri].height = 30

    ws.freeze_panes = 'A2'
    wb.save(output_path)
    print(f"저장 완료: {output_path}")


# ============================================================
# 메인 처리
# ============================================================
def process_file(input_path, output_path):
    # 입력 포맷 자동 판별 (2026-08-21)
    #   - '패킹리스트' 시트 존재  → 기존 병합형 포맷
    #   - 그 외(KOR_raw 등) → 컬럼 분리형 신규 포맷 (kor_raw_reader)
    if SHEET_NAME not in pd.ExcelFile(input_path).sheet_names:
        from kor_raw_reader import read_kor_raw
        results, notes = read_kor_raw(input_path)
        for nt in notes:
            print('   ·', nt)
    else:
        df = pd.read_excel(input_path, sheet_name=SHEET_NAME, header=HEADER_ROW)
        df.columns = [str(c).strip() for c in df.columns]

        # Box NO: 박스 첫 행에만 값 → forward fill로 채움
        # ('total' 행은 ffill 소스가 되면 안 되므로 먼저 NaN 처리)
        if 'Box NO' in df.columns:
            df['Box NO'] = df['Box NO'].apply(
                lambda v: None if str(v).strip().lower() in ('total', 'nan', '') else v
            )
            df['Box NO'] = df['Box NO'].ffill()

        # 데이터 행 = Type 컬럼에 값이 있는 행 (total/빈행 자동 제외)
        data = df[df['Type'].notna()].reset_index(drop=True)
        print(f"시트 '{SHEET_NAME}' 처리 중... (데이터 행: {len(data)}개)")

        results = []
        for _, r in data.iterrows():
            results.append(build_row(r))

    if not results:
        print("처리된 데이터가 없습니다.")
        return None

    df_out = pd.DataFrame(results)
    save_shopify_excel(df_out, output_path)
    try:
        from shared.common.validate import validate_file
        issues = validate_file(output_path)
        if issues:
            print(f"⚠️ 출력 검증 경고 {len(issues)}건:")
            for it in issues[:10]:
                print("   -", it)
        else:
            print("출력 검증 통과 ✓")
    except Exception as e:
        print(f"검증 스킵: {e}")
    print(f"\n총 {len(results)}개 항목 처리 완료")
    return df_out


if __name__ == '__main__':
    if len(sys.argv) >= 3:
        result = process_file(sys.argv[1], sys.argv[2])
        if result is not None:
            print("\n[미리보기 - 처음 10행]")
            pd.set_option('display.max_colwidth', 60)
            print(result[['type_', 'product_name']].head(10).to_string(index=False))
    else:
        print("사용법: python kor_refine.py <input.xls/xlsx> <output.xlsx>")
        print('예시:   python kor_refine.py "../input/20260611 KOR INVOICE.xls" "../excel-results/KOR_Shopify_Ready_20260611.xlsx"')
