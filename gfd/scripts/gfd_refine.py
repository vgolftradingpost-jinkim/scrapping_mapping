"""
GFD (Golf Five Discount) Excel → Shopify 5컬럼 정제 스크립트
사용법: python gfd_refine.py <input.xlsx> <output.xlsx>
생성일: 2026-03-28

GFD 컬럼 매핑 규칙:
  Item Code                  → product_code
  Manufacturer (C4, JP)      → brand_jp
  Manufacturer (C6, EN)      → brand_en
  Model (C7)                 → model  (이미 영문)
  Type (C9, EN)              → type_en → Shopify TYPE
  Shaft (C10)                → shaft  / Reshaft Name(C24)가 있으면 대체
  Stiffness (C14)            → flex
  Loft (C12)                 → loft
  Length (C15)               → length (shaft 길이, inches)
  Selling Price(Tax Included)(C21) → price
  Left-Handed (C25)          → Lefty  (○ 이면)
  Ladies (C26)               → Women  (○ 이면)
  Number of Clubs (C32)      → num_clubs
  Set Contents (C33)         → set_contents
"""
import sys, os, re, unicodedata
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(__file__))
from gfd_mapping import (
    CLUB_TYPE_MAP, FLEX_SHORT_MAP, FLEX_FULL_MAP, COLOR_MAP,
    MODEL_WORD_MAP, SHAFT_TRANSLATE_MAP, NUMBER_NORMALIZE,
    LEFTY_MARKS, WOMEN_MARKS,
    get_flex_short, is_lefty, is_women, get_club_type,
    get_club_number_from_loft, parse_iron_set_contents,
)

# ============================================================
# 유틸리티
# ============================================================
def nfc(text):
    """전각 → 반각 정규화"""
    return unicodedata.normalize('NFKC', str(text)).strip() if text else ''

def translate_colors(text):
    """일본어 색상 → 영문 변환"""
    for jp, en in COLOR_MAP.items():
        text = text.replace(jp, en)
    return text

def translate_model_words(text):
    """모델명 내 일본어 단어 → 영문 변환 (색상 외 일반 단어)"""
    for jp, en in MODEL_WORD_MAP.items():
        text = text.replace(jp, en)
    return text

def clean_model(model_raw):
    """
    모델명 정제:
    - 전각 → 반각 변환
    - 일본어 색상 영문화
    - 모델명 내 일본어 단어 영문화 (ツアー→Tour 등)
    - 일본어 중간점(・) → 영문 인터펑트(·)
    - Ladies/LADIES/レディス/レディース 제거 (Women 플래그로 별도 처리)
    - 남은 일본어 문자 제거 (가타카나·히라가나·한자)
    """
    m = nfc(str(model_raw)).strip()
    m = translate_colors(m)
    m = translate_model_words(m)
    # 일본어 중간점 → 영문 인터펑트
    m = m.replace('・', '·')
    # 일본어·영문 Ladies 표기 제거 (대소문자 무시)
    m = re.sub(r'\s*(LADIES|Ladies|ladies|レディス|レディース)', '', m)
    # 남은 일본어 문자(가타카나·히라가나·한자) 제거
    m = re.sub(r'[\u3040-\u9fff\uff00-\uffef]+', '', m)
    m = re.sub(r'\s+', ' ', m).strip()
    return m

def translate_shaft(text):
    """샤프트명 내 일본어 단어 → 영문 변환"""
    t = nfc(str(text)).strip()
    for jp, en in SHAFT_TRANSLATE_MAP.items():
        t = t.replace(jp, en)
    # 번역 후 소문자 뒤 숫자에만 공백 추가
    # 예: "NS Pro950GH" → "NS Pro 950GH"
    # 단, "TM50", "SIM2" 등 대문자 브랜드 코드는 그대로 유지
    t = re.sub(r'([a-z])(\d)', r'\1 \2', t)
    # 남은 일본어 문자 제거
    t = re.sub(r'[\u3040-\u9fff\uff00-\uffef]+', '', t)
    return re.sub(r'\s+', ' ', t).strip()

def get_shaft(shaft_raw, reshaft_raw):
    """
    샤프트명 결정:
    - Reshaft Name(C24)에 내용이 있으면 해당 내용 사용
    - 없으면 Shaft(C10) 사용
    - 결정된 이름에 일본어 번역 적용
    """
    reshaft = nfc(str(reshaft_raw)).strip()
    base = reshaft if (reshaft and reshaft not in ('', 'nan', '-', '0')) else nfc(str(shaft_raw)).strip()
    return translate_shaft(base)

# ============================================================
# PRODUCT NAME 생성
# ============================================================
def build_product_name(row):
    """
    형식: {Brand} {Type} / {Model} / {Number/Loft} / [Lefty /] {Flex} [/ Women]
    - Women + L-flex → Flex 생략
    - Wood/Hybrid: 3W(15.0°) / 3H(19.0°) 형식
    """
    brand     = str(row.get('brand_en', '')).strip()
    type_shop = str(row.get('type_shop', '')).strip()
    model     = str(row.get('model_clean', '')).strip()
    loft      = row.get('loft', 0)
    length    = str(row.get('length', '')).strip()
    flex_short= str(row.get('flex_short', '')).strip()
    num_clubs = row.get('num_clubs', '')
    lefty     = row.get('lefty', False)
    women     = row.get('women', False)

    # 번호/각도 필드 생성
    num_field = _get_num_field(type_shop, loft, length, num_clubs, women)

    # Women + L-flex → flex 표시 생략
    flex_display = '' if (women and flex_short == 'L') else flex_short

    # Lefty 처리
    extra = ['Lefty', flex_display] if lefty else [flex_display]

    parts = [f"{brand} {type_shop}", model, num_field] + extra
    parts = [p.strip() for p in parts if p.strip() and p.strip() not in ['nan', '-', '0', '0.0', '']]
    result = ' / '.join(parts)
    if women:
        result += ' / Women'
    return result

def _get_num_field(type_shop, loft, length, num_clubs, women=False):
    """
    타입별 번호/각도 문자열
    - Wood/Hybrid: 로프트 범위로 클럽 번호 판별 → '3W(15.0°)' / '4H(22.0°)' 형식
    """
    try: loft_f = float(loft)
    except: loft_f = 0.0
    try: len_f  = float(length)
    except: len_f  = 0.0

    if type_shop == 'Driver':
        return f"{loft_f:.1f}°" if loft_f > 0 else ''

    if type_shop in ('Wood', 'Hybrid'):
        if loft_f <= 0:
            return ''
        short, _ = get_club_number_from_loft(loft_f, type_shop, women)
        if short:
            return f"{short}({loft_f:.1f}°)"
        return f"{loft_f:.1f}°"

    if type_shop == 'Wedge':
        return f"{loft_f:.1f}°" if loft_f > 0 else ''

    if type_shop == 'Iron Set':
        try:
            n = int(float(num_clubs))
            return f"{n}pcs" if n > 0 else ''
        except:
            return ''

    if type_shop == 'Putter':
        return f'{len_f:.0f}"' if len_f > 0 else ''

    return ''

# ============================================================
# SPECIFICATION 생성
# ============================================================
def build_specification(row):
    """
    형식: {Shaft} shaft[, {length}"][, {club_label},] [{loft} degrees,] {flex-full}, {gender}'s {hand}-handed[, {set_contents}]
    - length는 Putter 타입만 표시
    - loft는 소숫점 1자리
    - Wood/Hybrid: loft degrees 앞에 '3 wood,' / '4 hybrid,' 삽입
    """
    type_shop  = str(row.get('type_shop', '')).strip()
    shaft      = str(row.get('shaft_final', '')).strip()
    loft       = row.get('loft', 0)
    length     = str(row.get('length', '')).strip()
    flex_short = str(row.get('flex_short', '')).strip()
    set_cont   = str(row.get('set_contents', '')).strip()
    lefty      = row.get('lefty', False)
    women      = row.get('women', False)

    try: loft_f  = float(loft)
    except: loft_f = 0.0
    try: len_f   = float(length)
    except: len_f  = 0.0

    flex_full = FLEX_FULL_MAP.get(flex_short, f"{flex_short}-flex" if flex_short else '')
    gender_str = "Women's" if women else "Men's"
    hand_str   = 'left' if lefty else 'right'
    handed     = f"{gender_str} {hand_str}-handed"

    parts = []
    if shaft and shaft not in ('-', 'nan', ''):
        parts.append(f"{shaft} shaft")

    # 길이: Putter만 표시
    if type_shop == 'Putter' and len_f > 0:
        parts.append(f'{len_f:.1f}"')

    # Wood / Hybrid: 클럽 번호 full label 삽입 후 degrees
    if type_shop in ('Wood', 'Hybrid') and loft_f > 0:
        _, full_label = get_club_number_from_loft(loft_f, type_shop, women)
        if full_label:
            parts.append(full_label)
        parts.append(f"{loft_f:.1f} degrees")
    elif loft_f > 0:
        parts.append(f"{loft_f:.1f} degrees")

    if flex_full:
        parts.append(flex_full)

    # Iron Set: 세트 구성 표시 ("6pcs (#5,6,7,8,9,P)") → handed 바로 앞
    if type_shop == 'Iron Set':
        num_clubs = row.get('num_clubs', 0)
        set_label = parse_iron_set_contents(set_cont, num_clubs)
        if set_label:
            parts.append(set_label)

    parts.append(handed)

    # Putter: 모델명을 SPECIFICATION 첫 부분에 삽입
    if type_shop == 'Putter':
        model = str(row.get('model_clean', '')).strip()
        if model:
            parts.insert(0, model)

    return ', '.join(parts)

# ============================================================
# Excel 저장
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

    headers    = ['PRODUCT CODE', 'TYPE', 'PRODUCT NAME', 'SPECIFICATION', 'PRICE']
    col_widths = [22, 12, 65, 85, 12]

    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = center_a; cell.border = border
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, row_data in enumerate(df_out.itertuples(index=False), 2):
        values = [row_data.product_code, row_data.type_,
                  row_data.product_name, row_data.specification, row_data.price]
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = data_font; cell.border = border
            cell.fill = no_fill   # 배경색 없음
            cell.alignment = center_a if ci in [1, 2, 5] else left_a
        ws.row_dimensions[ri].height = 35

    ws.freeze_panes = 'A2'
    wb.save(output_path)
    print(f"저장 완료: {output_path}")

# ============================================================
# 메인 처리
# ============================================================
def process_file(input_path, output_path):
    # 'Vancouver (rev)' 시트 읽기 (계산값 포함, data_only=True로 openpyxl 사용)
    wb = openpyxl.load_workbook(input_path, data_only=True)

    # 시트 선택: 'Vancouver (rev)' 우선, 없으면 첫 번째 시트
    target_sheet = 'Vancouver (rev)'
    if target_sheet not in wb.sheetnames:
        target_sheet = wb.sheetnames[0]
    ws = wb[target_sheet]

    print(f"시트 '{target_sheet}' 처리 중... (행: {ws.max_row-1}개)")

    results = []
    for row_idx in range(2, ws.max_row + 1):
        def cv(col):
            val = ws.cell(row=row_idx, column=col).value
            return val if val is not None else ''

        # 원본값 추출
        item_code    = str(cv(1)).strip()
        brand_jp     = str(cv(4)).strip()
        brand_en_raw = str(cv(6)).strip()
        model_raw    = str(cv(7)).strip()
        type_jp      = str(cv(8)).strip()
        type_en_raw  = str(cv(9)).strip()
        shaft_raw    = str(cv(10)).strip()
        loft_raw     = cv(12)
        stiffness    = str(cv(14)).strip()
        length_raw   = cv(15)
        price_raw    = cv(21)
        reshaft_raw  = str(cv(24)).strip()
        left_handed  = str(cv(25)).strip()
        ladies_val   = str(cv(26)).strip()
        num_clubs_raw= cv(32)
        set_cont_raw = str(cv(33)).strip()

        # 빈 행 스킵
        if not item_code or item_code in ('nan', ''):
            continue

        # ── 변환 처리 ──────────────────────────────────────

        # 브랜드: EN이 있으면 사용, 없으면 JP 원본
        brand_en = nfc(brand_en_raw) if brand_en_raw and brand_en_raw not in ('nan', '') else nfc(brand_jp)

        # 모델명 정제
        model_clean = clean_model(model_raw)

        # 클럽 타입 → Shopify TYPE
        type_shop = get_club_type(type_en_raw, type_jp)

        # 샤프트: Reshaft Name 우선
        shaft_final = get_shaft(shaft_raw, reshaft_raw)

        # ── Dunlop 브랜드 분리 처리 ──────────────────────────────────────
        # Dunlop은 Srixon / XXIO 계열 상품을 포함하므로 별도 브랜드로 분리
        if brand_en.lower() == 'dunlop':
            model_upper = model_clean.upper()
            if 'SRIXON' in model_upper:
                # Srixon 계열: 브랜드를 Srixon으로 변경 + 모델에서 Srixon 제거
                brand_en = 'Srixon'
                model_clean = re.sub(r'(?i)\bsrixon\b\s*', '', model_clean).strip()
                model_clean = re.sub(r'\s+', ' ', model_clean).strip()
            elif 'XXIO' in model_upper:
                # XXIO 계열: 브랜드를 XXIO로 변경 + 모델에서 XXIO 유지
                brand_en = 'XXIO'
                # 샤프트명이 MP1100으로 시작하면 모델명을 'XXIO 11'로 통일
                if re.match(r'MP1100', shaft_final, re.IGNORECASE):
                    model_clean = 'XXIO 11'

        # ── Honma Golf 브랜드명 정리 ─────────────────────────────────────
        if brand_en.lower() == 'honma golf':
            brand_en = 'Honma'

        # 플렉스 약자
        flex_short = get_flex_short(stiffness)

        # 로프트 (숫자만)
        try:
            loft = float(str(loft_raw).strip()) if loft_raw not in ('', None, '-') else 0.0
        except:
            loft = 0.0

        # 길이 (inches)
        try:
            length = float(str(length_raw).strip()) if length_raw not in ('', None) else 0.0
        except:
            length = 0.0

        # 가격 (세금 포함 판매가 = C21, 반올림)
        try:
            price = round(float(str(price_raw).strip()))
        except:
            price = ''

        # 레프티/여성
        lefty = is_lefty(left_handed)
        women = is_women(ladies_val)

        # 클럽 수
        try:
            num_clubs = int(float(str(num_clubs_raw))) if num_clubs_raw not in ('', None) else 0
        except:
            num_clubs = 0

        # 세트 구성
        set_contents = set_cont_raw if set_cont_raw not in ('nan', '') else ''

        # 내부 row dict
        r = {
            'product_code': item_code,
            'brand_en':     brand_en,
            'type_shop':    type_shop,
            'model_clean':  model_clean,
            'shaft_final':  shaft_final,
            'flex_short':   flex_short,
            'loft':         loft,
            'length':       length,
            'lefty':        lefty,
            'women':        women,
            'num_clubs':    num_clubs,
            'set_contents': set_contents,
        }

        results.append({
            'product_code': item_code,
            'type_':        type_shop,
            'product_name': build_product_name(r),
            'specification': build_specification(r),
            'price':        price,
        })

    if not results:
        print("처리된 데이터가 없습니다.")
        return None

    df_out = pd.DataFrame(results)
    save_shopify_excel(df_out, output_path)
    print(f"\n총 {len(results)}개 항목 처리 완료")
    return df_out

# ============================================================
# 엔트리포인트
# ============================================================
if __name__ == '__main__':
    if len(sys.argv) >= 3:
        result = process_file(sys.argv[1], sys.argv[2])
        if result is not None:
            print("\n[미리보기 - 처음 10행]")
            pd.set_option('display.max_colwidth', 80)
            print(result[['type_', 'product_name']].head(10).to_string(index=False))
    else:
        print("사용법: python gfd_refine.py <input.xlsx> <output.xlsx>")
        print("예시:   python gfd_refine.py ../input/260322\\ GFD_51.xlsx ../excel-results/GFD_Shopify_Ready.xlsx")
