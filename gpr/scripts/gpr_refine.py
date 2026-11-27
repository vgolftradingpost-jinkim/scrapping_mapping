"""
GolfPartner.jp 수집 데이터 -> Shopify 형식 자동 정제 스크립트
사용법: python gpr_refine.py <input_xlsx> <output_xlsx>
최종수정: 2026-05-17 v4.1
  - Putter PRODUCT NAME: Brand Putter / Model / 34" (PT/inch 제거)
  - Putter SPECIFICATION: -flex 및 degrees 제거
  - Putter 모델명 일본어 번역 (PUTTER_JP_MAP 적용)
  - clean_shaft_name: 스틸/카본 소재 영문 번역
"""
import sys, re, unicodedata
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os
sys.path.insert(0, os.path.dirname(__file__))
from gpr_mapping import (JP_BRAND_MAP, CLUB_TYPE_MAP, FLEX_SHORT_MAP,
                          FLEX_FULL_MAP, COLOR_MAP, PUTTER_JP_MAP, MODEL_JP_MAP, NUMBER_NORMALIZE,
                          XXIO_SHAFT_MODEL_MAP, get_xxio_model_from_shaft, shared_get_brand)
from shared.common.flex import resolve_flex_short
from shared.common.set_contents import normalize_club_token
from shared.common.single_iron import (  # 단품 아이언 (2026-11-27)
    TYPE_SINGLE_IRON, TYPE_WEDGE, is_utility_iron, is_wedge_number,
    is_numbered_wedge, wedge_label, wedge_number_field,
    iron_number_field, iron_spec_label,
)
from shared.common.hybrid import resolve_hybrid_number

# ============================================================
# 핵심 변환 함수
# ============================================================

def normalize_fw(s):
    """전각 문자 -> 반각 변환"""
    return unicodedata.normalize('NFKC', str(s)).strip()

def clean_shaft_name(shaft):
    """샤프트명에서 클럽종별 괄호 표기 및 일본어 잔여 제거"""
    s = normalize_fw(str(shaft)).strip()
    s = re.sub(r'\s*[（(]\s*(フェアウェイ|フェアウェイウッド|アイアン|ドライバー|ユーティリティ|DR|HB|FW|IR|UT)\s*[）)]', '', s).strip()
    s = re.sub(r'\s*(アイアン用|ドライバー用|フェアウェイ用|ハイブリッド用)', '', s).strip()
    s = re.sub(r'\s*[（(]\d{4}[）)]', '', s).strip()
    s = re.sub(r'\s*\d{4}\s*年', ' ', s).strip()   # 샤프트명 내 연도 표기 제거 (2026-08-02)
    for _jp, _en in MODEL_JP_MAP.items():
        s = s.replace(_jp, _en)
    s = re.sub(r'^[）)]\s*', '', s).strip()
    s = re.sub(r'(ボルドー|ブラック|ホワイト|レッド|ブルー|ゴールド|ネイビー|グリーン|オレンジ|ピンク|パープル|シルバー)', '', s).strip()
    s = re.sub(r'(純正特注シャフト|リシャフト|純正シャフト|特注シャフト)', 'Custom shaft', s).strip()
    # 소재명 및 기타 일본어 번역
    s = s.replace('スチール', 'Steel').replace('カーボン', 'Carbon').replace('グラファイト', 'Graphite')
    s = s.replace('オリジナル', 'Original ').replace('純正', 'Stock')   # 'オリジナルカーボン'→'Original Carbon' (2026-11-11)
    # 잔여 일본어 클럽종별 제거
    s = re.sub(r'[（(]ウェッジ[）)]', '', s).strip()
    s = s.replace('ウェッジ', '')
    s = re.sub(r'\s*(アイアン|フェアウェイ|ドライバー|ユーティリティ|ウッド)\s*', ' ', s).strip()
    s = re.sub(r'\s*用', '', s).strip()
    s = re.sub(r'[（(][^）)]*[）)]', '', s).strip()
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def translate_colors(text):
    """일본어 색상 -> 영문 변환"""
    for jp, en in COLOR_MAP.items():
        text = text.replace(jp, en)
    return text

def translate_model_jp(text):
    """모델명 일반 일본어(마감/재질/형상) -> 영문 변환 (2026-08-02)"""
    t = normalize_fw(text)
    for jp, en in MODEL_JP_MAP.items():
        t = t.replace(normalize_fw(jp), en)
    return re.sub(r'\s+', ' ', t).strip()

def translate_putter_jp(text):
    """Putter 모델명 일본어 -> 영문 변환 (NFKC 정규화 후 적용)"""
    t = normalize_fw(text)
    for jp, en in PUTTER_JP_MAP.items():
        jp_norm = normalize_fw(jp)
        t = t.replace(jp_norm, en)
    # 숫자+インチ/inch 패턴 -> 숫자" 변환 (예: 34インチ -> 34")
    t = re.sub(r'(\d+(?:\.\d+)?)\s*(?:インチ|inch)', lambda m: f'{float(m.group(1)):.0f}"', t)
    t = re.sub(r'\s+', ' ', t).strip()
    return t

def get_brand(name_jp):
    """일본어 상품명에서 브랜드 추출 (shared 부분 문자열 매칭, 2026-07-18)"""
    b = shared_get_brand(name_jp)
    if b:
        return b
    if 'Dunlop' in normalize_fw(name_jp):
        return 'XXIO'
    return ''

def get_model(name_jp, name_en, brand_en, club_type, number, shaft=''):
    """모델명 추출"""
    year_match = re.search(r'[（(](\d{4})[）)]', name_jp)
    if year_match and int(year_match.group(1)) >= 2020:
        year_str = f" ({year_match.group(1)})"
    else:
        year_str = ''

    if brand_en == 'XXIO':
        shaft_name = str(shaft).strip()
        color_suffix = ''
        for color_en in COLOR_MAP.values():
            if color_en in name_en or color_en in name_jp:
                color_suffix = color_en
                break
        shaft_model = get_xxio_model_from_shaft(shaft_name, color_suffix)
        if shaft_model:
            return shaft_model
        if year_str:
            # 연도 있으면 'XXIO (YYYY)' 형태 유지 (세대 추정 불가 시 연도로 구분)
            base_model = "XXIO" + year_str
            if color_suffix:
                base_model += f" {color_suffix}"
            return base_model
        # 세대 판별 불가: 브랜드 중복('XXIO ... / XXIO') 방지 위해 색상만 반환
        return color_suffix

    model = normalize_fw(name_jp).strip()

    for jp_brand in JP_BRAND_MAP.keys():
        nfw_jp = normalize_fw(jp_brand)
        if model.startswith(nfw_jp):
            model = model[len(nfw_jp):].strip()
            break
    for b in [brand_en, 'Golf', 'GOLF']:
        model = re.sub(r'^\s*' + re.escape(b) + r'\s*', '', model, flags=re.IGNORECASE).strip()

    model = re.sub(r'\d+\.?\d*°', '', model).strip()
    model = re.sub(r'[（(][^）)]*[）)]', '', model).strip()
    model = re.sub(r'(レディース|レディス)', '', model).strip()
    model = re.sub(r'^中古\s*', '', model).strip()
    model = re.sub(r'\s*レフティ\s*', ' ', model).strip()
    model = re.sub(r'(フェアウェイウッド|ドライバー|アイアンセット|アイアン|ウェッジ|パター|ユーティリティ)', '', model).strip()
    model = re.sub(r'\s+', ' ', model).strip()
    # 끝자리 번수 제거는 레프티/클럽종별 단어 제거 후에 수행 (2026-07-18 순서 수정)
    model = re.sub(r'\s+\d+[WHIUSP]$', '', model, flags=re.IGNORECASE).strip()
    # 'RBZ STAGE 2 7W USA' 처럼 USA 앞 번수 잔존 제거 (2026-11-11)
    model = re.sub(r'\s+\d+[WHIUSP](?=\s+USA$)', '', model, flags=re.IGNORECASE).strip()
    model = translate_model_jp(model)
    model = translate_colors(model)
    # 로프트 제거 후 남는 고아 슬래시 정리 (2026-08-02)
    # 슬래시 주변에 공백이 있는 경우만 정리 ('BLACK/WHITE' 같은 정당한 슬래시는 보존)
    model = re.sub(r'\s+/\s*', ' ', model)
    model = re.sub(r'\s*/\s+', ' ', model)
    model = re.sub(r'\s*/\s*$', '', model)
    model = re.sub(r'\s+', ' ', model).strip()
    # 나카텐(・) 중점 처리: 영문 모델명에서 점으로 변환
    model = model.replace('・', '.')

    # Putter: 일본어 잔여 번역 및 인치 표기 제거 (인치는 number field로 표시)
    type_en_check = CLUB_TYPE_MAP.get(club_type, club_type)
    if type_en_check == 'Putter':
        model = translate_putter_jp(model)
        # 모델명에 남은 길이 표기(34") 제거
        model = re.sub(r'\s*\d+"\s*', ' ', model).strip()
        model = re.sub(r'\s+', ' ', model).strip()

    return model

def parse_set_contents_gpr(pset_raw, full=True):
    """GPR 세트 구성 전각 문자열 파싱"""
    if not pset_raw or str(pset_raw).strip() in ('', 'nan', 'None', '-'):
        return ''
    pset_str = normalize_fw(str(pset_raw)).strip()
    # 세트 구성 아이템 내 일본어 번역
    pset_str = pset_str.replace('ウェッジ', 'W').replace('パター', 'PT').replace('アイアン', 'I')
    pset_str = re.sub(r'[（(]W[）)]', '(W)', pset_str)
    items = [i.strip() for i in pset_str.split(',') if i.strip()]
    cnt = len(items)
    if cnt == 0:
        return ''
    if full:
        # 표준 형식 (2026-07-18 3사 통일): 8pcs(#5,6,7,8,9,PW,AW,SW)
        toks = [normalize_club_token(i) for i in items]
        return f"{cnt}pcs(#{','.join(toks)})"
    else:
        return f"{cnt}pcs"

def resolve_type_en(club_type_raw, name_jp, name_en, number, product_set=''):
    """Club Type 컬럼 → 영문 TYPE. 단품 아이언/유틸리티 아이언/웨지 승격 반영 (2026-11-27).

    - 유틸리티·드라이빙 아이언은 Hybrid가 아니라 Single Iron
    - 단품 아이언의 番手가 PW/AW/SW/GW/LW·#10·#11이면 Wedge
    """
    t = CLUB_TYPE_MAP.get(str(club_type_raw).strip(), str(club_type_raw).strip())
    if is_utility_iron(name_jp) or is_utility_iron(name_en):
        pset = str(product_set).strip()
        if not pset or pset.lower() in ('nan', '', '-'):
            t = TYPE_SINGLE_IRON
    if t == TYPE_SINGLE_IRON and is_wedge_number(number):
        return TYPE_WEDGE
    return t


def get_number_field(number, loft_angle, club_type, product_set, shaft_length=''):
    """클럽 번호/각도 표준화 (club_type은 영문 변환값)"""
    num_raw = normalize_fw(str(number)).strip()
    num = NUMBER_NORMALIZE.get(num_raw, num_raw)
    if num == num_raw:
        num = NUMBER_NORMALIZE.get(str(number).strip(), num_raw)

    try:
        loft_f = float(loft_angle)
    except:
        loft_f = 0.0

    # Hybrid: 원본 番手가 2~9면 그대로, 아니면 로프트 도수에서 산출 (2026-08-21)
    if club_type in ('Hybrid', 'Utility'):
        num = resolve_hybrid_number(num_raw, loft_angle, default=num)

    if club_type == 'Putter':
        # 可変(조절식) → Adjustable (2026-07-18, GDO와 통일)
        if '可変' in str(shaft_length) or '可変' in num_raw:
            return 'Adjustable'
        # shaft_length 필드 우선 사용
        try:
            plen = float(str(shaft_length).strip())
            if plen > 0:
                return f'{plen:.0f}"'
        except:
            pass
        # number 필드에서 인치 값 추출 시도
        inch_match = re.search(r'(\d+(?:\.\d+)?)\s*(?:インチ|inch)', num_raw)
        if inch_match:
            return f'{float(inch_match.group(1)):.0f}"'
        return ''
    elif club_type == 'Driver':
        return f"{loft_f:.1f}°" if loft_f > 0 else ''
    elif club_type in ['Fairway Wood', 'Wood']:
        return f"{num}({loft_f:.1f}°)" if loft_f > 0 else num
    elif club_type in ['Utility', 'Hybrid']:
        return f"{num}({loft_f:.1f}°)" if loft_f > 0 else num
    elif club_type == 'Iron Set':
        return parse_set_contents_gpr(product_set, full=False)
    elif club_type == TYPE_SINGLE_IRON:
        # 단품 아이언: '#7 Iron' (로프트 미표기) — 2026-11-27
        return iron_number_field(num) or num
    elif club_type == 'Wedge':
        # #10/#11 번호식 웨지는 '#10(PW)' 그대로, 로프트는 SPEC에만 (2026-11-27)
        if is_numbered_wedge(num):
            return wedge_number_field(num)
        if is_wedge_number(num):
            num = wedge_label(num)
        if loft_f > 0:
            return f"{num}({loft_f:.1f}°)" if num else f"{loft_f:.1f}°"
        return num
    return num

def get_gender(name_jp, name_en, flex):
    """성별 판단"""
    en_lower = name_en.lower()
    if ('レディース' in name_jp or 'レディス' in name_jp
            or 'ladies' in en_lower or 'women' in en_lower or flex == 'L'):
        return 'Women'
    return ''

def get_lefty(name_jp, name_en=''):
    """레프티(왼손잡이) 여부 판별"""
    if 'レフティ' in name_jp:
        return True
    if 'lefty' in name_en.lower() or 'left-handed' in name_en.lower():
        return True
    return False

def get_club_number_label(number, club_type, loft=''):
    """Wood/Hybrid 번수 -> SPECIFICATION 라벨"""
    # 단품 아이언: '#7 Single Iron' (Wood/Hybrid 라벨과 같은 자리) — 2026-11-27
    if club_type == TYPE_SINGLE_IRON:
        return iron_spec_label(number)
    num_str = normalize_fw(str(number)).strip().upper()
    num_str = NUMBER_NORMALIZE.get(num_str, num_str)
    # Hybrid: 원본 番手가 2~9면 그대로, 아니면 로프트 도수에서 산출 (2026-08-21)
    if club_type in ('Hybrid', 'Utility'):
        num_str = resolve_hybrid_number(num_str, loft, default=num_str)
    m = re.match(r'^(\d+)', num_str)
    if not m:
        return ''
    n = m.group(1)
    if club_type in ('Wood', 'Fairway Wood'):
        return f"{n} wood"
    elif club_type in ('Hybrid', 'Utility'):
        return f"{n} hybrid"
    return ''

def build_product_name(row):
    """PRODUCT NAME 생성"""
    name_jp_str = str(row.get('name_jp', ''))
    name_en_str = str(row.get('name_en', ''))
    brand   = get_brand(name_jp_str)
    if not brand:
        brand = name_en_str.split()[0] if name_en_str.split() else ''

    club_type_raw = str(row.get('club_type', ''))
    flex_raw  = normalize_fw(str(row.get('mfr_flex', ''))).strip().upper()
    number    = str(row.get('number', '')).strip()
    loft      = str(row.get('loft_angle', '')).strip()
    pset      = str(row.get('product_set', '')).strip()
    shaft     = str(row.get('shaft', '')).strip()
    shaft_len = str(row.get('shaft_length', '')).strip()
    type_en   = resolve_type_en(club_type_raw, name_jp_str, name_en_str, number, pset)
    flex      = resolve_flex_short(FLEX_SHORT_MAP.get(flex_raw, flex_raw), type_en)

    model    = get_model(name_jp_str, name_en_str, brand, club_type_raw, number, shaft)
    num_f    = get_number_field(number, loft, type_en, pset, shaft_len)
    gender   = get_gender(name_jp_str, name_en_str, flex)
    is_lefty = get_lefty(name_jp_str, name_en_str)

    flex_display = '' if (gender == 'Women' and flex == 'L') or flex == 'Wedge' else flex

    # Putter: flex 표시 없음
    if type_en == 'Putter':
        extra = ['Lefty'] if is_lefty else []
    else:
        extra = ['Lefty', flex_display] if is_lefty else [flex_display]

    if model.strip().lower() == str(brand).strip().lower():
        model = ''  # 브랜드 중복 방지 (예: 'XXIO ... / XXIO')
    parts = [f"{brand} {type_en}", model, num_f] + extra
    parts = [p.strip() for p in parts if p.strip() and p.strip() not in ['0.00','0','-','nan']]
    result = ' / '.join(parts)
    if gender:
        result += f' / {gender}'
    return result

def build_specification(row):
    """SPECIFICATION 생성"""
    name_jp_str   = str(row.get('name_jp', ''))
    name_en_str   = str(row.get('name_en', ''))
    shaft         = str(row.get('shaft', '')).strip()
    club_type_raw = str(row.get('club_type', ''))
    flex_raw      = normalize_fw(str(row.get('mfr_flex', ''))).strip().upper()
    loft          = str(row.get('loft_angle', '')).strip()
    length        = str(row.get('shaft_length', '')).strip()
    number        = str(row.get('number', '')).strip()
    pset          = str(row.get('product_set', '')).strip()
    club_type     = resolve_type_en(club_type_raw, name_jp_str, name_en_str, number, pset)
    flex          = resolve_flex_short(FLEX_SHORT_MAP.get(flex_raw, flex_raw), club_type)
    flex_f        = FLEX_FULL_MAP.get(flex, (flex + '-flex') if flex else '')

    try:
        loft_f = float(loft)
    except:
        loft_f = 0.0
    try:
        len_f = float(length)
    except:
        len_f = 0.0

    gender     = get_gender(name_jp_str, name_en_str, flex)
    is_lefty   = get_lefty(name_jp_str, name_en_str)
    hand       = 'left' if is_lefty else 'right'
    gender_str = "Women's" if gender == 'Women' else "Men's"
    handed     = f"{gender_str} {hand}-handed"

    shaft_clean = clean_shaft_name(shaft)
    if shaft_clean and shaft_clean.lower() not in ('custom shaft', 'pure stock shaft'):
        parts = [f"{shaft_clean} shaft"]
    elif shaft_clean.lower() == 'custom shaft':
        parts = ["Custom shaft"]
    else:
        parts = ["Pure stock shaft"]

    # ① flex — Putter 제외, 빈 값 생략
    if club_type != 'Putter' and flex_f:
        parts.append(flex_f)

    # ② Putter: 길이 표시 (可変 → Adjustable length)
    if club_type == 'Putter':
        if '可変' in length:
            parts.append('Adjustable length')
        elif len_f > 0:
            parts.append(f'{len_f:.1f}"')

    # ③ Wood/Hybrid: 번수 라벨
    club_num_label = get_club_number_label(number, club_type, loft_f if loft_f > 0 else '')
    if club_num_label:
        parts.append(club_num_label)

    # ④ 로프트 — Iron Set, Putter는 degrees 생략
    if loft_f > 0 and club_type not in ('Iron Set', 'Putter'):
        parts.append(f'{loft_f:.1f} degrees')

    # ⑤ Iron Set 세트 구성
    if club_type == 'Iron Set' and pset and pset not in ['nan', '']:
        parts.append(parse_set_contents_gpr(pset, full=True))

    # ⑥ 성별+손잡이 (항상 마지막)
    parts.append(handed)

    # Putter: 모델명을 SPECIFICATION 첫 부분에 삽입
    if club_type == 'Putter':
        brand = get_brand(name_jp_str) or (name_en_str.split()[0] if name_en_str.split() else '')
        putter_model = get_model(name_jp_str, name_en_str, brand, club_type_raw, number, shaft)
        if putter_model:
            parts.insert(0, putter_model)

    return ', '.join(parts)

# ============================================================
# 엑셀 출력
# ============================================================
def save_shopify_excel(df_out, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Shopify_Ready'

    thin = Side(style='thin', color='CCCCCC')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    hdr_fill = PatternFill('solid', start_color='1F4E79')
    data_font = Font(name='Arial', size=10)
    center = Alignment(horizontal='center', vertical='center')
    left   = Alignment(horizontal='left',   vertical='center', wrap_text=True)

    headers = ['PRODUCT CODE', 'TYPE', 'PRODUCT NAME', 'SPECIFICATION', 'PRICE']
    col_widths = [18, 12, 65, 80, 10]

    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = center; cell.border = border
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, row in enumerate(df_out.itertuples(index=False), 2):
        values = [row.product_code, row.type_, row.product_name, row.specification, row.price]
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = data_font; cell.border = border
            # 데이터 셀 배경색 없음 (무색)
            cell.alignment = center if ci in [1,2,5] else left
        ws.row_dimensions[ri].height = 30

    ws.freeze_panes = 'A2'
    wb.save(output_path)
    print(f"저장 완료: {output_path}")

# ============================================================
# 메인 처리
# ============================================================
def process_file(input_path, output_path):
    df = pd.read_excel(input_path)
    col_rename = {
        'Product Name (English)':               'name_en',
        'Product Name (Japanese)':              'name_jp',
        'Product Code':                         'product_code',
        'Shaft':                                'shaft',
        'Manufacturer Flex':                    'mfr_flex',
        'Club Type':                            'club_type',
        'Number':                               'number',
        'Head Loft Angle (°)':             'loft_angle',
        'Shaft Length (inches)':                'shaft_length',
        'Price (JPY)':                          'price_jpy',
        'Contents of This Product Club Set':    'product_set',
        'CODE':    'product_code',
        'TYPE':    'club_type',
        'PRICE':   'price_jpy',
    }
    df = df.rename(columns={k: v for k, v in col_rename.items() if k in df.columns})
    results = []
    for _, row in df.iterrows():
        results.append({
            'product_code': row.get('product_code', row.get('CODE', '')),
            'type_':        resolve_type_en(
                                str(row.get('club_type', row.get('TYPE', ''))).strip(),
                                str(row.get('name_jp', '')), str(row.get('name_en', '')),
                                str(row.get('number', '')).strip(),
                                str(row.get('product_set', '')).strip()),
            'product_name': build_product_name(row),
            'specification': build_specification(row),
            'price':        row.get('price_jpy', row.get('PRICE', '')),
        })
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
    return df_out

if __name__ == '__main__':
    if len(sys.argv) >= 3:
        process_file(sys.argv[1], sys.argv[2])
    else:
        print("사용법: python gpr_refine.py <input.xlsx> <output.xlsx>")
