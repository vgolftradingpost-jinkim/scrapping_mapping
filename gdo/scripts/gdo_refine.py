"""
GDO 원본 Excel -> Shopify 5컬럼 정제 스크립트
사용법: python gdo_refine.py <input.xlsx> <output.xlsx>
"""
import sys, os, re, unicodedata, math
sys.path.insert(0, os.path.dirname(__file__))
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from gdo_mapping import (
    get_brand, get_club_type, get_xxio_model_from_shaft,
    FLEX_SHORT_MAP, FLEX_FULL_MAP, COLOR_MAP,
    NUMBER_NORMALIZE, LEFT_RIGHT_MAP, parse_set_contents,
    XXIO_SHAFT_MODEL_MAP, translate_jp_words, deduplicate_model
)
from shared.common.flex import resolve_flex_short
from shared.common.hybrid import resolve_hybrid_number
from shared.common.single_iron import (  # 단품 아이언 (2026-11-27)
    TYPE_SINGLE_IRON, TYPE_WEDGE, is_wedge_number, is_numbered_wedge,
    wedge_label, wedge_number_field, iron_number_field, iron_spec_label,
)


def resolve_club_type(name_jp, set_contents, number):
    """get_club_type 결과에 단품 아이언→웨지 승격 반영 (2026-11-27).

    단품 아이언 행의 番手가 PW/AW/SW/GW/LW·#10·#11이면 TYPE은 Wedge.
    """
    ct = get_club_type(name_jp, set_contents)
    if ct == TYPE_SINGLE_IRON and is_wedge_number(number):
        return TYPE_WEDGE
    return ct

# ============================================================
# 유틸리티
# ============================================================
def normalize_fw(text):
    """전각 -> 반각 정규화"""
    return unicodedata.normalize('NFKC', str(text)) if text else ''

def translate_colors(text):
    for jp, en in COLOR_MAP.items():
        text = text.replace(jp, en)
    return text

# ============================================================
# 모델명 추출
# ============================================================
def get_model(name_jp, brand_en, club_type, shaft=''):
    """
    상품명에서 모델명 추출 전략:
    1. XXIO: 샤프트명 기반 -> 연도 기반 fallback
    2. 일반: 브랜드 제거 + 클럽 종류 제거 + 번호 제거
    """
    name_norm = normalize_fw(name_jp)

    # 연도 패턴 추출 - 2020 미만은 표시하지 않음
    year_match = re.search(r'[（(](\d{4})[）)]', name_jp)
    if year_match and int(year_match.group(1)) >= 2020:
        year_str = f" ({year_match.group(1)})"
    else:
        year_str = ''

    # 색상 suffix
    color_suffix = ''
    for jp_color, en_color in COLOR_MAP.items():
        if jp_color in name_jp:
            color_suffix = en_color
            break

    # XXIO 처리
    if brand_en == 'XXIO':
        shaft_model = get_xxio_model_from_shaft(str(shaft), color_suffix)
        if shaft_model:
            return shaft_model
        if year_str:
            base = 'XXIO' + year_str
            return base + (f' {color_suffix}' if color_suffix else '')

    # 샤프트명으로 상품명을 분리
    name_before_shaft = name_jp
    if shaft:
        shaft_core = re.sub(r'[぀-ゟ゠-ヿ一-鿿]+', ' ', shaft).strip()
        shaft_core = re.sub(r'\s+', ' ', shaft_core).strip()
        shaft_pos = name_jp.find(shaft)
        if shaft_pos <= 0 and shaft_core and len(shaft_core) > 3:
            shaft_pos = name_jp.find(shaft_core)
        if shaft_pos > 0:
            name_before_shaft = name_jp[:shaft_pos]

    # Putter: Shaft 컬럼이 nan인 경우 상품명 내 'Steel shaft' / 'Carbon shaft' / 'Shaft' 키워드 직전까지만 사용
    if club_type == 'Putter':
        m_shaft = re.search(r'(?:Steel|Carbon|Original Carbon|スチール|カーボン)\s*shaft|(?<!\w)Shaft(?!\w)', name_before_shaft, re.IGNORECASE)
        if m_shaft:
            name_before_shaft = name_before_shaft[:m_shaft.start()].strip()

    name_before_shaft = re.sub(r'【[^】]*】', '', name_before_shaft)

    SKIP_WORDS = {'レフティ', 'レディス', 'Ladies', 'ドライバー', 'フェアウェイウッド',
                  'ユーティリティ', 'アイアン', 'アイアンセット', 'ウェッジ', 'パター',
                  'フルセット', 'スチールシャフト', '（単品）', 'シャフト', 'レスキュー',
                  'RESCUE', 'ﾌﾞﾙｰ',
                  'Driver', 'Fairway', 'Wood', 'Hybrid', 'Utility', 'Driving',
                  'Iron', 'Wedge', 'Putter', 'Shaft', 'Lefty', 'Left-handed',
                  'Set', 'Ladies', 'Women', 'Men', 'Right-handed',
                  'Carbon', 'Steel'}

    skip_brands_jp = {'スコッティキャメロン', 'テーラーメイド', 'タイトリスト', 'ピン',
                      'クリーブランド', 'ヤマハ', 'ダンロップ', 'プロギア', 'オデッセイ',
                      'アクシスワン', '三菱ケミカル', 'ミズノ', 'キャロウェイ', 'スリクソン',
                      'ゼクシオ', 'ボーケイ', 'ｹﾐｶﾙ', 'ｼｬﾌﾄ',
                      'その他メーカー', 'その他', 'ソノ他', '単品アイアン'}

    # 영문 브랜드명 목록 (PRODUCT NAME에서 브랜드 중복 방지)
    skip_brands_en = {brand_en} if brand_en else set()
    # 다단어 브랜드(예: Scotty Cameron)는 상품명에서 통째로 제거 후 분리
    if brand_en:
        name_before_shaft = re.sub(re.escape(brand_en), '', name_before_shaft).strip()
    # 각 브랜드 단어도 개별 skip에 추가
    for _word in (brand_en or '').split():
        if len(_word) > 2:
            skip_brands_en.add(_word)

    segments = name_before_shaft.replace('　', ' ').split()
    model_parts = []

    for seg in segments:
        seg_clean = seg.strip('【】()（）')
        if any(s in seg for s in skip_brands_jp):
            continue
        # 영문 브랜드명과 완전 일치하는 세그먼트 제거
        if seg_clean in skip_brands_en:
            continue
        if any(s in seg for s in SKIP_WORDS):
            continue
        if re.match(r'^\d+W$|^\d+H$|^#\d+$|^U\d+$|^\d+HL$|^\d+AW$', seg_clean):
            continue
        if re.match(r'^\d{4,}$', seg_clean):
            continue
        jp_chars = sum(1 for c in seg if '぀' <= c <= '鿿')
        en_chars = sum(1 for c in seg if c.isascii() and c not in ' 　')
        if jp_chars > en_chars and en_chars < 2:
            continue
        if seg in COLOR_MAP:
            continue
        seg_norm = normalize_fw(translate_colors(seg))
        if seg_norm and seg_norm.upper() not in [p.upper() for p in model_parts]:
            model_parts.append(seg_norm)

    model = ' '.join(model_parts).strip()
    model = re.sub(r'\s*\(\d{4}\)', '', model).strip()
    model = re.sub(r'\b(\w+)\s+\1\b', r'\1', model, flags=re.IGNORECASE)
    # 인접 중복 제거: 'STEALTH 2 Stealth2' -> 'STEALTH 2'
    # 공백 제거 소문자 비교로 1토큰 vs 2토큰 묶음 중복 감지
    tokens = model.split()
    deduped = []
    i = 0
    while i < len(tokens):
        cur1 = tokens[i].lower().replace('-', '')
        if i + 1 < len(tokens):
            cur2 = (tokens[i] + tokens[i+1]).lower().replace('-', '')
            nxt1 = tokens[i+1].lower().replace('-', '')
            # 현재 1토큰 == 다음 1토큰 (대소문자 무시)
            if cur1 == nxt1:
                deduped.append(tokens[i])
                i += 2
                continue
            # 현재 2토큰 묶음 == 다음 1토큰 (예: STEALTH 2 vs Stealth2)
            if i + 2 < len(tokens):
                nxt2 = (tokens[i+1] + tokens[i+2]).lower().replace('-', '')
                if cur2 == tokens[i+2].lower().replace('-', ''):
                    deduped.append(tokens[i])
                    deduped.append(tokens[i+1])
                    i += 3
                    continue
                # 현재 1토큰 == 다음 2토큰 묶음
                if cur1 == nxt2:
                    deduped.append(tokens[i])
                    i += 3
                    continue
        deduped.append(tokens[i])
        i += 1
    model = ' '.join(deduped)
    if year_str and year_str.strip() not in model:
        model = (model + year_str).strip()

    # 일본어 잔여 문자 영어 번역 및 제거
    model = translate_jp_words(model)
    # 붙여쓰기 영문 정규화 (예: BLACKCOPPER -> Black Copper)
    EN_NORMALIZE = {'BLACKCOPPER': 'Black Copper', 'WHITECOPPER': 'White Copper'}
    for _k, _v in EN_NORMALIZE.items():
        model = re.sub(r'' + _k + r'', _v, model, flags=re.IGNORECASE)
    # 붙여쓰기 중복 정리
    # 방향1: 앞 N토큰 합 == 뒤 1토큰 (예: Black Copper MULLEN2 BLACKCOPPER -> Black Copper MULLEN2)
    # 방향2: 앞 1토큰 == 뒤 N토큰 합 (예: BLACKCOPPER Black Copper -> BLACKCOPPER)
    _toks = model.split()
    _out = []
    _i = 0
    while _i < len(_toks):
        cur = _toks[_i]
        cur_norm = cur.lower().replace('-','').replace(' ','')
        # 방향2: 현재 토큰이 이후 2~3토큰 합과 같으면 이후 토큰 건너뜀
        skip_next = 0
        for _w in range(2, min(4, len(_toks)-_i)):
            _fwd = ''.join(_toks[_i+1:_i+1+_w]).lower().replace('-','')
            if cur_norm == _fwd:
                skip_next = _w
                break
        _out.append(cur)
        _i += 1 + skip_next
        if skip_next:
            continue
        # 방향1: 직전 N토큰 합 == 현재 토큰 -> 현재 토큰 제거 (이미 추가했으므로 pop)
        for _w in range(2, min(4, len(_out))):
            _prev = ''.join(_out[-_w-1:-1]).lower().replace('-','')
            if cur_norm == _prev:
                _out.pop()
                break
    model = ' '.join(_out)
    # 영문 토큰 중복 제거 (예: FUTURA X7 DUAL BALANCE X7 DUAL BALANCE)
    model = deduplicate_model(model)

    return model.strip() if model.strip() else ''

# ============================================================
# 클럽 번호/각도 필드
# ============================================================
def get_number_field(number, loft, club_type):
    """PRODUCT NAME에 표시될 번호/각도 문자열"""
    num = str(number).strip()
    if num.lower() in ('nan', 'none', ''):
        num = ''
    num = NUMBER_NORMALIZE.get(num, num)
    loft_str = str(loft).strip()
    if loft_str.lower() in ('nan', 'none'):
        loft_str = ''

    # Hybrid: 원본 番手가 2~9면 그대로, 아니면 로프트 도수에서 산출 (2026-08-21)
    if club_type in ('Hybrid', 'Utility'):
        num = resolve_hybrid_number(num, loft_str, default=num)

    if club_type == 'Putter':
        return ''

    # 단품 아이언: '#7 Iron' (로프트 미표기) — 2026-11-27
    if club_type == TYPE_SINGLE_IRON:
        return iron_number_field(num) or num

    if club_type == 'Wedge':
        # #10/#11 번호식 웨지는 '#10(PW)' 그대로, 로프트는 SPEC에만 (2026-11-27)
        if is_numbered_wedge(num):
            return wedge_number_field(num)
        # 단독 'P'/'A'/'S'/'G' → 'PW'/'AW'/'SW'/'GW'
        if is_wedge_number(num):
            num = wedge_label(num)
        if loft_str and loft_str not in ('', '-', '計測項目外'):
            try:
                loft_disp = f"{float(loft_str):.1f}°"
            except:
                loft_disp = f"{loft_str}°"
            return f"{num}({loft_disp})" if num else loft_disp
        return num

    if club_type == 'Iron Set':
        return ''

    if club_type == 'Driver':
        try:
            val = f"{float(loft_str):.1f}"
            return val + '°' if loft_str and loft_str not in ('-', '計測項目外') else ''
        except:
            return loft_str + '°' if loft_str and loft_str not in ('-', '計測項目外') else ''

    if num and loft_str and loft_str not in ('', '-', '計測項目外'):
        try:
            return f"{num}({float(loft_str):.1f}°)"
        except:
            return f"{num}({loft_str}°)"
    return num or (loft_str + '°' if loft_str not in ('', '-', '計測項目外') else '')

# ============================================================
# 성별 판별
# ============================================================
def get_gender(name_jp, flex_short):
    if (flex_short == 'L'
            or 'レディス' in name_jp or 'レディース' in name_jp
            or 'Ladies' in name_jp or 'Lady' in name_jp or 'Women' in name_jp):
        return 'Women'
    return ''

# ============================================================
# 좌우 판별
# ============================================================
def get_handedness(left_right_jp):
    lr = LEFT_RIGHT_MAP.get(str(left_right_jp).strip(), 'right')
    return lr

def get_lefty(name_jp, left_right_jp=''):
    """레프티(왼손잡이) 여부 판별 - 좌우 필드 우선, 상품명 보조"""
    if LEFT_RIGHT_MAP.get(str(left_right_jp).strip()) == 'left':
        return True
    if 'レフティ' in name_jp or '左用' in name_jp:
        return True
    return False

def get_club_number_label(number, club_type, loft=''):
    """Wood/Hybrid 번수 -> SPECIFICATION 라벨 (예: '5 wood', '7 hybrid')"""
    # 단품 아이언: '#7 Single Iron' (Wood/Hybrid 라벨과 같은 자리) — 2026-11-27
    if club_type == TYPE_SINGLE_IRON:
        return iron_spec_label(number)
    num_str = str(number).strip().upper()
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

# ============================================================
# PRODUCT NAME 생성
# ============================================================
def build_product_name(row):
    """
    {Brand} {Type} / {Model} / {Number(loft)} / {Flex} [/ Women]
    Women + L flex -> Flex 생략
    """
    name_jp   = str(row.get('name_jp', '') or row.get('Product Name (JP)', ''))
    brand_jp  = str(row.get('brand_jp', '') or row.get('Brand (JP)', ''))
    shaft     = str(row.get('shaft',   '') or row.get('Shaft',   ''))
    number    = str(row.get('number',  '') or row.get('Number',  '')).strip()
    loft      = str(row.get('loft',    '') or row.get('Loft',    '')).strip()
    flex_raw  = str(row.get('flex',    '') or row.get('Flex',    '')).strip()
    set_cont  = str(row.get('set_contents', '') or row.get('Set Contents', ''))

    brand_en  = get_brand(name_jp) or get_brand(brand_jp) or normalize_fw(brand_jp)
    if not brand_en or brand_en in ('その他メーカー', 'その他', 'ソノ他'):
        brand_en = 'Other'
    club_type = resolve_club_type(name_jp, set_cont, number)
    type_display = club_type

    flex_short = resolve_flex_short(FLEX_SHORT_MAP.get(flex_raw, flex_raw), club_type)
    gender     = get_gender(name_jp, flex_short)
    left_right = str(row.get('left_right', '') or row.get('Left/Right', ''))
    is_lefty   = get_lefty(name_jp, left_right)

    model  = get_model(name_jp, brand_en, club_type, shaft)
    num_f  = get_number_field(number, loft, club_type)

    # Iron Set: pcs 수 표시 (일본어 '5本' 또는 번역된 '5pcs' 모두 처리)
    if club_type == 'Iron Set':
        m = re.match(r'(\d+)本', set_cont)
        if not m:
            m = re.match(r'(\d+)pcs', set_cont)
        num_f = f"{m.group(1)}pcs" if m else ''

    # Putter: 길이 표시
    length = str(row.get('length', '') or row.get('Length', '')).strip()
    if club_type == 'Putter' and length and length not in ('', '-', '計測項目外'):
        if length == '可変':
            num_f = 'Adjustable'
        else:
            try:
                num_f = f'{float(length):.0f}"'
            except:
                num_f = f'{length}"'

    # Women + L -> flex 생략 / Wedge-flex는 NAME 생략, SPEC에만 표기 (2026-07-18)
    flex_display = '' if (gender == 'Women' and flex_short == 'L') or flex_short == 'Wedge' else flex_short

    # Lefty -> flex 앞에 삽입
    extra = ['Lefty', flex_display] if is_lefty else [flex_display]
    parts = [f"{brand_en} {type_display}", model, num_f] + extra
    parts = [p.strip() for p in parts if p.strip() and p.strip() not in ['0', 'nan', '-', '計測項目外']]
    result = ' / '.join(parts)
    if gender:
        result += f' / {gender}'
    # PRODUCT NAME에서 연도 제거 (SPECIFICATION은 유지)
    result = re.sub(r'\s*\(\d{4}\)', '', result).strip()
    return result

# ============================================================
# SPECIFICATION 생성
# ============================================================
def build_specification(row):
    """
    순서: {Shaft} shaft, {flex-full}, [{length}",] [{N wood/hybrid,}] [{degrees} degrees,] [{set contents,}] {gender}'s {hand}-handed
    - Flex는 Shaft 바로 다음
    - length는 Putter 타입만 포함
    - degrees는 항상 소숫점 1자리 (nan 시 생략)
    - Iron Set 세트 구성은 Men's right-handed 앞
    - Men's/Women's right/left-handed는 항상 마지막
    """
    name_jp    = str(row.get('name_jp', '') or row.get('Product Name (JP)', ''))
    shaft      = str(row.get('shaft',   '') or row.get('Shaft',   ''))
    length     = str(row.get('length',  '') or row.get('Length',  '')).strip()
    loft       = str(row.get('loft',    '') or row.get('Loft',    '')).strip()
    flex_raw   = str(row.get('flex',    '') or row.get('Flex',    '')).strip()
    set_cont   = str(row.get('set_contents', '') or row.get('Set Contents', ''))
    left_right = str(row.get('left_right', '') or row.get('Left/Right', ''))
    number     = str(row.get('number',  '') or row.get('Number',  '')).strip()

    club_type  = resolve_club_type(name_jp, set_cont, number)
    flex_short = resolve_flex_short(FLEX_SHORT_MAP.get(flex_raw, flex_raw), club_type)
    flex_full  = FLEX_FULL_MAP.get(flex_short, flex_short + '-flex' if flex_short else '')
    gender     = get_gender(name_jp, flex_short)
    is_lefty   = get_lefty(name_jp, left_right)
    hand       = 'left' if is_lefty else 'right'

    shaft_clean = normalize_fw(shaft)
    shaft_clean = shaft_clean.replace('スチールシャフト', 'Steel').replace('カーボンシャフト', 'Carbon').replace('オリジナルカーボン', 'Original Carbon')
    # 'XXXなし' (옵션 미탑재) → 'No XXX'  예: VELOCOREなし → No VELOCORE
    shaft_clean = re.sub(r'([A-Za-z0-9][A-Za-z0-9\- ]*?)\s*なし', r'No \1', shaft_clean)

    # Putter: Shaft 컬럼이 nan이면 상품명에서 'Steel shaft' / 'Carbon shaft' 추출
    if club_type == 'Putter' and shaft_clean.lower() in ('', 'nan', 'none', '-'):
        m_s = re.search(r'(Steel|Carbon|Original Carbon)\s*shaft', name_jp, re.IGNORECASE)
        if m_s:
            shaft_clean = m_s.group(1).capitalize()  # 'Steel' / 'Carbon'

    spec_parts = []

    # 1. 샤프트 (nan/none 제거)
    if shaft_clean and shaft_clean.lower() not in ('-', '', 'nan', 'none'):
        spec_parts.append(f"{shaft_clean} shaft")

    # 2. Flex (Shaft 바로 다음)
    if flex_full:
        spec_parts.append(flex_full)

    # 3. 길이: Putter만 표시
    if club_type == 'Putter' and length and length not in ('', '-', '計測項目外'):
        if length == '可変':
            spec_parts.append('Adjustable length')
        else:
            try:
                spec_parts.append(f'{float(length):.1f}"')
            except:
                spec_parts.append(f'{length}"')

    # 4. Wood/Hybrid: 번수 라벨
    club_num_label = get_club_number_label(number, club_type, loft)
    if club_num_label:
        spec_parts.append(club_num_label)

    # 5. 로프트: 항상 소숫점 1자리 (nan 명시적 체크, Iron Set/Putter 제외)
    if (club_type not in ('Iron Set', 'Putter')
            and loft and loft.lower() not in ('', '-', '計測項目外', 'nan', 'none')):
        try:
            loft_val = float(loft)
            if not math.isnan(loft_val):
                spec_parts.append(f"{loft_val:.1f} degrees")
        except:
            spec_parts.append(f"{loft} degrees")

    # 6. 세트 구성 (Iron Set 등) - Men's right-handed 앞에 배치
    parsed_set = parse_set_contents(set_cont)
    if parsed_set:
        spec_parts.append(parsed_set)

    # 7. 성별 + 좌우 (항상 마지막)
    gender_str = "Women's" if gender == 'Women' else "Men's"
    hand_str   = f"{gender_str} {hand}-handed"
    spec_parts.append(hand_str)

    # Putter: 모델명을 SPECIFICATION 첫 부분에 삽입
    if club_type == 'Putter':
        brand_jp_str = str(row.get('brand_jp', '') or row.get('Brand (JP)', ''))
        brand_en_str = get_brand(name_jp) or get_brand(brand_jp_str) or normalize_fw(brand_jp_str)
        putter_model = get_model(name_jp, brand_en_str, club_type, shaft)
        if putter_model:
            spec_parts.insert(0, putter_model)

    return ', '.join(spec_parts)

# ============================================================
# Excel 저장
# ============================================================
def save_shopify_excel(df_out, output_path):
    """공통 스타일 (GPR/KOR과 동일): Arial, 헤더 1F4E79, thin 테두리, 데이터 셀 무배경"""
    from openpyxl.styles import Border, Side
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Shopify_Ready'

    thin = Side(style='thin', color='CCCCCC')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    hdr_fill = PatternFill('solid', start_color='1F4E79')
    no_fill = PatternFill(fill_type=None)
    data_font = Font(name='Arial', size=10)
    center = Alignment(horizontal='center', vertical='center')
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)

    headers = ['PRODUCT CODE', 'TYPE', 'PRODUCT NAME', 'SPECIFICATION', 'PRICE']
    col_widths = [18, 12, 65, 80, 10]
    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = center; cell.border = border
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, row in enumerate(df_out.itertuples(index=False), 2):
        values = list(row)
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = data_font; cell.border = border
            cell.fill = no_fill
            cell.alignment = center if ci in [1, 2, 5] else left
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
        'Product Name (JP)': 'name_jp',
        'Product Name':      'name_jp',
        'Brand (JP)':        'brand_jp',
        'Brand':             'brand_jp',
        'Goods No':          'goods_no',
        'Shaft':             'shaft',
        'Number':            'number',
        'Loft':              'loft',
        'Flex':              'flex',
        'Length':            'length',
        'Price (JPY)':       'price_jpy',
        'Mgmt Code':         'mgmt_code',
        'Reg Date':          'reg_date',
        'Sale Start Date':   'reg_date',
        'Left/Right':        'left_right',
        'Hand':              'left_right',
        'Rank':              'rank',
        'Set Contents':      'set_contents',
        'Head Cover':        'head_cover',
    }
    df = df.rename(columns={k: v for k, v in col_rename.items() if k in df.columns})

    results = []
    for _, row in df.iterrows():
        name_jp   = str(row.get('name_jp', ''))
        set_cont  = str(row.get('set_contents', ''))
        club_type = resolve_club_type(name_jp, set_cont,
                                      str(row.get('number', '')).strip())

        results.append({
            'PRODUCT CODE': row.get('mgmt_code', row.get('goods_no', '')),
            'TYPE':         club_type,
            'PRODUCT NAME': build_product_name(row),
            'SPECIFICATION': build_specification(row),
            'PRICE':        row.get('price_jpy', ''),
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
        result = process_file(sys.argv[1], sys.argv[2])
        print(result[["TYPE", "PRODUCT NAME"]].to_string())
    else:
        print("사용법: python gdo_refine.py <input.xlsx> <output.xlsx>")