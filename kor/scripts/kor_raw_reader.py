"""
KOR_raw (컬럼 분리형) 입력 리더 — 2026-08-21 추가

기존 '패킹리스트' 시트(병합형 Product name / FLEX)와 달리,
No / Box / Type / Brand / Model / Etc / Iron pcs / Shaft / Material / Flex /
P_KOR / P_CAD / Product name 으로 이미 분리된 신규 입력 포맷을 읽는다.

결정 사항 (2026-08-21 사용자 확인):
  - 모델명   : Model 컬럼 기준. 문자+공백+숫자 붙임('SIM 2'→'SIM2').
               단, Product name에서 뽑은 모델과 다르면(정보 손실/오분리) Product name 채택
               (예: 'APEX 6'→'APEX PRO', 'AP 1'→'AP1 718', 'JPX 921'→'JPX921 TOUR')
  - 오타보정 : 'Dyanmic'→'Dynamic', 'STEATH'→'STEALTH'
  - PRICE    : P_CAD 원본 값 그대로
  - 나머지 표기 규칙(세트구성/flex/Lefty/Women/XXIO)은 기존 KOR 규칙과 동일
"""
import re
import pandas as pd

from kor_mapping import (
    fix_brand, count_pcs, format_set_contents,
    get_flex_short, get_flex_full, apply_xxio_rule, MODEL_FALLBACK,
)
from shared.common.flex import resolve_flex_short
from shared.common.single_iron import (  # 단품 아이언 (2026-11-27)
    TYPE_SINGLE_IRON, resolve_single_iron, iron_spec_label,
)

RAW_SHEET_CANDIDATES = ('KOR_raw',)

# 오타 보정 (원본 → 정정), (정규식, 치환) 순서쌍
MODEL_TYPO = [(re.compile(r'(?i)\bSTEATH\b'), 'STEALTH')]
SHAFT_TYPO = [(re.compile(r'(?i)\bDyanmic\b'), 'Dynamic')]


def _clean(v):
    s = str(v).strip()
    return '' if s.lower() in ('nan', 'none', '-') else s


def _apply_typo(text, rules):
    """오타 규칙 적용 → (보정된 문자열, 보정여부)"""
    out = text
    for rx, rep in rules:
        out = rx.sub(rep, out)
    return out, (out != text)


def _key(s):
    return re.sub(r'\s+', '', str(s)).upper()


def normalize_model(model_raw):
    """'SIM 2'→'SIM2', 'AP 1'→'AP1', 'MP 1000'→'MP1000' (문자 뒤 공백+숫자 결합)"""
    m = re.sub(r'\s+', ' ', _clean(model_raw))
    return re.sub(r'(?<=[A-Za-z])\s+(?=\d)', '', m)


def model_from_product_name(pn_raw):
    """Product name에서 세트구성 꼬리를 제거해 모델명/연도 추출"""
    s = _clean(pn_raw)
    if not s:
        return '', ''
    s = re.sub(r'(?i)\s*\d+\s*EA\s*$', '', s).strip()          # 'MAVRIK 5,6,...,S 9EA'
    s = re.sub(r'\s+[0-9A-Za-z*/#]+(?:\s*,\s*[0-9A-Za-z*/#]+)+\s*$', '', s).strip()
    yr = re.search(r'\((\d{4})\)', s)
    year = yr.group(1) if yr else ''
    s = re.sub(r'\s*\(\d{4}\)', '', s).strip()
    return re.sub(r'\s+', ' ', s), year


def resolve_model(model_raw, product_name_raw):
    """Model 컬럼 우선, Product name과 불일치(정보손실/오분리) 시 Product name 채택"""
    m_norm = normalize_model(model_raw)
    pn_model, year = model_from_product_name(product_name_raw)
    if pn_model and _key(pn_model) != _key(m_norm):
        return pn_model, year, 'Product name'
    return (m_norm or pn_model or MODEL_FALLBACK), year, 'Model'


def parse_iron_pcs(v):
    """'7pcs (4,5,6,7,8,9,P)' → (7, '4,5,6,7,8,9,P')

    괄호·pcs 표기가 없는 값('7', 'P')도 세트 구성 1개로 인식 (2026-11-27).
    """
    s = _clean(v)
    if not s:
        return 0, ''
    mn = re.match(r'\s*(\d+)\s*pcs', s, re.I)
    mi = re.search(r'\((.*?)\)', s)
    if mi:
        setc = mi.group(1).strip()
    elif mn:
        setc = ''
    else:
        setc = s   # 'pcs'/괄호 없는 단일 표기 → 그 자체가 세트 구성
    n = int(mn.group(1)) if mn else count_pcs(setc)
    return n, setc


def _price_cad(v):
    """P_CAD 원본 값 그대로 (숫자 변환만)"""
    try:
        return float(v)
    except (TypeError, ValueError):
        return ''


def _box_no(box_raw, no_raw):
    out = []
    for v in (box_raw, no_raw):
        s = _clean(v)
        try:
            s = str(int(float(s)))
        except (TypeError, ValueError):
            pass
        out.append(s)
    return out[0], out[1]


def _strip_single_token(product_name_raw, token):
    """단품 행의 Product name 꼬리에서 클럽 번호 토큰을 제거 (2026-11-27).

    'M2 7' + token '7' → 'M2',  'TW747P 10' + '10' → 'TW747P'
    모델명에 번호가 섞여 들어가 XXIO 규칙 등이 깨지는 것을 막는다.
    """
    pn = _clean(product_name_raw)
    if not pn or not token:
        return pn
    stripped = re.sub(r'\s*#?' + re.escape(token) + r'[Ii]?\s*$', '', pn).strip()
    return stripped or pn


def build_iron_row_raw(row, notes, rn):
    brand = fix_brand(row.get('Brand', ''))

    n, setc = parse_iron_pcs(row.get('Iron pcs', ''))

    # 단품 판정 (2026-11-27 확정): pcs가 1개일 때만 단품.
    # Type 컬럼은 보조 판단용 — KOR_raw v2 양식은 아이언 세트도 Type='Iron'으로
    # 보내므로 Type만으로 판정하면 세트가 단품으로 오분류된다.
    is_single = (n == 1)
    if is_single:
        type_, num_f = resolve_single_iron(setc)
    else:
        type_, num_f = 'Iron Set', (f"{n}pcs" if n else '')

    pn_for_model = (_strip_single_token(row.get('Product name', ''), setc)
                    if is_single else row.get('Product name', ''))
    model, year, src = resolve_model(row.get('Model', ''), pn_for_model)
    model, fixed = _apply_typo(model, MODEL_TYPO)
    if fixed:
        notes.append(f"No.{rn} 모델 오타 보정 → {model}")
    if src == 'Product name':
        notes.append(f"No.{rn} 모델명 Product name 보완 → {model}")
    model = apply_xxio_rule(brand, model)

    etc = _clean(row.get('Etc', '')).lower()
    flex_raw = _clean(row.get('Flex', '')).upper()
    women = ('women' in etc) or ('lady' in etc) or ('ladies' in etc) or flex_raw == 'L'
    lefty = ('lefty' in etc) or ('left' in etc)

    flex_short = get_flex_short(flex_raw)
    if not women:
        flex_short = resolve_flex_short(flex_short, type_)
    flex_full = get_flex_full(flex_short)

    material = _clean(row.get('Material', '')) or 'Steel'
    shaft_name, s_fixed = _apply_typo(_clean(row.get('Shaft', '')), SHAFT_TYPO)
    if s_fixed:
        notes.append(f"No.{rn} 샤프트 오타 보정 → {shaft_name}")

    # ── PRODUCT NAME ──────────────────────────────
    year_disp = f" ({year})" if year and int(year) >= 2020 else ''
    pn_parts = [f"{brand} {type_}", f"{model}{year_disp}"]
    if num_f:
        pn_parts.append(num_f)
    if lefty:
        pn_parts.append('Lefty')
    if not women:
        pn_parts.append(flex_short)
    product_name = ' / '.join([p for p in pn_parts if p and p.strip()])
    if women:
        product_name += ' / Women'

    # ── SPECIFICATION ─────────────────────────────
    if is_single:
        # 단품 아이언은 '#7 Single Iron' 라벨, 단품 웨지는 라벨 없음
        set_label = iron_spec_label(setc) if type_ == TYPE_SINGLE_IRON else ''
    else:
        set_label = f"{n}pcs({format_set_contents(setc)})" if setc else (f"{n}pcs" if n else '')
    shaft_disp = f"{shaft_name} {material} shaft" if shaft_name else f"{material} shaft"
    gender = "Women's" if women else "Men's"
    hand = 'left' if lefty else 'right'
    spec_parts = [shaft_disp]
    if flex_full:
        spec_parts.append(flex_full)
    if set_label:
        spec_parts.append(set_label)
    spec_parts.append(f"{gender} {hand}-handed")

    box, no = _box_no(row.get('Box', ''), row.get('No', ''))
    return {
        'box': box, 'no': no, 'type_': type_,
        'product_name': product_name,
        'specification': ', '.join(spec_parts),
        'price': _price_cad(row.get('P_CAD', '')),
    }


def build_wedge_row_raw(row, notes, rn):
    brand = fix_brand(row.get('Brand', ''))
    src = _clean(row.get('Model', '')) or _clean(row.get('Product name', ''))
    m = re.search(r'([\d.]+)', src)
    loft = float(m.group(1)) if m else 0.0
    loft_disp = f"{loft:.1f}°" if loft > 0 else ''
    product_name = ' / '.join([p for p in [f"{brand} Wedge", loft_disp] if p])
    spec_parts = ([f"{loft:.1f} degrees"] if loft > 0 else []) + ["Men's right-handed"]
    box, no = _box_no(row.get('Box', ''), row.get('No', ''))
    return {
        'box': box, 'no': no, 'type_': 'Wedge',
        'product_name': product_name,
        'specification': ', '.join(spec_parts),
        'price': _price_cad(row.get('P_CAD', '')),
    }


def read_kor_raw(input_path):
    """신규 KOR_raw 포맷 → (results, notes)"""
    xl = pd.ExcelFile(input_path)
    sheet = next((s for s in RAW_SHEET_CANDIDATES if s in xl.sheet_names), xl.sheet_names[0])
    df = pd.read_excel(input_path, sheet_name=sheet, header=0)
    df.columns = [str(c).strip() for c in df.columns]
    if 'Box' in df.columns:
        df['Box'] = df['Box'].apply(
            lambda v: None if str(v).strip().lower() in ('total', 'nan', '') else v).ffill()
    data = df[df['Type'].notna()].reset_index(drop=True)
    print(f"시트 '{sheet}' 처리 중... (데이터 행: {len(data)}개)")

    results, notes = [], []
    for _, r in data.iterrows():
        rn = _clean(r.get('No', '')) or '?'
        try:
            rn = str(int(float(rn)))
        except (TypeError, ValueError):
            pass
        if _clean(r.get('Type', '')).lower() == 'wedge':
            results.append(build_wedge_row_raw(r, notes, rn))
        else:
            results.append(build_iron_row_raw(r, notes, rn))
    return results, notes
