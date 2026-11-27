"""
KOR INVOICE → Shopify 데이터 정제 매핑 사전
생성일: 2026-06-26

입력: 한국 INVOICE 엑셀의 '패킹리스트' 시트 (전부 Iron Set)
컬럼 구조:
  Type          → 'Iron' (전부 아이언 → Shopify TYPE 'Iron Set')
  Brand         → 브랜드명 (영문)
  Product name  → '모델명 + 세트구성'이 한 셀에 혼재 (예: 'P790(2021)  5,6,7,8,9,P')
  FLEX          → '소재 + 샤프트명 + 플렉스등급'이 한 셀에 혼재 (예: 'Steel Dynamic Gold S200 S200')
  Price (won)   → 원화 가격 (KRW)

※ 기존 GFD(Vancouver rev) 형식과 다른 신규 입력 형식 전용 매핑.
"""

import os as _os, sys as _sys
_ROOT = _os.path.abspath(_os.path.join(_os.path.dirname(__file__), '..', '..'))
if _ROOT not in _sys.path:
    _sys.path.insert(0, _ROOT)
from shared.common.brand import fix_brand_en          # 영문 브랜드 casing 표준화
from shared.common.set_contents import normalize_club_token  # P→PW, A→AW, S→SW

# ============================================================
# 플렉스 약자 / 정식 영문 매핑
# ============================================================
FLEX_SHORT_MAP = {
    'S': 'S', 'R': 'R', 'L': 'L', 'A': 'A', 'SR': 'R(S)', 'X': 'X',
}
FLEX_FULL_MAP = {
    'S':    'Stiff-flex',
    'R':    'Regular-flex',
    'L':    'Ladies-flex',
    'A':    'Senior-flex',
    'R(S)': 'Stiff-Regular',
    'X':    'Extra-Stiff-flex',
}

# 끝 토큰이 등급코드일 때 → 플렉스 약자
# (예: S200/S300/S400 → S, 950R → R, 105X → X, 950SR → SR)
FLEX_GRADE_MAP = {
    'S200': 'S', 'S300': 'S', 'S400': 'S',
    'R200': 'R', 'R300': 'R', 'R400': 'R',
    'X100': 'X', 'X200': 'X',
}

# ============================================================
# 브랜드명 표기 정리 (대문자/별칭 → 표준 표기)
# ============================================================
BRAND_FIX_MAP = {
    'BRIDGESTONE': 'Bridgestone',
}

# 모델명이 없을 때 표기할 기본값
MODEL_FALLBACK = 'Classic'

# ============================================================
# 유틸 함수
# ============================================================
import re


def fix_brand(brand_raw):
    """브랜드명 표준화 (shared BRAND_EN_FIX, 2026-07-18: Ping→PING 등)"""
    b = str(brand_raw).strip()
    fixed = fix_brand_en(b)
    return BRAND_FIX_MAP.get(b.upper(), fixed)


def apply_xxio_rule(brand, model):
    """
    XXIO 전용 규칙 (구 GDO/GFD 규칙 계승):
    - 모델명이 'mp{N}00' 패턴이면 → 'XXIO {N}'  (숫자 ÷ 100 = 세대)
        mp800  → XXIO 8,  mp900 → XXIO 9,  mp1000 → XXIO 10,
        mp1100 → XXIO 11, mp1200L → XXIO 12  (끝 접미사 L 등 무시)
    - mp 패턴이 아니면 원본 모델명 유지
    반환: 변환된 model
    """
    if str(brand).strip().lower() != 'xxio':
        return model
    m = re.match(r'(?i)^mp\s*0*(\d+)00[a-z]*$', str(model).strip())
    if m:
        return f"XXIO {int(m.group(1))}"
    return model


def split_name(product_name):
    """
    Product name → (모델명, 세트구성문자열)
    세트구성 = 끝부분의 '숫자/문자 콤마 나열' (예: '5,6,7,8,9,P', '6,7,8,9,P,P/S')
    모델명이 비면 MODEL_FALLBACK 사용.
    Returns: (model, year, set_contents_str)
    """
    pn = str(product_name).strip()
    m = re.search(r'([0-9PASWU/]+(?:\s*,\s*[0-9PASWU/]+)+)\s*$', pn)
    if m:
        model = pn[:m.start()].strip()
        setc = m.group(1)
    else:
        # 단품(1개) 표기 — 2026-11-27 추가.
        # 모델명 끝 숫자('SIM 2', 'APEX 6', 'MP-4')와 혼동되지 않는 형태만 인식:
        #   '#7' / '7I' / 'PW','AW','SW','GW','LW'
        # 콤마 없는 맨숫자('M2 7')는 모델명일 가능성이 높아 일부러 제외 →
        # 실제 단품 샘플이 들어오면 표기 형태를 확인해 여기에 추가할 것
        m1 = re.search(r'\s(#\d{1,2}|\d[Ii]|PW|AW|SW|GW|LW)\s*$', pn)
        if m1:
            model = pn[:m1.start()].strip()
            setc = m1.group(1)
        else:
            model, setc = pn, ''

    # 연도 추출 (P790(2021) → P790, year='2021')
    yr = re.search(r'\((\d{4})\)', model)
    year = yr.group(1) if yr else ''
    model = re.sub(r'\s*\(\d{4}\)', '', model).strip()
    model = re.sub(r'\s+', ' ', model)
    if not model:
        model = MODEL_FALLBACK
    return model, year, setc


def count_pcs(set_contents_str):
    """세트구성 문자열 → 클럽 개수"""
    if not set_contents_str:
        return 0
    return len([p for p in set_contents_str.split(',') if p.strip()])


def format_set_contents(set_contents_str):
    """'5,6,7,8,9,P' → '#5,6,7,8,9,PW' (표준 토큰, 2026-07-18 3사 통일)"""
    parts = [normalize_club_token(p) for p in set_contents_str.split(',') if p.strip()]
    if not parts:
        return ''
    return '#' + ','.join(parts)


def parse_flex(flex_raw):
    """
    FLEX 셀 → (소재, 샤프트모델명, 플렉스약자, women, lefty)
    예: 'Steel Dynamic Gold S200 S200' → ('Steel', 'Dynamic Gold S200', 'S', False, False)
        'Graphite R'                   → ('Graphite', '', 'R', False, False)
        'L 41g Graphite'               → ('Graphite', '41g', 'L', True, False)   # 앞 L = Ladies
        'R Left hand Graphite'         → ('Graphite', '', 'R', False, True)      # Left hand = Lefty
    """
    fx = str(flex_raw).strip()
    if fx.lower() in ('nan', '', '-'):
        return 'Steel', '', '', False, False

    material = 'Graphite' if 'graphite' in fx.lower() else 'Steel'

    # 소재 단어 제거
    rest = re.sub(r'(?i)\b(steel|graphite)\b', '', fx).strip()
    rest = re.sub(r'\s+', ' ', rest)

    # Left hand / Left-hand / Lefty → lefty 플래그
    lefty = False
    if re.search(r'(?i)left[\s-]*hand|lefty', rest):
        lefty = True
        rest = re.sub(r'(?i)left[\s-]*hand(ed)?|lefty', '', rest).strip()
        rest = re.sub(r'\s+', ' ', rest)

    # 맨 앞 토큰이 단독 'L' → Ladies(여성) 플렉스
    women = False
    flex = ''
    toks = rest.split()
    if toks and toks[0] == 'L':
        women = True
        flex = 'L'
        toks = toks[1:]
    rest = ' '.join(toks)
    last = toks[-1] if toks else ''

    # 플렉스 약자 추출 (앞 L로 이미 정해졌으면 건너뜀)
    if not flex:
        if last in FLEX_GRADE_MAP:
            flex = FLEX_GRADE_MAP[last]
        elif re.match(r'^\d.*SR$', last):          # 950SR 등
            flex = 'SR'
        elif re.match(r'^[\d.]+(R|S|L|A|X)$', last):  # 950R / 105X / 850R
            flex = last[-1]
        elif last in FLEX_SHORT_MAP:               # 순수 S/R/L/A/X/SR
            flex = last
        elif last and last[-1] in 'SRLAX':
            flex = last[-1]

    # 샤프트 모델명: 끝 토큰이 '순수 플렉스'면 제거 (등급코드는 유지)
    shaft_name = rest
    if toks and toks[-1] in FLEX_SHORT_MAP:
        shaft_name = ' '.join(toks[:-1])
    # 중복 토큰 제거 ('S200 S200' → 'S200')
    shaft_name = re.sub(r'\b(\S+)( \1\b)+', r'\1', shaft_name).strip()

    return material, shaft_name, flex, women, lefty


def get_flex_short(flex):
    """플렉스 약자 → PRODUCT NAME 표기용 (SR → R(S))"""
    return FLEX_SHORT_MAP.get(flex, flex)


def get_flex_full(flex_short):
    """플렉스 약자 → SPEC 정식 영문"""
    return FLEX_FULL_MAP.get(flex_short, (flex_short + '-flex') if flex_short else '')
