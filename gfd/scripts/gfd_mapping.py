"""
GFD (Golf Five Discount) → Shopify 데이터 정제 매핑 사전
생성일: 2026-03-28

GFD 엑셀 컬럼 구조 (Vancouver (rev) 시트):
  C1  = Item Code       → product_code
  C4  = Manufacturer JP → brand_jp
  C6  = Manufacturer EN → brand_en  (Sheet4 XLOOKUP 결과)
  C7  = Model           → model (이미 영문)
  C8  = Type JP         → type_jp
  C9  = Type EN         → type_en  (Sheet4 XLOOKUP 결과)
  C10 = Shaft           → shaft
  C12 = Loft            → loft
  C14 = Stiffness       → flex
  C15 = Length          → length
  C21 = Selling Price (Tax Included) → price
  C24 = Reshaft Name    → reshaft (있으면 shaft 대체)
  C25 = Left-Handed     → lefty  (○ 이면 Lefty)
  C26 = Ladies          → women  (○ 이면 Women)
  C32 = Number of Clubs → num_clubs
  C33 = Set Contents    → set_contents
"""

# ============================================================
# 1. 클럽 타입 → Shopify TYPE 매핑
#    GFD Type EN (C9) 기준
# ============================================================
CLUB_TYPE_MAP = {
    # GFD C9 영문 값
    'Iron Set':   'Iron Set',
    'FW':         'Wood',       # FW → Wood
    'Utility':    'Hybrid',     # Utility → Hybrid
    'Wedge':      'Wedge',
    'Driver':     'Driver',
    'Putter':     'Putter',
    'Full Set':   'Full Set',
    # GFD C8 일본어 값 (fallback)
    'アイアンセット': 'Iron Set',
    'ＦＷ':           'Wood',
    'ユーティリティー': 'Hybrid',
    'ウェッジ':       'Wedge',
    'ドライバー':     'Driver',
    'パター':         'Putter',
    'フルセット':     'Full Set',
    # 전각 FW
    'ＦＷ': 'Wood',
}

# ============================================================
# 2. Stiffness(Flex) → 약자 / 정식 영문 매핑
#    GFD의 Stiffness 컬럼은 R, S, L, A, SR, X 외에
#    스틸 샤프트 등급(S200, X100, R-2 등)도 포함됨
# ============================================================
FLEX_SHORT_MAP = {
    # 표준 플렉스
    'S':    'S',
    'R':    'R',
    'L':    'L',
    'A':    'A',
    'SR':   'R(S)',
    'X':    'X',
    '04':   'S',     # 04 → Stiff 계열 (TaylorMade 등)
    # 스틸 샤프트 등급 (Dynamic Gold 계열)
    'S200': 'S',     # Stiff
    'S300': 'S',
    'S400': 'S',
    'X100': 'X',     # Extra Stiff
    'R200': 'R',
    'R300': 'R',
    # PING 전용 등급
    'R-2':  'R',
    'S-1':  'S',
    'X-1':  'X',
    # AMT 계열
    'T100': 'S',
    'T200': 'S',
    'W100': 'S',
    # 기타
    '':     '',
}

FLEX_FULL_MAP = {
    'S':    'Stiff-flex',
    'R':    'Regular-flex',
    'L':    'Ladies-flex',
    'A':    'Senior-flex',
    'R(S)': 'Stiff-Regular',
    'X':    'Extra-Stiff-flex',
    '':     '',
}

# ============================================================
# 3. 일본어 색상 → 영문 매핑 (모델명 정제용)
# ============================================================
COLOR_MAP = {
    # 복합 표현 (단일 변환 우선)
    'ツアークローム': 'Tour Chrome',
    'ツアーブラック': 'Tour Black',
    'ツアーホワイト': 'Tour White',
    # 단색
    'ブラック':   'Black',
    'ホワイト':   'White',
    'ブルー':     'Blue',
    'レッド':     'Red',
    'ゴールド':   'Gold',
    'シルバー':   'Silver',
    'グリーン':   'Green',
    'ネイビー':   'Navy',
    'ボルドー':   'Bordeaux',
    'ピンク':     'Pink',
    'オレンジ':   'Orange',
    'パープル':   'Purple',
    'グレー':     'Gray',
    'ベージュ':   'Beige',
    'チャコール': 'Charcoal',
    'クローム':   'Chrome',
    'クリーム':   'Cream',
    'ブラウン':   'Brown',
    'ライム':     'Lime',
    'ガンメタ':   'Gunmetal',
}

# ============================================================
# 4. 모델명 내 일본어 단어 → 영문 변환
#    (색상 외에 모델명에 등장하는 일반 일본어 단어)
# ============================================================
MODEL_WORD_MAP = {
    'ツアー':       'Tour',
    'レスキュー':   'Rescue',
    'ユーティリティ': 'Utility',
    'アイアン':     'Iron',
    'ドライバー':   'Driver',
    'ウェッジ':     'Wedge',
    'パター':       'Putter',
    'フルセット':   'Full Set',
    'レフティ':     'Lefty',
    'イシュー':     'Issue',
    'スタンダード': 'Standard',
    'カスタム':     'Custom',
    'プレミアム':   'Premium',
    'エース':       'Ace',
    'プロ':         'Pro',
    'マックス':     'Max',
    'ライト':       'Lite',
    'スーパー':     'Super',
}

# ============================================================
# 5. 샤프트명 일본어 → 영문 번역 맵
#    샤프트 이름에 포함된 일본어 단어를 영문으로 교체
# ============================================================
SHAFT_TRANSLATE_MAP = {
    # 브랜드/제품명 표기 (긴 것 먼저 — 부분 매칭 방지)
    'ダイナミックゴールド': 'Dynamic Gold',
    'NSプロ':              'NS Pro',
    'ＮＳプロ':            'NS Pro',
    # 일반 단어
    'ツアー':  'Tour',
    'イシュー': 'Issue',
    'スチール': 'Steel',
    'カーボン': 'Carbon',
    'オリジナル': 'Original',
    # 색상 (MP샤프트 계열 : MP1300L ブルー 등)
    'ブルー':   'Blue',
    'レッド':   'Red',
    'ホワイト': 'White',
    'ブラック': 'Black',
    'ゴールド': 'Gold',
    'シルバー': 'Silver',
    'グリーン': 'Green',
    'ネイビー': 'Navy',
    'ピンク':   'Pink',
    'オレンジ': 'Orange',
    'グレー':   'Gray',
    # 중간점 (Japanese middle dot → interpunct)
    '・': '·',
}

# ============================================================
# 6. 좌우 판별 (Left-Handed 컬럼)
#    ○ 또는 O → Lefty / × → right
# ============================================================
LEFTY_MARKS = {'○', 'O', 'o', '〇'}
WOMEN_MARKS  = {'○', 'O', 'o', '〇'}

# ============================================================
# 7. Wood / Hybrid 로프트 → 클럽 번호 범위 테이블
#    (min_loft 이상 ~ max_loft 미만)
#    출처: 2025-2026 주요 브랜드 스펙 + 업계 표준 집계
# ============================================================

# Men's Fairway Wood
WOOD_LOFT_MEN = [
    # (min°, max°, short_label, full_label)
    (11.0, 13.5, '2W', '2 wood'),
    (13.5, 17.0, '3W', '3 wood'),
    (17.0, 20.0, '5W', '5 wood'),
    (20.0, 23.5, '7W', '7 wood'),
    (23.5, 28.0, '9W', '9 wood'),
]

# Women's Fairway Wood (평균 +1.5~3° 높은 로프트)
WOOD_LOFT_WOMEN = [
    (13.0, 15.0, '2W', '2 wood'),
    (15.0, 19.0, '3W', '3 wood'),
    (19.0, 22.0, '5W', '5 wood'),
    (22.0, 25.5, '7W', '7 wood'),
    (25.5, 30.0, '9W', '9 wood'),
]

# Men's Hybrid
HYBRID_LOFT_MEN = [
    (16.0, 18.0, '2H', '2 hybrid'),
    (18.0, 21.0, '3H', '3 hybrid'),
    (21.0, 23.5, '4H', '4 hybrid'),
    (23.5, 26.5, '5H', '5 hybrid'),
    (26.5, 29.0, '6H', '6 hybrid'),
    (29.0, 34.0, '7H', '7 hybrid'),
]

# Women's Hybrid (평균 +1.5~3° 높은 로프트)
HYBRID_LOFT_WOMEN = [
    (18.0, 19.5, '2H', '2 hybrid'),
    (19.5, 22.5, '3H', '3 hybrid'),
    (22.5, 25.0, '4H', '4 hybrid'),
    (25.0, 28.0, '5H', '5 hybrid'),
    (28.0, 31.0, '6H', '6 hybrid'),
    (31.0, 35.0, '7H', '7 hybrid'),
]

def get_club_number_from_loft(loft, club_type, women=False):
    """
    로프트 각도와 클럽 타입/성별로 클럽 번호를 판별.
    Returns: (short_label, full_label) 예: ('3W', '3 wood') / ('4H', '4 hybrid')
             매핑 불가 시 (None, None)
    """
    try:
        loft_f = float(loft)
    except (TypeError, ValueError):
        return (None, None)
    if loft_f <= 0:
        return (None, None)

    if club_type == 'Wood':
        table = WOOD_LOFT_WOMEN if women else WOOD_LOFT_MEN
    elif club_type == 'Hybrid':
        table = HYBRID_LOFT_WOMEN if women else HYBRID_LOFT_MEN
    else:
        return (None, None)

    # 범위 내 매핑
    for (min_l, max_l, short, full) in table:
        if min_l <= loft_f < max_l:
            return (short, full)

    # 범위 밖: 가장 가까운 클럽 반환 (경계 외 극단값 처리)
    best = min(table, key=lambda x: min(abs(loft_f - x[0]), abs(loft_f - x[1])))
    return (best[2], best[3])

# ============================================================
# 8. 번수 정규화
# ============================================================
NUMBER_NORMALIZE = {
    '1W': '1W', '3W': '3W', '5W': '5W', '7W': '7W',
    '1H': '1H', '2H': '2H', '3H': '3H', '4H': '4H',
    '5H': '5H', '6H': '6H', '7H': '7H',
    '#1': '1W', '#3': '3W', '#5': '5W', '#7': '7W',
    '1U': '1H', '2U': '2H', '3U': '3H', '4U': '4H',
    '5U': '5H',
}

# ============================================================
# 9. Iron Set 세트 구성 파서
#    "5-9P"     → "6pcs (#5,6,7,8,9,P)"
#    "6-9P,A,S" → "7pcs (#6,7,8,9,P,A,S)"
#    "7-9PS"    → "5pcs (#7,8,9,P,S)"
#    "5-910"    → "6pcs (#5,6,7,8,9,10)"   ← Honma 10-iron
#    "6-9W"     → "5pcs (#6,7,8,9,W)"
# ============================================================
import re as _re

def parse_iron_set_contents(set_cont, num_clubs):
    """
    아이언 세트 구성 문자열 → 표준 포맷으로 변환.
    Returns 예: "6pcs (#5,6,7,8,9,P)"
    """
    s = str(set_cont).strip()
    try:
        n = int(float(num_clubs))
    except (TypeError, ValueError):
        n = 0

    if not s or s in ('nan', '', '-'):
        return f"{n}pcs" if n > 0 else ''

    clubs = []
    m = _re.match(r'^(\d+)-(\d+)(.*)', s)
    if m:
        start = int(m.group(1))
        end_raw = m.group(2)
        rest_raw = m.group(3)

        # "910"처럼 아이언 번호 범위(≤10) 초과 시 분리
        # 예: "910" → range end = 9, additional = "10"
        if int(end_raw) > 10:
            end = int(end_raw[0])
            rest_raw = end_raw[1:] + rest_raw
        else:
            end = int(end_raw)

        # 숫자 범위 전개
        clubs = [str(i) for i in range(start, end + 1)]

        # 나머지 파싱 (P, A, S, W, PS, AW, 10 등)
        rest_raw = rest_raw.strip()
        if rest_raw:
            for part in rest_raw.split(','):
                part = part.strip()
                if not part:
                    continue
                if part.isdigit():
                    clubs.append(part)
                else:
                    # 문자열 파싱: 2글자 클럽 코드(AW, SW, GW, LW, PW) 우선
                    i = 0
                    while i < len(part):
                        if (i + 1 < len(part)
                                and part[i:i+2].upper() in ('AW', 'SW', 'GW', 'LW', 'PW')):
                            clubs.append(part[i:i+2].upper())
                            i += 2
                        elif part[i].isalpha():
                            clubs.append(part[i].upper())
                            i += 1
                        elif part[i].isdigit():
                            j = i
                            while j < len(part) and part[j].isdigit():
                                j += 1
                            clubs.append(part[i:j])
                            i = j
                        else:
                            i += 1

    if not clubs:
        return f"{n}pcs" if n > 0 else ''

    pcs = n if n > 0 else len(clubs)
    # 첫 번째 항목이 숫자이면 # 붙임, 아니면 그대로
    first = clubs[0]
    rest_clubs = clubs[1:]
    if first[0].isdigit():
        clubs_str = '#' + first + (',' + ','.join(rest_clubs) if rest_clubs else '')
    else:
        clubs_str = ','.join([first] + rest_clubs)

    return f"{pcs}pcs ({clubs_str})"

# ============================================================
# 10. 유틸리티 함수
# ============================================================
def get_flex_short(stiffness_raw):
    """Stiffness 원본값 → 약자 변환 (매핑 미존재 시 원본 반환)"""
    raw = str(stiffness_raw).strip()
    return FLEX_SHORT_MAP.get(raw, raw)

def is_lefty(left_handed_val):
    """Left-Handed 컬럼값 → bool (○/O → True)"""
    return str(left_handed_val).strip() in LEFTY_MARKS

def is_women(ladies_val):
    """Ladies 컬럼값 → bool (○/O → True)"""
    return str(ladies_val).strip() in WOMEN_MARKS

def get_club_type(type_en, type_jp=''):
    """Type EN (C9) → Shopify TYPE"""
    import unicodedata
    t = unicodedata.normalize('NFKC', str(type_en)).strip()
    if t in CLUB_TYPE_MAP:
        return CLUB_TYPE_MAP[t]
    # fallback: 일본어
    t_jp = unicodedata.normalize('NFKC', str(type_jp)).strip()
    return CLUB_TYPE_MAP.get(t_jp, t)
