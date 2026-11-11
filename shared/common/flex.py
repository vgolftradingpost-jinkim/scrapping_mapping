"""
Flex 매핑 공통 base (방식 B: 교집합 base + 사이트별 override)

세 사이트(GPR/GDO/KOR) 매핑에서 값 충돌 없이 공통으로 나타나는 키만 모음.
사이트 고유 키(GDO의 判別不能, KOR의 PING/AMT 등급 등)는 각 mapping 파일에서
  FLEX_SHORT_MAP = {**BASE_FLEX_SHORT, **<사이트 고유>}
형태로 합쳐 기존 키셋을 100% 보존한다.

2026-07-18 추가: 미상 flex 공통 규칙 (resolve_flex_short)
  - Putter: flex 항상 미표기 ('')
  - Wedge : 있으면 그대로 반영(S/R/Wedge 등), 미상/판별불능 → 미표기 ('')
  - 그 외 : 미상/판별불능/빈값 → '??' (PRODUCT NAME '/ ??', SPEC '??-flex')
"""

UNKNOWN_FLEX = '??'

# 원본(short) → 표준 약자
BASE_FLEX_SHORT = {
    'S': 'S', 'R': 'R', 'L': 'L', 'A': 'A', 'SR': 'R(S)', 'X': 'X',
    'S200': 'S', 'S300': 'S', 'S400': 'S',
    'R200': 'R', 'R300': 'R', 'R400': 'R',
    'X100': 'X', 'X200': 'X',
    'その他': '',
    # 풀네임 표기 (NFKC+upper 후 비교, 2026-11-11 GPR 'Ｒｅｇｕｌａｒ' 대응)
    'REGULAR': 'R', 'STIFF': 'S', 'SENIOR': 'A', 'LADIES': 'L', 'LADY': 'L',
    'STIFF REGULAR': 'R(S)', 'STIFF-REGULAR': 'R(S)', 'X-STIFF': 'X', 'EXTRA STIFF': 'X',
    # 전각
    'Ｓ': 'S', 'Ｒ': 'R', 'Ｌ': 'L', 'Ａ': 'A', 'ＳＲ': 'R(S)', 'Ｘ': 'X',
}

# 표준 약자 → 풀네임
BASE_FLEX_FULL = {
    'S': 'Stiff-flex', 'R': 'Regular-flex', 'L': 'Ladies-flex',
    'A': 'Senior-flex', 'R(S)': 'Stiff-Regular', 'X': 'Extra-Stiff-flex',
    'S200': 'Stiff-flex', 'S300': 'Stiff-flex', 'S400': 'Stiff-flex',
    'R200': 'Regular-flex', 'R300': 'Regular-flex', 'R400': 'Regular-flex',
    'X100': 'Extra-Stiff-flex', 'X200': 'Extra-Stiff-flex',
    '??': '??-flex',
}


def resolve_flex_short(flex_short, club_type=''):
    """FLEX_SHORT_MAP 통과 후의 약자에 미상 flex 공통 규칙 적용.

    - Putter: 항상 '' (PRODUCT NAME/SPEC 모두 flex 미표기)
    - Wedge : 있으면 그대로 반영(S/R/Wedge 등), 미상('', '??') → '' (미표기)
    - 그 외 : 미상('', nan, none, -) → '??'
    """
    fs = str(flex_short).strip()
    if fs.lower() in ('nan', 'none', '-', ''):
        fs = ''
    if club_type == 'Putter':
        return ''
    if club_type == 'Wedge':
        return '' if fs in ('', UNKNOWN_FLEX) else fs
    return fs if fs else UNKNOWN_FLEX
