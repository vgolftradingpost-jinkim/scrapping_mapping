"""
Flex 매핑 공통 base (방식 B: 교집합 base + 사이트별 override)

세 사이트(GPR/GDO/KOR) 매핑에서 값 충돌 없이 공통으로 나타나는 키만 모음.
사이트 고유 키(GDO의 判別不能, KOR의 PING/AMT 등급 등)는 각 mapping 파일에서
  FLEX_SHORT_MAP = {**BASE_FLEX_SHORT, **<사이트 고유>}
형태로 합쳐 기존 키셋을 100% 보존한다.
"""

# 원본(short) → 표준 약자
BASE_FLEX_SHORT = {
    'S': 'S', 'R': 'R', 'L': 'L', 'A': 'A', 'SR': 'R(S)', 'X': 'X',
    'S200': 'S', 'S300': 'S', 'S400': 'S',
    'R200': 'R', 'R300': 'R', 'R400': 'R',
    'X100': 'X', 'X200': 'X',
    'その他': '',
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
}
