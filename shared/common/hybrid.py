# -*- coding: utf-8 -*-
"""
Hybrid(유틸리티) 번수 산출 공통 모듈 (2026-08-01 확정, 3사 공통)

배경: 원본 사이트(GDO/GPR)의 `番手` 필드는 신뢰할 수 없음.
 - Titleist 등 일부 상품은 番手 자리에 로프트 도수(21, 25)가 들어옴 → `21(21.0°)` 도수 중복 출력
 - 동일 도수에 U3/U4가 혼재 → 산출물 일관성 붕괴

해결: Hybrid는 番手를 무시하고 **로프트 도수에서 번수를 산출**한다 (기준표 B).
"""
import re
import unicodedata

# 기준표 B (3도 균등 구간)
HYBRID_LOFT_BANDS = (
    (18, 2),   # 17-18 -> 2H
    (20, 3),   # 19-20 -> 3H
    (23, 4),   # 21-23 -> 4H
    (26, 5),   # 24-26 -> 5H
    (29, 6),   # 27-29 -> 6H
    (32, 7),   # 30-32 -> 7H
)
HYBRID_LOFT_MIN = 17.0
HYBRID_LOFT_MAX = 32.0


def hybrid_number_from_loft(loft, default=''):
    """
    로프트 도수 -> Hybrid 번수 문자열 ('4H' 등).
    범위(17~32도) 밖이거나 파싱 불가하면 `default`(원본 番手) 반환.
    """
    try:
        val = float(str(loft).strip())
    except (TypeError, ValueError):
        return default
    if val != val:  # nan
        return default
    if val < HYBRID_LOFT_MIN or val > HYBRID_LOFT_MAX:
        return default
    for hi, n in HYBRID_LOFT_BANDS:
        if val <= hi:
            return f"{n}H"
    return default


def resolve_hybrid_number(number, loft, default=''):
    """
    Hybrid 번수 결정 (2026-08-21 Jin 확정, 3사 공통).

    우선순위
      1) 원본 番手가 유효한 유틸 번수(2~9)면 **그대로 사용**
         - 인식 형식: U4 / 4U / 4H / 4 (전각 ４Ｕ 등은 NFKC 정규화 후 인식)
         - 제조사마다 번수 체계가 달라 같은 로프트에 다른 번수가 나오는 것은 정상
         - 1번 유틸(U1/1H)은 실물이 존재하지 않으므로 유효 범위에서 제외
      2) 番手가 번수가 아닌 값(예: 로프트 도수가 잘못 들어온 `21`, `25`)이면
         로프트 도수에서 산출 (기준표 B)
      3) 둘 다 실패하면 `default` 반환
    """
    n = unicodedata.normalize('NFKC', str(number)).strip().upper()
    # U4 / 4U / 4H / 4  (두 자리 이상은 번수가 아님 → 로프트 산출로)
    m = re.fullmatch(r'U([2-9])|([2-9])U|([2-9])H|([2-9])', n)
    if m:
        digit = next(g for g in m.groups() if g)
        return f"{digit}H"
    return hybrid_number_from_loft(loft, default=default)


def is_hybrid(club_type):
    return str(club_type).strip() in ('Hybrid', 'Utility')


if __name__ == '__main__':
    print('-- hybrid_number_from_loft (로프트만) --')
    for l in (17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 30, 32, 16, 35, 'nan', ''):
        print(' ', repr(l), '->', repr(hybrid_number_from_loft(l, default='ORIG')))
    print('-- resolve_hybrid_number (番手 우선) --')
    for num, loft in (('U3', 21), ('U4', 21), ('U5', 23), ('4U', 22), ('4H', 22),
                      ('4', 22), ('U9', 30), ('U1', 19), ('21', 21), ('25', 25),
                      ('23', 23), ('', 22), ('nan', 26), ('21', ''), ('U4', '')):
        print(f'  番手={num!r:6} loft={loft!r:5} -> {resolve_hybrid_number(num, loft, default="ORIG")!r}')
