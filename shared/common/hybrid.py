# -*- coding: utf-8 -*-
"""
Hybrid(유틸리티) 번수 산출 공통 모듈 (2026-08-01 확정, 3사 공통)

배경: 원본 사이트(GDO/GPR)의 `番手` 필드는 신뢰할 수 없음.
 - Titleist 등 일부 상품은 番手 자리에 로프트 도수(21, 25)가 들어옴 → `21(21.0°)` 도수 중복 출력
 - 동일 도수에 U3/U4가 혼재 → 산출물 일관성 붕괴

해결: Hybrid는 番手를 무시하고 **로프트 도수에서 번수를 산출**한다 (기준표 B).
"""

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


def is_hybrid(club_type):
    return str(club_type).strip() in ('Hybrid', 'Utility')


if __name__ == '__main__':
    for l in (17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 30, 32, 16, 35, 'nan', ''):
        print(repr(l), '->', repr(hybrid_number_from_loft(l, default='ORIG')))
