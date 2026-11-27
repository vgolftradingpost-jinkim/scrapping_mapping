# -*- coding: utf-8 -*-
"""
단품 아이언(Single Iron) 공통 모듈 (2026-11-27 확정, 3사 공통)

배경: Shopify 상품 타입 정리(2026-11-26)로 단품 아이언은 `Etc`→`Single Iron`,
PW 단품은 `Etc`→`Wedge`가 됨. 파이프라인 출력도 이에 맞춘다.

확정 규칙 (2026-11-27 Jin)
  - TYPE  : 기존 `Iron` → `Single Iron`
  - Title : `TaylorMade Single Iron / M2 / #7 Iron / S`   (로프트 미표기)
  - SPEC  : `… shaft, Stiff-flex, #7 Single Iron, 30.0 degrees, Men's right-handed`
  - 웨지로 보낼 번호: PW / AW / SW / GW / LW, `#10`(=PW), `#11`(=AW)
      · 전각(ＰＷ) 및 단독 `P/A/S/G` 포함. 단독 `L`은 Ladies flex와 혼동되므로 제외
      · 웨지 Title은 기존 형식 그대로: `TaylorMade Wedge / M2 / PW(46.0°) / S`
      · `#10`/`#11`은 `#10(PW)` / `#11(AW)`로 표기하고 로프트는 SPEC에만
  - 유틸리티 아이언(ユーティリティアイアン / Driving Iron 등)은 Hybrid가 아니라
    `Single Iron`으로 통일 → `is_utility_iron()`을 Hybrid 판정보다 먼저 호출할 것
"""
import re
import unicodedata

TYPE_SINGLE_IRON = 'Single Iron'
TYPE_WEDGE = 'Wedge'

# 단독 문자 → 웨지 라벨 (KOR 인보이스식 표기). 'L'은 Ladies flex와 충돌하므로 제외
WEDGE_LETTER_MAP = {'P': 'PW', 'A': 'AW', 'S': 'SW', 'G': 'GW'}
# 정식 웨지 라벨
WEDGE_LABELS = ('PW', 'AW', 'SW', 'GW', 'LW')
# HONMA 등 번호식 웨지 표기 (번호를 그대로 보이고 괄호에 라벨)
NUMBERED_WEDGE_MAP = {'10': 'PW', '11': 'AW'}

# 유틸리티/드라이빙 아이언 — Hybrid가 아니라 Single Iron으로 분류
UTILITY_IRON_PATTERNS = (
    'ユーティリティアイアン', 'ユーティリティーアイアン', 'ユーティリティ アイアン',
    'ドライビングアイアン', 'UTアイアン',
    'UTILITY IRON', 'UT IRON', 'DRIVING IRON', 'HYBRID IRON',
)


def _norm(value):
    """NFKC 정규화 + 공백 제거 + 대문자화 (전각 ７Ｉ → 7I)."""
    s = unicodedata.normalize('NFKC', str(value)).strip().upper()
    if s in ('NAN', 'NONE', '-', ''):
        return ''
    return re.sub(r'\s+', '', s)


def _core(value):
    """번호 토큰의 핵심부 추출: '#7'→'7', '7I'→'7', 'I7'→'7', '7IRON'→'7'."""
    s = _norm(value).lstrip('#')
    if not s:
        return ''
    s = re.sub(r'IRON$', '', s)
    m = re.fullmatch(r'(\d{1,2})I?', s)
    if m:
        return m.group(1)
    m = re.fullmatch(r'I(\d{1,2})', s)
    if m:
        return m.group(1)
    return s


def wedge_label(number):
    """웨지로 보낼 번호면 표준 라벨('PW'/'AW'/'SW'/'GW'/'LW'), 아니면 None."""
    s = _core(number)
    if not s:
        return None
    if s in WEDGE_LABELS:
        return s
    if s in WEDGE_LETTER_MAP:
        return WEDGE_LETTER_MAP[s]
    if s in NUMBERED_WEDGE_MAP:
        return NUMBERED_WEDGE_MAP[s]
    return None


def is_wedge_number(number):
    """번호가 웨지 라벨로 해석되는지."""
    return wedge_label(number) is not None


def wedge_number_field(number):
    """웨지 PRODUCT NAME의 번호 표기.

    PW/AW/SW/GW/LW → 그 라벨 그대로 (로프트는 호출부가 괄호로 덧붙임)
    #10 / #11      → '#10(PW)' / '#11(AW)' (로프트는 SPEC에만)
    """
    s = _core(number)
    if s in NUMBERED_WEDGE_MAP:
        return f"#{s}({NUMBERED_WEDGE_MAP[s]})"
    return wedge_label(number) or ''


def is_numbered_wedge(number):
    """`#10`/`#11`처럼 번호식 웨지 표기인지 (Title에 로프트 괄호를 붙이지 않음)."""
    return _core(number) in NUMBERED_WEDGE_MAP


def normalize_iron_number(number):
    """아이언 번호 정규화: '7I'/'I7'/'#7'/'7'/'７Ｉ' → '#7'. 아이언 번호가 아니면 ''."""
    s = _core(number)
    if re.fullmatch(r'[1-9]', s):
        return f'#{s}'
    return ''


def iron_number_field(number):
    """단품 아이언 PRODUCT NAME의 번호 표기: '#7 Iron' (로프트 미표기)."""
    n = normalize_iron_number(number)
    return f'{n} Iron' if n else ''


def iron_spec_label(number):
    """단품 아이언 SPECIFICATION 라벨: '#7 Single Iron'."""
    n = normalize_iron_number(number)
    return f'{n} {TYPE_SINGLE_IRON}' if n else ''


def is_utility_iron(name):
    """상품명이 유틸리티/드라이빙 아이언인지 (Hybrid 판정보다 먼저 호출)."""
    s = unicodedata.normalize('NFKC', str(name)).upper()
    return any(p.upper() in s for p in UTILITY_IRON_PATTERNS)


def resolve_single_iron(number):
    """단품 아이언 행의 (TYPE, PRODUCT NAME 번호필드) 결정.

    번호가 웨지 라벨이면 ('Wedge', 'PW' 또는 '#10(PW)'),
    아니면 ('Single Iron', '#7 Iron').
    """
    if is_wedge_number(number):
        return TYPE_WEDGE, wedge_number_field(number)
    return TYPE_SINGLE_IRON, iron_number_field(number)


if __name__ == '__main__':
    print('-- resolve_single_iron --')
    for n in ('7', '#7', '7I', 'I7', '７Ｉ', '4', 'PW', 'ＰＷ', 'P', 'AW', 'A',
              'SW', 'S', 'GW', 'G', 'LW', 'L', '10', '#10', '11', '', 'nan', '12'):
        print(f'  {n!r:8} -> {resolve_single_iron(n)}')
    print('-- iron_spec_label --')
    for n in ('7', 'PW', '10', ''):
        print(f'  {n!r:6} -> {iron_spec_label(n)!r}')
    print('-- is_utility_iron --')
    for s in ('テーラーメイド P790 ユーティリティアイアン', 'TaylorMade UDI Driving Iron',
              'Utility Iron', 'ユーティリティ', 'アイアン', 'Hybrid'):
        print(f'  {s!r:45} -> {is_utility_iron(s)}')
