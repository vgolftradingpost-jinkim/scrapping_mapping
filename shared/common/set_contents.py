"""
세트 구성 표기 공통 모듈 (2026-07-18 통합)

표준 형식: {N}pcs(#5,6,7,8,9,PW)   ← GDO식으로 3사 통일
  - '#'는 첫 항목에만, 콤마 뒤 공백 없음
  - 클럽 토큰 정규화: '5I'→'5', 'P'→'PW', 'A'→'AW', 'S'→'SW'
"""

import re

# 단문자 → 표준 웨지 표기 (KOR 인보이스식)
# 2026-08-22: 'G'(갭웨지) → 'GW' 추가
CLUB_TOKEN_FIX = {'P': 'PW', 'A': 'AW', 'S': 'SW', 'G': 'GW'}

# 로프트 표기 토큰: '48*' → '48°' (2026-08-22)
LOFT_TOKEN_RE = re.compile(r'^(\d{2})\s*[*\u00b0]$')


def normalize_club_token(tok):
    """클럽 토큰 정규화: '#5'→'5', '5I'→'5', 'P'→'PW', 'A'→'AW', 'S'→'SW',
    'G'→'GW', '48*'→'48°'."""
    t = str(tok).strip().lstrip('#')
    if len(t) >= 2 and t[:-1].isdigit() and t[-1].upper() == 'I':
        t = t[:-1]
    m = LOFT_TOKEN_RE.match(t)
    if m:
        return m.group(1) + '\u00b0'
    return CLUB_TOKEN_FIX.get(t.upper(), t) if t.upper() in CLUB_TOKEN_FIX else t


def join_clubs(tokens):
    """토큰 리스트 → '#5,6,7,8,9,PW' (표준 클럽 나열)."""
    toks = [normalize_club_token(t) for t in tokens if str(t).strip()]
    if not toks:
        return ''
    return '#' + ','.join(toks)


def format_set(tokens, count=None):
    """토큰 리스트 → '6pcs(#5,6,7,8,9,PW)'. count 미지정 시 토큰 수 사용."""
    clubs = join_clubs(tokens)
    if not clubs:
        return ''
    n = count if count else len([t for t in tokens if str(t).strip()])
    return f"{n}pcs({clubs})"
