"""
GDO Shopify 매핑 사전
v1.5 - FLEX/COLOR 매핑을 shared/common base + GDO override 로 단일화 (방식 B)
v1.4 - XXIO 샤프트 매핑을 shared/common/xxio.py 로 단일화
v1.3 - 반각가타카나 영어 번역 추가, Putter 모델명 중복 제거 강화
"""
import re, unicodedata
import os, sys
_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)
from shared.common.xxio import XXIO_SHAFT_MODEL_MAP, get_xxio_model_from_shaft  # noqa: F401
from shared.common.flex import BASE_FLEX_SHORT, BASE_FLEX_FULL
from shared.common.color import BASE_COLOR

JP_BRAND_MAP = {
    'コブラ': 'COBRA', 'キャロウェイ': 'Callaway', 'テーラーメイド': 'TaylorMade',
    'ヤマハ': 'YAMAHA', 'ミズノ': 'Mizuno', 'ダンロップ': 'XXIO',
    '本間ゴルフ': 'HONMA', 'タイトリスト': 'Titleist', 'ピン': 'PING',
    'ブリヂストン': 'Bridgestone', 'スリクソン': 'SRIXON', 'プロギア': 'PRGR',
    'ヨネックス': 'YONEX', 'リョーマ': 'RYOMA', 'クリーブランド': 'Cleveland',
    'ウィルソン': 'Wilson', 'ウイルソン': 'Wilson', 'アダムス': 'Adams', 'カタナゴルフ': 'KATANA',
    'キャスコ': 'KASCO', 'マルマン': 'Maruman', 'ダイワ': 'DAIWA',
    'スコッティキャメロン': 'Scotty Cameron', 'オデッセイ': 'Odyssey',
    'ナイキ': 'Nike', 'マジェスティゴルフ': 'Majesty', 'マジェスティ': 'Majesty',
    'テーラーメード': 'TaylorMade', 'フォーティーン': 'FOURTEEN',
    'アキラ': 'AKIRA', 'ジャンボ尾崎': 'Jumbo', 'ゼクシオ': 'XXIO',
    'ボーケイ': 'Titleist', 'アクシスワン': 'Axis1', '三菱ケミカル': 'Mitsubishi',
    'ピーエックスジー': 'PXG',
}

CLUB_TYPE_JP_MAP = {
    'ドライバー':       'Driver',
    'フェアウェイウッド': 'Wood',
    'ユーティリティ':   'Hybrid',
    'アイアンセット':   'Iron Set',
    'アイアン':        'Iron',
    'ウェッジ':        'Wedge',
    'パター':          'Putter',
    'フルセット':      'Full Set',
    'シャフト':        'Shaft',
    'レスキュー':      'Hybrid',
    'RESCUE':         'Hybrid',
    'Iron Set':    'Iron Set',
    'Iron':        'Iron',
    'Driver':      'Driver',
    'Wood':        'Wood',
    'Hybrid':      'Hybrid',
    'Wedge':       'Wedge',
    'Putter':      'Putter',
    'Shaft':       'Shaft',
}

def get_brand(name_jp):
    if not name_jp:
        return ''
    for jp, en in JP_BRAND_MAP.items():
        if jp in str(name_jp):
            return en
    return ''

def get_club_type(name_jp, set_contents=''):
    name = str(name_jp)
    sc   = str(set_contents)
    for en_type, en_val in [
        ('Iron Set',     'Iron Set'),
        ('Iron',         'Iron'),
        ('Driver',       'Driver'),
        ('Wood',         'Wood'),
        ('Fairway Wood', 'Wood'),
        ('Hybrid',       'Hybrid'),
        ('Utility',      'Hybrid'),
        ('Wedge',        'Wedge'),
        ('Putter',       'Putter'),
        ('Shaft',        'Shaft'),
        ('Full Set',     'Full Set'),
    ]:
        if en_type in name:
            if en_val == 'Iron' and sc and sc not in ('No', 'Yes', '', '-'):
                if 'pcs' in sc or '#' in sc:
                    return 'Iron Set'
            return en_val
    for jp, en in CLUB_TYPE_JP_MAP.items():
        if jp in name:
            if en == 'Iron' and sc and sc not in ('無', '', '-'):
                if '本' in sc or '#' in sc:
                    return 'Iron Set'
            return en
    return 'Other'

# 공통 base + GDO 고유 키 (判別不能/設定無/WEDGE/ULTRA 등)
FLEX_SHORT_MAP = {
    **BASE_FLEX_SHORT,
    '設定無': '', '判別不能': '??', 'WEDGE': '??', 'ULTRA': '??',
}
FLEX_FULL_MAP = {
    **BASE_FLEX_FULL,
    '??': '??-flex',
}

# 일본어(반각·전각 가타카나, 한자) → 영어 번역 사전
# 반각가타카나는 unicodedata.normalize('NFKC') 후 전각으로 통일된 뒤 매핑
JP_WORD_MAP = {
    # 색상
    'ブラック':      'Black',
    'ホワイト':      'White',
    'レッド':        'Red',
    'ブルー':        'Blue',
    'ゴールド':      'Gold',
    'ネイビー':      'Navy',
    'グリーン':      'Green',
    'オレンジ':      'Orange',
    'ピンク':        'Pink',
    'パープル':      'Purple',
    'シルバー':      'Silver',
    'ボルドー':      'Bordeaux',
    'カッパー':      'Copper',
    'BKカッパー':    '',  # 뒤에 BLACKCOPPER 영문 병기가 있으므로 제거
    # 소재/타입
    'ハイドロブラスト': 'Hydro Blast',
    'スチール':      'Steel',
    'カーボン':      'Carbon',
    # 붙여쓰기 영문 정규화
    'BLACKCOPPER': 'Black Copper',
    # 단독 의미없는 잔여 문자 (제거용 → 빈 문자열)
    'ｲ': '',
    'イ': '',
}

# 공통 base + GDO 고유 색상 (カッパー → Copper)
COLOR_MAP = {
    **BASE_COLOR,
    'カッパー': 'Copper',
}

# XXIO_SHAFT_MODEL_MAP / get_xxio_model_from_shaft 는 shared.common.xxio 에서 import (상단 참조)

NUMBER_NORMALIZE = {
    '1U': '1H', '2U': '2H', '3U': '3H', '4U': '4H', '5U': '5H', '6U': '6H', '7U': '7H',
    'U1': '1H', 'U2': '2H', 'U3': '3H', 'U4': '4H', 'U5': '5H', 'U6': '6H', 'U7': '7H',
    '1W': '1W', '3W': '3W', '5W': '5W', '7W': '7W', '9W': '9W',
    '1H': '1H', '2H': '2H', '3H': '3H', '4H': '4H', '5H': '5H', '6H': '6H', '7H': '7H',
}

LEFT_RIGHT_MAP = {
    '右': 'right', '右用': 'right', 'Right': 'right', 'right': 'right',
    'Right-handed': 'right', 'right-handed': 'right',
    '左': 'left',  '左用': 'left',  'Left': 'left',   'left': 'left',
    'Left-handed': 'left', 'left-handed': 'left',
    'レフティ': 'left', 'Lefty': 'left',
}

def translate_jp_words(text):
    """
    반각가타카나 → NFKC 정규화(전각) 후 JP_WORD_MAP으로 영어 치환.
    치환 후 남은 일본어 문자(가타카나·히라가나·한자)는 제거.
    """
    # 1. 반각 → 전각 정규화
    text = unicodedata.normalize('NFKC', text)
    # 2. 긴 단어 먼저 치환 (부분 매칭 방지)
    for jp, en in sorted(JP_WORD_MAP.items(), key=lambda x: -len(x[0])):
        text = text.replace(jp, (' ' + en + ' ') if en else ' ')
    # 3. 남은 일본어 문자 제거
    text = re.sub(r'[぀-ゟ゠-ヿ一-鿿]', ' ', text)
    # 4. 중복 공백 정리
    text = re.sub(r' {2,}', ' ', text).strip()
    return text

def deduplicate_model(model):
    """
    모델명 내 중복 토큰 제거.
    1단계: 연속 서브시퀀스 중복 제거 (예: FUTURA X7 DUAL BALANCE X7 DUAL BALANCE)
    2단계: 비연속 단일 토큰 중복 제거 (예: SPIDER GT Black TM1 Black, MULLEN2 Black Copper MULLEN2)
           3자 이상 토큰만 대상 (X, GT 등 짧은 약자 보호)
    """
    tokens = model.split()
    if len(tokens) < 2:
        return model

    # 1단계: 연속 서브시퀀스 중복 제거
    result = tokens[:]
    i = 0
    while i < len(result):
        max_win = (len(result) - i) // 2
        removed = False
        for win in range(max_win, 1, -1):
            seg = [t.lower().replace("-","") for t in result[i:i+win]]
            nxt = [t.lower().replace("-","") for t in result[i+win:i+win*2]]
            if seg == nxt:
                del result[i+win:i+win*2]
                removed = True
                break
        if not removed:
            i += 1

    # 2단계: 비연속 단일 토큰 중복 제거 (3자 이상만)
    seen = []
    deduped = []
    for tok in result:
        tok_key = tok.lower().replace("-", "")
        if len(tok_key) >= 3 and tok_key in seen:
            continue
        seen.append(tok_key)
        deduped.append(tok)

    return " ".join(deduped)

def parse_set_contents(set_str):
    """
    '5pcs: #6 #7 #8 #9 PW' -> '5pcs(#6,7,8,9,PW)'
    '5本:#5 #6 #7 #8 #9'   -> '5pcs(#5,6,7,8,9)'
    No / Yes / 無           -> ''
    """
    if not set_str or str(set_str) in ('無', '有', 'No', 'Yes', 'None', '-', '', 'nan'):
        return ''

    def format_clubs(clubs_str):
        tokens = clubs_str.strip().split()
        if not tokens:
            return clubs_str
        cleaned = [t.lstrip('#') for t in tokens]
        return '#' + ','.join(cleaned)

    s = str(set_str)
    m_pcs = re.match(r'(\d+pcs)[:\s]+(.+)', s)
    if m_pcs:
        return f"{m_pcs.group(1)}({format_clubs(m_pcs.group(2).strip())})"
    count_m = re.match(r'(\d+)本', s)
    count   = count_m.group(1) + 'pcs' if count_m else ''
    clubs   = s.split(':')[-1].strip() if ':' in s else s
    if count and clubs:
        return f"{count}({format_clubs(clubs)})"
    return s


if __name__ == '__main__':
    print("GDO 매핑 사전 로드 완료 v1.3")
    # parse_set_contents 테스트
    for t in ['5pcs: #6 #7 #8 #9 PW', '6pcs: #5 #6 #7 #8 #9 PW', 'No', '']:
        print(f"  parse_set_contents({repr(t)}) = {repr(parse_set_contents(t))}")
    # translate_jp_words 테스트
    for t in ['SPIDER GT ﾌﾞﾗｯｸ TM1 Black', 'SPIDERX COPPERWHITE SINGLEBEND X ｲ',
              'TP ﾊｲﾄﾞﾛﾌﾞﾗｽﾄ BANDON TM1', 'BKｶｯﾊﾟｰMULLEN2']:
        print(f"  translate({repr(t)}) = {repr(translate_jp_words(t))}")
    # deduplicate_model 테스트
    for t in ['FUTURA X7 DUAL BALANCE X7 DUAL BALANCE',
              'SELECT FASTBACK SELECT FASTBACK',
              'PHANTOM X 8 19 X 8',
              'SPIDER GT Black TM1 GT Black TM1']:
        print(f"  dedup({repr(t)}) = {repr(deduplicate_model(t))}")
