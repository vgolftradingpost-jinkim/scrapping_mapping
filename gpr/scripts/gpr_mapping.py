"""
GolfPartner.jp Shopify 매핑 사전
v2.5 (2026-06-13): FLEX/COLOR 매핑을 shared/common base 로 단일화 (방식 B)
v2.4 (2026-06-13): XXIO 샤프트 매핑을 shared/common/xxio.py 로 단일화
v2.3 (2026-05-17): PUTTER_JP_MAP 추가 (Putter 일본어 번역)
"""
import unicodedata
import os, sys
# shared/ 를 import 경로에 추가 (scripts → gpr → 04 scrapping_mapping → shared)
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
    'ウィルソン': 'Wilson', 'アダムス': 'Adams', 'カタナゴルフ': 'KATANA',
    'キャスコ': 'KASCO', 'マルマン': 'Maruman', 'ダイワ': 'DAIWA',
    'スコッティキャメロン': 'Scotty Cameron', 'オデッセイ': 'Odyssey',
    'ナイキ': 'Nike', 'マジェスティゴルフ': 'Majesty', 'マジェスティ': 'Majesty',
    'テーラーメード': 'TaylorMade', 'フォーティーン': 'FOURTEEN',
    'アキラ': 'AKIRA', 'ジャンボ尾崎': 'Jumbo',
}

CLUB_TYPE_MAP = {
    'Fairway Wood': 'Wood', 'Driver': 'Driver', 'Utility': 'Hybrid',
    'Iron Set': 'Iron Set', 'Wedge': 'Wedge', 'Putter': 'Putter', 'Full Set': 'Full Set',
    'フェアウェイウッド': 'Wood', 'ドライバー': 'Driver', 'ユーティリティ': 'Hybrid',
    'アイアンセット': 'Iron Set', 'アイアン': 'Iron', 'ウェッジ': 'Wedge',
    'パター': 'Putter', 'フルセット': 'Full Set',
}

# FLEX/COLOR: 공통 base 사용 (GPR 고유 키 없음)
FLEX_SHORT_MAP = dict(BASE_FLEX_SHORT)
FLEX_FULL_MAP  = dict(BASE_FLEX_FULL)
COLOR_MAP      = dict(BASE_COLOR)

# Putter 모델명 및 샤프트 관련 일본어 번역 (NFKC 정규화 후 적용)
PUTTER_JP_MAP = {
    'スモールスラント': 'Small Slant',
    'ラージスラント': 'Large Slant',
    'クランクネック': 'Crank Neck',
    'シングルベンド': 'Single Bend',
    'ダブルベンド': 'Double Bend',
    'センターシャフト': 'Center Shaft',
    'フローネック': 'Flow Neck',
    'ミッドベンド': 'Mid Bend',
    'ショートスラント': 'Short Slant',
    'スチール': 'Steel',
    'カーボン': 'Carbon',
    'グラファイト': 'Graphite',
    'プラチナム': 'PLATINUM',
    'ツアー': 'Tour',
    'セレクト': 'select',
    'ニューポート': 'NEWPORT',
    'マレット': 'MALLET',
    'ミッドマレット': 'MID MALLET',
}

# XXIO_SHAFT_MODEL_MAP / get_xxio_model_from_shaft 는 shared.common.xxio 에서 import (상단 참조)

NUMBER_NORMALIZE = {
    '1U': '1H', '2U': '2H', '3U': '3H', '4U': '4H', '5U': '5H', '6U': '6H', '7U': '7H',
    'U1': '1H', 'U2': '2H', 'U3': '3H', 'U4': '4H', 'U5': '5H', 'U6': '6H', 'U7': '7H',
    '1W': '1W', '2W': '2W', '3W': '3W', '4W': '4W', '5W': '5W',
    '6W': '6W', '7W': '7W', '8W': '8W', '9W': '9W',
    '1H': '1H', '2H': '2H', '3H': '3H', '4H': '4H', '5H': '5H', '6H': '6H', '7H': '7H',
    'FW': 'FW',
    '#1': '#1', '#2': '#2', '#3': '#3', '#4': '#4', '#5': '#5',
    '#6': '#6', '#7': '#7', '#8': '#8', '#9': '#9',
}

TYPE_NORMALIZE = {
    'iron set': 'Iron Set', 'Iron set': 'Iron Set', 'wood': 'Wood',
    'Hybrid ': 'Hybrid', 'Wedge ': 'Wedge',
}

if __name__ == '__main__':
    print("매핑 사전 로드 완료")
    tests = ['XXIO MP400L', 'XXIO MP700L(FW)', 'XXIO MP500L(IRON)', 'XXIO MP1000L']
    for t in tests:
        print(f"  {t} -> {get_xxio_model_from_shaft(t)}")
