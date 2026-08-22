"""
브랜드 매핑 공통 모듈 (2026-07-18 통합)

- JP_BRAND_MAP : 일본어 브랜드 → 영문 표준 표기 (구 gdo_mapping/gpr_mapping 중복본 통합, GDO 슈퍼셋 기준)
- BRAND_EN_FIX : 영문 브랜드 casing 표준화 (KOR 인보이스 등 영문 입력용)
- get_brand()  : 부분 문자열 매칭 + SRIXON/XXIO 우선 규칙
"""
import unicodedata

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
    'ゴルフプランナー': 'Golf Planner',
}

# 영문 브랜드 casing 표준화 (대문자 키 → 표준 표기)
BRAND_EN_FIX = {
    'PING': 'PING', 'TAYLORMADE': 'TaylorMade', 'BRIDGESTONE': 'Bridgestone',
    'CALLAWAY': 'Callaway', 'TITLEIST': 'Titleist', 'MIZUNO': 'Mizuno',
    'XXIO': 'XXIO', 'SRIXON': 'SRIXON', 'HONMA': 'HONMA', 'COBRA': 'COBRA',
    'CLEVELAND': 'Cleveland', 'ODYSSEY': 'Odyssey', 'WILSON': 'Wilson',
    'YAMAHA': 'YAMAHA', 'YONEX': 'YONEX', 'PRGR': 'PRGR', 'NIKE': 'Nike',
    'MAJESTY': 'Majesty', 'MARUMAN': 'Maruman', 'KASCO': 'KASCO',
    'DAIWA': 'DAIWA', 'PXG': 'PXG', 'SCOTTY CAMERON': 'Scotty Cameron',
    'FOURTEEN': 'FOURTEEN', 'DUNLOP': 'XXIO',
}


def fix_brand_en(brand_raw):
    """영문 브랜드명 casing 표준화 (미등록 브랜드는 원본 유지)."""
    b = str(brand_raw).strip()
    if not b or b.lower() in ('nan', 'none'):
        return ''
    return BRAND_EN_FIX.get(b.upper(), b)


def get_brand(name_jp):
    """일본어 상품명에서 브랜드 추출.

    - SRIXON/XXIO 우선: ダンロップ 계열 상품은 병기된 서브브랜드로 판별
    - 1차: 상품명이 브랜드로 시작 (신뢰도 최상 — 'マジェスティゴルフ（旧マルマン）' 같은 병기 케이스 방어)
    - 2차: 부분 문자열 매칭 (상품명 중간의 브랜드)
    - 색상 'ピンク'는 'ピン'(PING) 오탐 방지를 위해 제거 후 매칭
    """
    if not name_jp:
        return ''
    name = str(name_jp)
    nfkc = unicodedata.normalize('NFKC', name)
    if 'SRIXON' in nfkc.upper() or 'スリクソン' in name:
        return 'SRIXON'
    if 'XXIO' in nfkc.upper() or 'ゼクシオ' in name:
        return 'XXIO'
    scan = name.replace('ピンク', '')
    for jp, en in JP_BRAND_MAP.items():
        if scan.startswith(jp):
            return en
    for jp, en in JP_BRAND_MAP.items():
        if jp in scan:
            return en
    return ''
