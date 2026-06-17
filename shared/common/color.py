"""
색상 매핑 공통 base (방식 B: 교집합 base + 사이트별 override)

세 사이트에 값 충돌 없이 공통으로 나타나는 단색 키만 모음.

⚠️ 치환 순서 주의: COLOR_MAP은 `for jp, en in COLOR_MAP.items()` 로 순차 치환되므로
   복합 색상(예: 'ツアークローム')은 단색(예: 'クローム')보다 반드시 먼저 와야 한다.
   따라서 사이트 mapping 에서 복합 색상을 가진 경우:
       COLOR_MAP = {**<복합/고유 색상>, **BASE_COLOR}
   처럼 고유 색상을 base 앞에 두어 우선 매칭되게 한다.
"""

BASE_COLOR = {
    'ボルドー': 'Bordeaux', 'ブラック': 'Black', 'ホワイト': 'White',
    'レッド': 'Red', 'ブルー': 'Blue', 'ゴールド': 'Gold',
    'ネイビー': 'Navy', 'グリーン': 'Green', 'オレンジ': 'Orange',
    'ピンク': 'Pink', 'パープル': 'Purple', 'シルバー': 'Silver',
}
