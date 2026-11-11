"""
XXIO 샤프트 → 모델명 매핑 (공통 모듈)

GPR / GDO 매핑에 동일하게 복제돼 있던 로직을 단일화한 것.
동작은 기존 gpr_mapping / gdo_mapping 구현과 완전히 동일하다.
"""
import unicodedata

# 샤프트 모델 prefix → XXIO 세대명 (긴 prefix 먼저 매칭되도록 내림차순 유지)
XXIO_SHAFT_MODEL_MAP = [
    ('mp1400', 'XXIO 14'), ('mp1300', 'XXIO 13'), ('mp1200', 'XXIO 12'),
    ('mp1100', 'XXIO 11'), ('mp1000', 'XXIO 10'), ('mp900',  'XXIO 9'),
    ('mp800',  'XXIO 8'),  ('mp700',  'XXIO 7'),  ('mp600',  'XXIO 6'),
    ('mp500',  'XXIO 5'),  ('mp400',  'XXIO 4'),
    ('mp300',  'XXIO 3'),  ('mp200',  'XXIO 2'),   # 2026-11-11 구형 세대 추가
]


def get_xxio_model_from_shaft(shaft_name, color_suffix=''):
    """샤프트명에서 XXIO 세대 모델명 추출. 없으면 None."""
    shaft_norm = unicodedata.normalize('NFKC', str(shaft_name))
    shaft_lower = shaft_norm.lower().replace(' ', '').replace('-', '')
    for prefix, model in XXIO_SHAFT_MODEL_MAP:
        if prefix in shaft_lower:
            return model + (' ' + color_suffix if color_suffix else '')
    return None
