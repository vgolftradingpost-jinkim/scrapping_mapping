"""
Shopify Ready 출력 자동 검증기 (2026-07-18)

refine 스크립트 말미에서 자동 호출되어 납품 전 결함을 잡는다.
점검 항목:
  ① 일본어(가나/한자/반각가타카나) 잔존
  ② 'nan'/'None' 문자열, 단독 '-flex', 미번역 마커(設定無/判別不能/可変/計測項目外)
  ③ TYPE 허용값
  ④ PRICE 숫자 여부
  ⑤ SPECIFICATION이 -handed로 끝나는지
반환: 이슈 문자열 리스트 (빈 리스트 = 통과)
"""
import re
import openpyxl

JP_RE = re.compile(r'[぀-ゟ゠-ヿ一-鿿ｦ-ﾟ]')
NAN_RE = re.compile(r'\b(nan|None)\b')
ORPHAN_FLEX_RE = re.compile(r'(?:^|,\s*)-flex')
BAD_MARKERS = ['設定無', '判別不能', '可変', '計測項目外', '純正']
# 2026-11-27: 단품 아이언 TYPE을 'Iron' → 'Single Iron'으로 변경.
# 'Iron'을 허용 목록에서 제거했으므로 옛 표기가 남은 출력은 자동 검출된다.
ALLOWED_TYPES = {'Driver', 'Wood', 'Hybrid', 'Single Iron', 'Iron Set', 'Wedge',
                 'Putter', 'Shaft', 'Full Set', 'Other'}


def validate_file(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return ['빈 파일']
    header = [str(h) for h in rows[0]]
    idx = {h: i for i, h in enumerate(header)}
    issues = []

    def col(row, name):
        i = idx.get(name)
        return '' if i is None or row[i] is None else str(row[i])

    for rn, row in enumerate(rows[1:], 2):
        name = col(row, 'PRODUCT NAME')
        spec = col(row, 'SPECIFICATION')
        typ = col(row, 'TYPE')
        price = col(row, 'PRICE')
        text = name + ' | ' + spec

        if JP_RE.search(text):
            issues.append(f"r{rn}: 일본어 잔존 → {text[:80]}")
        if NAN_RE.search(text):
            issues.append(f"r{rn}: nan/None 문자열 → {text[:80]}")
        if ORPHAN_FLEX_RE.search(spec):
            issues.append(f"r{rn}: 단독 '-flex' → {spec[:80]}")
        for mkr in BAD_MARKERS:
            if mkr in text:
                issues.append(f"r{rn}: 미처리 마커 '{mkr}' → {text[:80]}")
        if typ and typ not in ALLOWED_TYPES:
            issues.append(f"r{rn}: 비허용 TYPE '{typ}'")
        if price:
            try:
                float(str(price).replace(',', ''))
            except ValueError:
                issues.append(f"r{rn}: PRICE 비숫자 '{price}'")
        if spec and not spec.rstrip().endswith('-handed'):
            issues.append(f"r{rn}: SPEC이 -handed로 끝나지 않음 → {spec[-50:]}")
    return issues


if __name__ == '__main__':
    import sys
    if len(sys.argv) < 2:
        print('사용법: python validate.py <output.xlsx>')
        sys.exit(1)
    found = validate_file(sys.argv[1])
    if found:
        print(f'⚠️ 검증 경고 {len(found)}건:')
        for it in found:
            print('  -', it)
        sys.exit(1)
    print('출력 검증 통과 ✓')
