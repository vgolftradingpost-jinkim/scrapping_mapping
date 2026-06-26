"""
회귀 테스트 러너 (pytest 불필요, 표준 라이브러리 + openpyxl/pandas만 사용)

각 사이트 refine 스크립트를 고정 입력으로 실행한 결과가
tests/golden/*.xlsx 골든과 셀 단위로 동일한지 검증한다.

리팩터링(공통 모듈 통합) 전후로 출력이 바뀌지 않았음을 보장하는 안전망.

실행:
    python tests/run_regression.py
종료 코드 0 = 전체 통과, 1 = 불일치 발생
"""
import os, sys, subprocess, tempfile
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN_DIR = os.path.join(ROOT, 'tests', 'golden')

# (이름, refine 스크립트, 입력파일, 골든파일)
CASES = [
    ('GDO',
     'gdo/scripts/gdo_refine.py',
     'gdo/excel-results/GDO_Raw_20260604.xlsx',
     'gdo_golden.xlsx'),
    ('KOR',
     'kor/scripts/kor_refine.py',
     'kor/input/260322 KOR_51.xlsx',
     'kor_golden.xlsx'),
    ('GPR',
     'gpr/scripts/gpr_refine.py',
     'gpr/excel-results/GolfPartner_Bookmarks_20260517.xlsx',
     'gpr_golden.xlsx'),
]


def load_cells(path):
    """워크북 첫 시트를 행 단위 튜플 리스트로 반환."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append(tuple('' if c is None else str(c) for c in row))
    return rows


def diff_rows(expected, actual):
    """불일치 (행번호, 기대, 실제) 리스트 반환."""
    diffs = []
    if len(expected) != len(actual):
        diffs.append(('ROWCOUNT', f'{len(expected)}행', f'{len(actual)}행'))
    for i in range(min(len(expected), len(actual))):
        if expected[i] != actual[i]:
            diffs.append((i + 1, expected[i], actual[i]))
    return diffs


def run_case(name, script, input_rel, golden_name):
    script_abs = os.path.join(ROOT, script)
    input_abs = os.path.join(ROOT, input_rel)
    golden_abs = os.path.join(GOLDEN_DIR, golden_name)

    for p in (script_abs, input_abs, golden_abs):
        if not os.path.exists(p):
            return False, [f'파일 없음: {p}']

    with tempfile.TemporaryDirectory() as td:
        out = os.path.join(td, 'out.xlsx')
        proc = subprocess.run(
            [sys.executable, script_abs, input_abs, out],
            capture_output=True, text=True,
            cwd=os.path.dirname(script_abs),
        )
        if proc.returncode != 0:
            return False, [f'스크립트 실행 실패:\n{proc.stderr[-500:]}']
        if not os.path.exists(out):
            return False, ['출력 파일 미생성']

        expected = load_cells(golden_abs)
        actual = load_cells(out)
        diffs = diff_rows(expected, actual)
        return (len(diffs) == 0), diffs


def main():
    all_pass = True
    print('=' * 60)
    print('회귀 테스트 시작')
    print('=' * 60)
    for name, script, inp, golden in CASES:
        ok, diffs = run_case(name, script, inp, golden)
        if ok:
            print(f'  ✓ {name}: 골든과 일치')
        else:
            all_pass = False
            print(f'  ✗ {name}: {len(diffs)}건 불일치')
            for d in diffs[:5]:
                print(f'      행 {d[0]}:')
                print(f'        기대: {d[1]}')
                print(f'        실제: {d[2]}')
            if len(diffs) > 5:
                print(f'      ... 외 {len(diffs) - 5}건')
    print('=' * 60)
    if all_pass:
        print('결과: 전체 통과 ✓')
    else:
        print('결과: 실패 ✗ (위 불일치 확인)')
    print('=' * 60)
    sys.exit(0 if all_pass else 1)


if __name__ == '__main__':
    main()
