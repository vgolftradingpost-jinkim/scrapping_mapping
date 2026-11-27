"""
회귀 테스트 러너 (pytest 불필요, 표준 라이브러리 + openpyxl/pandas만 사용)

각 사이트 refine 스크립트를 tests/fixtures/의 고정 입력으로 실행한 결과가
tests/golden/*.xlsx 골든과 셀 단위로 동일한지 검증한다.

정제 규칙을 의도적으로 변경한 경우의 표준 절차:
  1. python tests/run_regression.py        → 실패 확인 (변경 영향 파악)
  2. diff 내용 검토 (의도한 변경만 있는지)
  3. python tests/run_regression.py --update-golden  → 골든 재생성
  4. python tests/run_regression.py        → 전체 통과 확인

실행:
    python tests/run_regression.py                  # 검증
    python tests/run_regression.py --update-golden  # 골든 재생성
종료 코드 0 = 전체 통과, 1 = 불일치 발생
"""
import os, sys, subprocess, tempfile, shutil
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN_DIR = os.path.join(ROOT, 'tests', 'golden')

# (이름, refine 스크립트, 입력파일(fixtures, git 추적), 골든파일)
CASES = [
    ('GDO',
     'gdo/scripts/gdo_refine.py',
     'tests/fixtures/GDO_Raw_20260604.xlsx',
     'gdo_golden.xlsx'),
    # Hybrid 번수(로프트 기준 산출) 커버용 — 20260604 fixture에는 Hybrid가 0건이라 별도 추가 (2026-08-21)
    ('GDO-Hybrid',
     'gdo/scripts/gdo_refine.py',
     'tests/fixtures/GDO_Raw_20260801.xlsx',
     'gdo_hybrid_golden.xlsx'),
    ('GPR',
     'gpr/scripts/gpr_refine.py',
     'tests/fixtures/GolfPartner_Bookmarks_20260517.xlsx',
     'gpr_golden.xlsx'),
    ('KOR',
     'kor/scripts/kor_refine.py',
     'tests/fixtures/20260625_Golfzary.xls',
     'kor_golden.xlsx'),
    # 단품 아이언(Single Iron) 커버용 합성 fixture — 실수집 데이터에 0건 (2026-11-27)
    # 생성 스크립트: tests/make_single_iron_fixtures.py
    ('GDO-SingleIron',
     'gdo/scripts/gdo_refine.py',
     'tests/fixtures/GDO_SingleIron_20261127.xlsx',
     'gdo_single_iron_golden.xlsx'),
    ('GPR-SingleIron',
     'gpr/scripts/gpr_refine.py',
     'tests/fixtures/GolfPartner_SingleIron_20261127.xlsx',
     'gpr_single_iron_golden.xlsx'),
    ('KOR-SingleIron',
     'kor/scripts/kor_refine.py',
     'tests/fixtures/KOR_SingleIron_20261127.xlsx',
     'kor_single_iron_golden.xlsx'),
    # KOR_raw 포맷 — Type='Iron'인 세트 행이 단품으로 오분류되지 않는지 함께 검증
    ('KOR-raw-SingleIron',
     'kor/scripts/kor_refine.py',
     'tests/fixtures/KOR_raw_SingleIron_20261127.xlsx',
     'kor_raw_single_iron_golden.xlsx'),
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


def run_refine(script, input_rel, out_path):
    """refine 스크립트 실행. (성공여부, 오류메시지) 반환."""
    script_abs = os.path.join(ROOT, script)
    input_abs = os.path.join(ROOT, input_rel)
    for p in (script_abs, input_abs):
        if not os.path.exists(p):
            return False, f'파일 없음: {p}'
    proc = subprocess.run(
        [sys.executable, script_abs, input_abs, out_path],
        capture_output=True, text=True,
        cwd=os.path.dirname(script_abs),
    )
    if proc.returncode != 0:
        return False, f'스크립트 실행 실패:\n{proc.stderr[-500:]}'
    if not os.path.exists(out_path):
        return False, '출력 파일 미생성'
    return True, ''


def run_case(name, script, input_rel, golden_name):
    golden_abs = os.path.join(GOLDEN_DIR, golden_name)
    if not os.path.exists(golden_abs):
        return False, [f'골든 없음: {golden_abs} (--update-golden 으로 생성)']
    with tempfile.TemporaryDirectory() as td:
        out = os.path.join(td, 'out.xlsx')
        ok, err = run_refine(script, input_rel, out)
        if not ok:
            return False, [err]
        expected = load_cells(golden_abs)
        actual = load_cells(out)
        diffs = diff_rows(expected, actual)
        return (len(diffs) == 0), diffs


def update_goldens():
    os.makedirs(GOLDEN_DIR, exist_ok=True)
    print('=' * 60)
    print('골든 재생성 (--update-golden)')
    print('=' * 60)
    ok_all = True
    for name, script, inp, golden in CASES:
        golden_abs = os.path.join(GOLDEN_DIR, golden)
        with tempfile.TemporaryDirectory() as td:
            out = os.path.join(td, 'out.xlsx')
            ok, err = run_refine(script, inp, out)
            if not ok:
                ok_all = False
                print(f'  ✗ {name}: {err}')
                continue
            shutil.copyfile(out, golden_abs)
            n = len(load_cells(golden_abs)) - 1
            print(f'  ✓ {name}: 골든 갱신 ({n}행) → {golden}')
    print('=' * 60)
    sys.exit(0 if ok_all else 1)


def main():
    if '--update-golden' in sys.argv:
        update_goldens()
        return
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
                # 실행 오류·골든 없음 등은 문자열 메시지로 들어옴 (튜플 인덱싱 금지)
                if isinstance(d, str):
                    print(f'      {d}')
                    continue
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
