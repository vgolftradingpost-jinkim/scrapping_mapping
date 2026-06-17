"""
2026-05-09 수집 데이터 처리 스크립트
Downloads의 gdo_raw_data_20260509.json을 읽어 gdo_save_raw.py RAW_DATA 교체 후 Excel 생성
실행: python run_today.py
"""
import sys, os, json, re, glob
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

# 경로 설정
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)

from gdo_mapping import JP_BRAND_MAP, CLUB_TYPE_JP_MAP, get_brand

# ── 번역 테이블 (gdo_save_raw.py와 동일) ──────────────────────
MONTH_MAP = {
    '1月':'Jan','2月':'Feb','3月':'Mar','4月':'Apr','5月':'May','6月':'Jun',
    '7月':'Jul','8月':'Aug','9月':'Sep','10月':'Oct','11月':'Nov','12月':'Dec',
}
CLUB_TYPE_TRANS = {
    'フェアウェイウッド':'Fairway Wood','ドライバー':'Driver','ハイブリッド':'Hybrid',
    'ユーティリティ':'Utility','アイアンセット':'Iron Set','アイアン（単品）':'Iron',
    'アイアン':'Iron','ウェッジ':'Wedge','パター':'Putter','シャフト':'Shaft',
}
KEYWORD_TRANS = {
    'レフティ':'Lefty','レディス':'Ladies','レディース':'Ladies',
    'スチールシャフト':'Steel shaft','カーボンシャフト':'Carbon shaft',
    '左用':'Left-handed','右用':'Right-handed','ブラック':'Black','ホワイト':'White',
    'レッド':'Red','ブルー':'Blue','シルバー':'Silver','ゴールド':'Gold',
    'ネイビー':'Navy','グリーン':'Green','オレンジ':'Orange','ピンク':'Pink',
    'パープル':'Purple','ボルドー':'Bordeaux','クロム':'Chrome','ライト':'Lite',
    'ヘビー':'Heavy','スタンダード':'Standard','ツアー':'Tour','マックス':'Max',
    'ステルス':'Stealth',
}
LEFT_RIGHT_TRANS = {'右用':'Right-handed','左用':'Left-handed'}
YN_TRANS = {'有':'Yes','無':'No','やや汚れ':'Slightly worn','-':'-'}

def translate_reg_date(val):
    if not val or val == '-': return val
    m = re.match(r'(\d{4})年\s*(\d{1,2})月', str(val))
    if m:
        year, month = m.group(1), m.group(2) + '月'
        return f"{MONTH_MAP.get(month, month)} {year}"
    return val

def translate_set_contents(val):
    if not val or val in ('-', ''): return val
    if val == '無': return 'No'
    val = re.sub(r'(\d+)本', r'\1pcs', val)
    val = val.replace('：', ': ').replace(':', ': ').replace(':  ', ': ')
    return val

def translate_name(name_jp):
    name = name_jp
    for jp in sorted(JP_BRAND_MAP.keys(), key=len, reverse=True):
        if jp in name:
            name = name.replace(jp, JP_BRAND_MAP[jp])
            break
    if 'SRIXON' in name_jp or 'スリクソン' in name_jp:
        name = name.replace('ダンロップ', 'SRIXON').replace('スリクソン', 'SRIXON')
    elif 'XXIO' in name_jp or 'ゼクシオ' in name_jp:
        name = name.replace('ダンロップ', 'XXIO').replace('ゼクシオ', 'XXIO')
    for jp in sorted(CLUB_TYPE_TRANS.keys(), key=len, reverse=True):
        name = name.replace(jp, CLUB_TYPE_TRANS[jp])
    for jp, en in KEYWORD_TRANS.items():
        name = name.replace(jp, en)
    name = re.sub(r'[぀-ゟ゠-ヿ一-鿿]+', ' ', name)
    name = re.sub(r'\s+', ' ', name).strip()
    return name

# ── JSON 로딩 (세션 무관 자동 탐지) ───────────────────────────
# /sessions/*/mnt/{outputs,uploads}/ 및 환경변수 GDO_JSON 순으로 탐색
search_globs = []
env_json = os.environ.get('GDO_JSON')
if env_json:
    search_globs.append(env_json)
search_globs += [
    '/sessions/*/mnt/outputs/gdo_raw_data*.json',
    '/sessions/*/mnt/uploads/gdo_raw_data*.json',
    os.path.join(SCRIPT_DIR, '..', 'excel-results', 'gdo_raw_data*.json'),
]
candidates = []
for g in search_globs:
    candidates += glob.glob(g)
if not candidates:
    print("ERROR: gdo_raw_data*.json을 찾을 수 없습니다. (outputs/uploads 확인)")
    sys.exit(1)
json_path = max(candidates, key=os.path.getmtime)
print(f"JSON 로딩: {json_path}")

with open(json_path, 'r', encoding='utf-8') as f:
    RAW_DATA = json.load(f)
print(f"총 {len(RAW_DATA)}건 로딩 완료")

# ── Excel 생성 ────────────────────────────────────────────────
DATE_STR = os.environ.get('GDO_DATE') or __import__('datetime').date.today().strftime('%Y%m%d')
OUT_PATH = os.path.join(SCRIPT_DIR, '..', 'excel-results', f'GDO_Raw_{DATE_STR}.xlsx')
OUT_PATH = os.path.normpath(OUT_PATH)

COLUMNS = [
    'No.', 'Mgmt Code', 'Product URL', 'Brand', 'Product Name',
    'Shaft', 'Number', 'Loft', 'Flex', 'Length', 'Price (JPY)',
    'Goods No', 'Sale Start Date', 'Hand', 'Rank', 'Set Contents', 'Head Cover'
]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = f'GDO_Raw_{DATE_STR}'

header_fill = PatternFill('solid', fgColor='2E4057')
header_font = Font(bold=True, color='FFFFFF', size=10)
for col_idx, col_name in enumerate(COLUMNS, 1):
    cell = ws.cell(row=1, column=col_idx, value=col_name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')

for row_idx, row in enumerate(RAW_DATA, 2):
    translated = list(row)
    # B열을 商品管理コード로, L열을 Goods No로 스왑 (URL의 GOODS_NO는 C열에 보존)
    translated[1] = row[11]   # B열 <- mgmt_code
    translated[11] = row[1]   # L열 <- goodsNo
    brand_en = get_brand(row[4])
    translated[3] = brand_en if brand_en else row[3]
    translated[4] = translate_name(row[4])
    translated[12] = translate_reg_date(row[12])
    translated[13] = LEFT_RIGHT_TRANS.get(str(row[13]), row[13])
    translated[15] = translate_set_contents(str(row[15]))
    translated[16] = YN_TRANS.get(str(row[16]), row[16])
    for col_idx, val in enumerate(translated, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.alignment = Alignment(vertical='center', wrap_text=False)

col_widths = [5, 14, 60, 20, 70, 30, 8, 10, 8, 8, 12, 16, 14, 10, 8, 25, 10]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

ws.freeze_panes = 'A2'
ws.row_dimensions[1].height = 20
wb.save(OUT_PATH)
print(f"저장 완료: {OUT_PATH}  ({len(RAW_DATA)}건)")
