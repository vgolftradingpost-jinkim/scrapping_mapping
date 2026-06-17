from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import unicodedata

def norm(s):
    """전각 문자를 반각으로 변환"""
    return unicodedata.normalize('NFKC', s).strip() if s else ''

def translate_type(jp):
    m = {'フェアウェイウッド':'Fairway Wood','ユーティリティ':'Utility',
         'アイアンセット':'Iron Set','ドライバー':'Driver','ウェッジ':'Wedge',
         'パター':'Putter','アイアン':'Iron'}
    return m.get(jp, jp)

def translate_flex(jp):
    m = {'Ｓ':'S','Ｒ':'R','Ｌ':'L','Ａ':'A','ＳＲ':'SR','その他':'Other','リシャフト':'Re-shafted'}
    return m.get(jp, norm(jp))

# 수집한 상세 데이터 (순서대로 20개)
detail_data = [
    # (product_code, shaft, mfr_flex, club_type, number, condition, supp_comments, launch_set, product_set, model_year, loft_angle, shaft_length)
    ("2100411447543","cobra Speeder (Fairway)","S","Fairway Wood","FW","C","","","","2014","0.00","42.750"),
    ("2100404463284","2S LB-2000 AQ8 48","R","Fairway Wood","7W","C","","","","2017","21.00","42.000"),
    ("2100406355945","MATRIX VLCT-SP (Fairway)","R","Fairway Wood","FW","C","","","","2015","0.00","43.000"),
    ("2100411090640","Speeder EVOLUTION for CW 50 (Fairway)","S","Fairway Wood","7W","D","","","","2018","21.00","42.250"),
    ("2100411319482","TM1-213 (Fairway)","R","Fairway Wood","7W","C","","","","2013","23.00","42.000"),
    ("2100409056382","TM1-213 (Fairway)","S","Fairway Wood","7W","C","","","","2013","23.00","42.000"),
    ("2100407392055","TM1-213 (Fairway)","S","Fairway Wood","7W","C","","","","2013","23.00","42.000"),
    ("2100400006904","TM1-213 (Fairway)","R","Fairway Wood","7W","C","","","","2013","23.00","42.000"),
    ("2100404706336","Re-shafted","Other","Fairway Wood","7W","C","","","","2016","19.00",""),
    ("2100398040751","TMX-417F","SR","Fairway Wood","7W","C","","","","2016","19.00","42.250"),
    ("2100404923016","BR-X (FW)","S","Fairway Wood","7W","C","","","","2022","21.00","42.000"),
    ("2100410207841","TM1-215 (Fairway)","S","Fairway Wood","7W","C","","","","2015","23.00","42.000"),
    ("2100406647958","TM1-215 (Fairway)","R","Fairway Wood","7W","C","","","","2015","23.00","42.000"),
    ("2100379135520","XXIO MP1100L (HB)","L","Utility","4U","D","","","","2019","22.00","39.000"),
    ("2100408499203","XXIO MP1100L (HB)","L","Utility","5U","D","","","","2019","25.00","38.500"),
    ("2100408981876","XXIO MP1100L (IR) Bordeaux","A","Iron Set","7I","C","","7I.8I.9I.PW.SW","7I,8I,9I,PW,SW","2019","30.00","36.000"),
    ("2100397115917","XXIO MP1100L (DR)","A","Driver","1W","C","","","","2019","12.50","44.000"),
    ("2100405771555","XXIO MP1200L (DR)","L","Driver","1W","C","","","","2021","12.50","43.500"),
    ("2100407883096","XXIO MP1200L (DR) Bordeaux","L","Driver","1W","D","","","","2021","12.50","43.500"),
    ("2100405168973","XXIO MP1200L (DR)","L","Driver","1W","D","","","","2021","12.50","43.500"),
]

# 기존 엑셀 로드
path = '/sessions/pensive-quirky-faraday/mnt/outputs/GolfPartner_Bookmarks_20260309.xlsx'
wb = load_workbook(path)
ws = wb.active

# 스타일
header_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
header_fill = PatternFill('solid', start_color='2F5496')
header_fill2 = PatternFill('solid', start_color='1F3864')  # 새 컬럼은 더 진한 파란색
data_font = Font(name='Arial', size=10)
alt_fill = PatternFill('solid', start_color='DCE6F1')
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
thin = Side(style='thin', color='AAAAAA')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# 새 헤더 추가 (G열부터)
new_headers = [
    'Product Code', 'Shaft', 'Manufacturer Flex', 'Club Type',
    'Number', 'Condition', 'Supplementary Comments',
    'Club Set Combinations at Launch', 'Contents of This Product Club Set',
    'Model Year', 'Head Loft Angle (°)', 'Shaft Length (inches)'
]
start_col = 7  # G열
for i, h in enumerate(new_headers):
    cell = ws.cell(row=1, column=start_col+i, value=h)
    cell.font = header_font
    cell.fill = header_fill2
    cell.alignment = center
    cell.border = border

# 데이터 행 업데이트
for row_idx, detail in enumerate(detail_data, 2):
    is_alt = (row_idx - 2) % 2 == 1
    for col_offset, val in enumerate(detail):
        col = start_col + col_offset
        cell = ws.cell(row=row_idx, column=col, value=val)
        cell.font = data_font
        cell.border = border
        if is_alt:
            cell.fill = alt_fill
        # 가운데 정렬: Product Code, Flex, Number, Condition, Year, Loft, Length
        if col_offset in [0, 2, 4, 5, 9, 10, 11]:
            cell.alignment = center
        else:
            cell.alignment = left

# 새 컬럼 너비 설정
col_widths = {
    'G': 16, 'H': 38, 'I': 20, 'J': 16, 'K': 10,
    'L': 12, 'M': 25, 'N': 30, 'O': 30,
    'P': 13, 'Q': 18, 'R': 20
}
for col_letter, width in col_widths.items():
    ws.column_dimensions[col_letter].width = width

wb.save(path)
print("엑셀 업데이트 완료!")
