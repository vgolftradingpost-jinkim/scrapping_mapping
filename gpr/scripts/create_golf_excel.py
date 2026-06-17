from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()
ws = wb.active
ws.title = "Bookmark_20260309"

# 데이터
data = [
    ("Cobra BIO CELL 5-7W (Black)", "コブラ cobra BIO CELL 5-7W（ブラック）", "https://www.golfpartner.jp/shop/g/g2100411447543/", 9707, "2026/03/09 7:50:52"),
    ("Honma Golf LB-808 Limited Edition 7W", "本間ゴルフ LB-808 Limited Edition 7W", "https://www.golfpartner.jp/shop/g/g2100404463284/", 8609, "2026/03/09 7:50:10"),
    ("Cobra FLY-Z 5-7W (White) USA", "コブラ cobra FLY-Z 5-7W（ホワイト）USA", "https://www.golfpartner.jp/shop/g/g2100406355945/", 8598, "2026/03/09 7:49:54"),
    ("Callaway ROGUE STAR 7W", "キャロウェイ ROGUE STAR 7W", "https://www.golfpartner.jp/shop/g/g2100411090640/", 8587, "2026/03/09 7:49:33"),
    ("TaylorMade RBZ STAGE 2 7W", "テーラーメイド RBZ STAGE 2 7W", "https://www.golfpartner.jp/shop/g/g2100411319482/", 8587, "2026/03/09 7:49:28"),
    ("TaylorMade RBZ STAGE 2 7W", "テーラーメイド RBZ STAGE 2 7W", "https://www.golfpartner.jp/shop/g/g2100409056382/", 8587, "2026/03/09 7:49:25"),
    ("TaylorMade RBZ STAGE 2 7W", "テーラーメイド RBZ STAGE 2 7W", "https://www.golfpartner.jp/shop/g/g2100407392055/", 8587, "2026/03/09 7:49:20"),
    ("TaylorMade RBZ STAGE 2 7W", "テーラーメイド RBZ STAGE 2 7W", "https://www.golfpartner.jp/shop/g/g2100400006904/", 8587, "2026/03/09 7:49:17"),
    ("Yamaha inpres UD+2 7W", "ヤマハ inpres UD+2 7W", "https://www.golfpartner.jp/shop/g/g2100404706336/", 8587, "2026/03/09 7:48:57"),
    ("Yamaha inpres UD+2 7W", "ヤマハ inpres UD+2 7W", "https://www.golfpartner.jp/shop/g/g2100398040751/", 8587, "2026/03/09 7:48:49"),
    ("Mizuno BR-X 7W", "ミズノ BR-X 7W", "https://www.golfpartner.jp/shop/g/g2100404923016/", 8587, "2026/03/09 7:48:33"),
    ("TaylorMade AERO BURNER 7W", "テーラーメイド AERO BURNER 7W", "https://www.golfpartner.jp/shop/g/g2100410207841/", 8587, "2026/03/09 7:48:16"),
    ("TaylorMade AERO BURNER 7W", "テーラーメイド AERO BURNER 7W", "https://www.golfpartner.jp/shop/g/g2100406647958/", 8587, "2026/03/09 7:48:13"),
    ("Dunlop XXIO (2020) H4 Ladies", "ダンロップ XXIO（2020）H4 レディース", "https://www.golfpartner.jp/shop/g/g2100379135520/", 16439, "2026/03/09 7:34:27"),
    ("Dunlop XXIO (2020) H5 Ladies", "ダンロップ XXIO（2020）H5 レディース", "https://www.golfpartner.jp/shop/g/g2100408499203/", 15307, "2026/03/09 7:34:19"),
    ("Dunlop XXIO (2020) 5S Bordeaux Ladies (5-piece set)", "ダンロップ XXIO（2020）5S（ボルドー）レディース 5本セット", "https://www.golfpartner.jp/shop/g/g2100408981876/", 57867, "2026/03/09 7:31:21"),
    ("Dunlop XXIO (2020) 12.5° Ladies", "ダンロップ XXIO（2020）12.5° レディース", "https://www.golfpartner.jp/shop/g/g2100397115917/", 26506, "2026/03/09 7:29:23"),
    ("Dunlop XXIO (2022) 12.5° Ladies", "ダンロップ XXIO（2022）12.5° レディース", "https://www.golfpartner.jp/shop/g/g2100405771555/", 34034, "2026/03/09 7:27:40"),
    ("Dunlop XXIO (2022) 12.5° Bordeaux Ladies", "ダンロップ XXIO（2022）12.5°（ボルドー）レディース", "https://www.golfpartner.jp/shop/g/g2100407883096/", 29879, "2026/03/09 7:26:57"),
    ("Dunlop XXIO (2022) 12.5° Ladies", "ダンロップ XXIO（2022）12.5° レディース", "https://www.golfpartner.jp/shop/g/g2100405168973/", 28759, "2026/03/09 7:26:31"),
]

# 스타일
header_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
header_fill = PatternFill('solid', start_color='2F5496')
data_font = Font(name='Arial', size=10)
alt_fill = PatternFill('solid', start_color='DCE6F1')
center = Alignment(horizontal='center', vertical='center')
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
thin = Side(style='thin', color='AAAAAA')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# 헤더
headers = ['No.', 'Product Name (English)', 'Product Name (Japanese)', 'Product URL', 'Price (JPY)', 'Update Date']
ws.append(headers)
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center
    cell.border = border

# 데이터 행
for i, row in enumerate(data, 1):
    ws.append([i] + list(row))
    fill = alt_fill if i % 2 == 0 else None
    for col in range(1, 7):
        cell = ws.cell(row=i+1, column=col)
        cell.font = data_font
        cell.border = border
        if fill:
            cell.fill = fill
        if col in [1, 5]:
            cell.alignment = center
        else:
            cell.alignment = left

# 컬럼 너비
ws.column_dimensions['A'].width = 6
ws.column_dimensions['B'].width = 45
ws.column_dimensions['C'].width = 40
ws.column_dimensions['D'].width = 55
ws.column_dimensions['E'].width = 14
ws.column_dimensions['F'].width = 22

# 행 높이
ws.row_dimensions[1].height = 25
for i in range(2, len(data)+2):
    ws.row_dimensions[i].height = 20

# 틀 고정
ws.freeze_panes = 'A2'

out = '/sessions/pensive-quirky-faraday/mnt/outputs/GolfPartner_Bookmarks_20260309.xlsx'
wb.save(out)
print("저장 완료:", out)
