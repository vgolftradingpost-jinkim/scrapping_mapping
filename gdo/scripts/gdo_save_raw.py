"""[LEGACY] run_today.py로 대체됨 (2026-07-18). 참고용으로만 보관."""
"""
GDO 수집 데이터 → 원본 Excel 저장 스크립트
사용법: python gdo_save_raw.py  (데이터가 이 파일에 내장됨)
"""
import sys, os, re
sys.path.insert(0, os.path.dirname(__file__))
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime
from gdo_mapping import JP_BRAND_MAP, CLUB_TYPE_JP_MAP, get_brand

# ============================================================
# 번역 테이블 및 함수
# ============================================================

# 일본어 월 → 영어 월 약어
MONTH_MAP = {
    '1月': 'Jan', '2月': 'Feb', '3月': 'Mar', '4月': 'Apr',
    '5月': 'May', '6月': 'Jun', '7月': 'Jul', '8月': 'Aug',
    '9月': 'Sep', '10月': 'Oct', '11月': 'Nov', '12月': 'Dec',
}

# 상품명 내 일본어 클럽 종류 키워드 → 영어
CLUB_TYPE_TRANS = {
    'フェアウェイウッド': 'Fairway Wood',
    'ドライバー':         'Driver',
    'ハイブリッド':       'Hybrid',
    'ユーティリティ':     'Utility',
    'アイアンセット':     'Iron Set',
    'アイアン（単品）':   'Iron',
    'アイアン':           'Iron',
    'ウェッジ':           'Wedge',
    'パター':             'Putter',
    'シャフト':           'Shaft',
}

# 상품명 내 일본어 수식어/형용사 → 영어
KEYWORD_TRANS = {
    'レフティ':   'Lefty',
    'レディス':   'Ladies',
    'レディース': 'Ladies',
    'スチールシャフト': 'Steel shaft',
    'カーボンシャフト': 'Carbon shaft',
    '左用':       'Left-handed',
    '右用':       'Right-handed',
    'ブラック':   'Black',
    'ホワイト':   'White',
    'レッド':     'Red',
    'ブルー':     'Blue',
    'シルバー':   'Silver',
    'ゴールド':   'Gold',
    'ネイビー':   'Navy',
    'グリーン':   'Green',
    'オレンジ':   'Orange',
    'ピンク':     'Pink',
    'パープル':   'Purple',
    'ボルドー':   'Bordeaux',
    'クロム':     'Chrome',
    'ライト':     'Lite',
    'ヘビー':     'Heavy',
    'スタンダード': 'Standard',
    'ツアー':     'Tour',
    'マックス':   'Max',
    'ステルス':   'Stealth',        # 모델명 포함이지만 혹시 단독으로 남으면 변환
}

# Left/Right 번역
LEFT_RIGHT_TRANS = {'右用': 'Right-handed', '左用': 'Left-handed'}

# 有/無 번역
YN_TRANS = {'有': 'Yes', '無': 'No', 'やや汚れ': 'Slightly worn', '-': '-'}

# Reg Date: "2022年 2月" → "Feb 2022"
def translate_reg_date(val):
    if not val or val == '-':
        return val
    # "YYYY年 M月" or "YYYY年M月"
    m = re.match(r'(\d{4})年\s*(\d{1,2})月', str(val))
    if m:
        year, month = m.group(1), m.group(2) + '月'
        return f"{MONTH_MAP.get(month, month)} {year}"
    return val

# Set Contents: "5本:#6 #7 #8 #9 PW" → "5pcs: #6 #7 #8 #9 PW"
def translate_set_contents(val):
    if not val or val in ('-', ''):
        return val
    if val == '無':
        return 'No'
    val = re.sub(r'(\d+)本', r'\1pcs', val)
    val = val.replace('：', ': ').replace(':', ': ').replace(':  ', ': ')
    return val

# 상품명 일본어 → 영어 번역
def translate_name(name_jp):
    name = name_jp
    # 1. 브랜드명 치환 (가장 긴 것 우선)
    for jp in sorted(JP_BRAND_MAP.keys(), key=len, reverse=True):
        if jp in name:
            name = name.replace(jp, JP_BRAND_MAP[jp])
            break
    # SRIXON/XXIO 예외
    if 'SRIXON' in name_jp or 'スリクソン' in name_jp:
        name = name.replace('ダンロップ', 'SRIXON').replace('スリクソン', 'SRIXON')
    elif 'XXIO' in name_jp or 'ゼクシオ' in name_jp:
        name = name.replace('ダンロップ', 'XXIO').replace('ゼクシオ', 'XXIO')
    # 2. 클럽 종류 치환 (가장 긴 것 우선)
    for jp in sorted(CLUB_TYPE_TRANS.keys(), key=len, reverse=True):
        name = name.replace(jp, CLUB_TYPE_TRANS[jp])
    # 3. 기타 키워드 치환
    for jp, en in KEYWORD_TRANS.items():
        name = name.replace(jp, en)
    # 4. 남은 일본어 히라가나/카타카나 정리 (공백으로 치환 후 중복 공백 제거)
    name = re.sub(r'[\u3040-\u309F\u30A0-\u30FF\u4E00-\u9FFF]+', ' ', name)
    name = re.sub(r'\s+', ' ', name).strip()
    return name

# ============================================================
# 수집된 원본 데이터 (GDO 즐겨찾기 + 상세 페이지 병합)
# 수집일: 2026-05-09  |  총 186건 (1-10페이지, DOM 직접 수집)
# 컬럼: no, goods_no, product_url, brand_jp, name_jp,
#       shaft, number, loft, flex, length, price_jpy,
#       mgmt_code, reg_date, left_right, rank, set_contents, head_cover
# ============================================================
RAW_DATA = [
[1, '2005535596', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005535596', 'タイトリスト', 'タイトリスト Vokey SM8 TOUR CHROME ボーケイデザイン SM8 ツアークローム ウェッジ スチールシャフト 【54-14】', 'スチールシャフト', 'AW', '54-14', '判別不能', '', '7980', '2010509549359', '2020年 3月', '右用', 'D', '無', '無'],
[2, '2006086176', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006086176', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックスアイアン アイアン KBS MAX MT85 JP', 'KBS MAX MT85 JP', '', '', 'S', '', '43980', '2010510956160', '2021年 2月', '右用', 'CD', '5本:#6 #7 #8 #9 PW', '無'],
[3, '2006126274', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006126274', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックスアイアン アイアン KBS MAX MT85 JP', 'KBS MAX MT85 JP', '', '', 'S', '', '34980', '2010511061122', '2021年 2月', '右用', 'D', '5本:#6 #7 #8 #9 PW', '無'],
[4, '2005435095', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005435095', 'テーラーメイド', 'テーラーメイド STEALTH RESCUE ステルス RESCUE ユーティリティ TENSEI RED TM60(2022) 【U4】', 'TENSEI RED TM60(2022)', 'U4', '22', 'R', '39.75', '14433', '2010509224720', '2022年 2月', '右用', 'CD', '無', '有'],
[5, '2005863239', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005863239', 'テーラーメイド', 'テーラーメイド STEALTH RESCUE ステルス RESCUE ユーティリティ KBS MAX MT85 JP 【U4】', 'KBS MAX MT85 JP', 'U4', '22', 'S', '39.5', '13980', '2010510501834', '2022年 2月', '右用', 'D', '無', '有'],
[6, '2006052070', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006052070', 'テーラーメイド', 'テーラーメイド STEALTH RESCUE ステルス RESCUE ユーティリティ TENSEI RED TM60(2022) 【U4】', 'TENSEI RED TM60(2022)', 'U4', '22', 'R', '39.75', '13980', '2010510822489', '2022年 2月', '右用', 'D', '無', '有'],
[7, '2006108085', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006108085', 'テーラーメイド', 'テーラーメイド STEALTH 2 HD RESCUE ステルス2 HD レスキュー ユーティリティ TENSEI RED TM60(2022) 【U4】', 'TENSEI RED TM60(2022)', 'U4', '23', 'R', '39.75', '13980', '2010511026527', '2023年 2月', '右用', 'D', '無', 'やや汚れ'],
[8, '2006074388', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006074388', 'テーラーメイド', 'テーラーメイド STEALTH RESCUE US ステルス RESCUE US ユーティリティ VENTUS RED 6(VELOCOREなし) 【U4】', 'VENTUS RED 6(VELOCOREなし)', 'U4', '22', 'R', '40.25', '12980', '2010510907766', '2022年 2月', '右用', 'D', '無', '無'],
[9, '2006116635', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006116635', 'テーラーメイド', 'テーラーメイド STEALTH RESCUE ステルス RESCUE ユーティリティ N.S.PRO MODUS3 TOUR 105 【U4】', 'N.S.PRO MODUS3 TOUR 105', 'U4', '22', 'S', '39.5', '12980', '2010511039701', '2022年 2月', '右用', 'CD', '無', '無'],
[10, '2005393030', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005393030', 'テーラーメイド', 'テーラーメイド STEALTH 2 RESCUE ステルス2 レスキュー ユーティリティ Diamana Blue TM60 【U4】', 'Diamana Blue TM60', 'U4', '22', 'R', '40.75', '12733', '2010509058585', '2023年 2月', '右用', 'CD', '無', '無'],
[11, '2006068843', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006068843', 'テーラーメイド', 'テーラーメイド P790(2019) アイアン N.S.PRO MODUS3 TOUR 105', 'N.S.PRO MODUS3 TOUR 105', '', '', 'S', '', '54980', '2010510892680', '2019年 9月', '右用', 'C', '5本:#6 #7 #8 #9 PW', '無'],
[12, '2006118851', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006118851', 'テーラーメイド', 'テーラーメイド P790(2019) US アイアン Dynamic Gold 105 VSS', 'Dynamic Gold 105 VSS', '', '', 'S300', '', '48980', '2010511058344', '2019年 9月', '右用', 'CD', '6本:#5 #6 #7 #8 #9 PW', '無'],
[13, '2006054352', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006054352', 'テーラーメイド', 'テーラーメイド STEALTH ステルス フェアウェイウッド TENSEI RED TM50(2022) 【3W】', 'TENSEI RED TM50(2022)', '3W', '15', 'R', '43.25', '13980', '2010510838121', '2022年 2月', '右用', 'CD', '無', '無'],
[14, '2006070649', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006070649', 'テーラーメイド', 'テーラーメイド STEALTH ステルス フェアウェイウッド TENSEI RED TM50(2022) 【3W】', 'TENSEI RED TM50(2022)', '3W', '15', 'S', '43.25', '14980', '2010510901788', '2022年 2月', '右用', 'CD', '無', '有'],
[15, '2006105775', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006105775', 'テーラーメイド', 'テーラーメイド STEALTH ステルス フェアウェイウッド TENSEI RED TM50(2022) 【3W】', 'TENSEI RED TM50(2022)', '3W', '15', 'S', '43.25', '14980', '2010511015569', '2022年 2月', '右用', 'CD', '無', '有'],
[16, '2006089721', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006089721', 'テーラーメイド', 'テーラーメイド STEALTH US ステルス US フェアウェイウッド VENTUS RED 6 US 【3W】', 'VENTUS RED 6 US', '3W', '15', 'S', '43.25', '14980', '2010510969597', '2022年 2月', '右用', 'CD', '無', '有'],
[17, '2006100606', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006100606', 'テーラーメイド', 'テーラーメイド SIM2 MAX US フェアウェイウッド VENTUS BLUE FW 6(VELOCOREなし) 【3W】', 'VENTUS BLUE FW 6(VELOCOREなし)', '3W', '15', 'S', '43.25', '16980', '2010511002620', '2021年 1月', '右用', 'C', '無', '無'],
[18, '2005862951', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005862951', 'テーラーメイド', 'テーラーメイド SIM2 MAX US フェアウェイウッド VENTUS BLUE FW 6(VELOCOREなし) 【3W】', 'VENTUS BLUE FW 6(VELOCOREなし)', '3W', '15', 'S', '43.25', '15980', '2010510491432', '2021年 1月', '右用', 'CD', '無', '有'],
[19, '2006086434', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006086434', 'テーラーメイド', 'テーラーメイド SIM2 MAX-D SIM2 マックス-D フェアウェイウッド TENSEI BLUE TM50(2021) 【3W】', 'TENSEI BLUE TM50(2021)', '3W', '16', 'S', '43.25', '13980', '2010510953473', '2021年 1月', '右用', 'D', '無', '有'],
[20, '2006051739', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006051739', 'テーラーメイド', 'テーラーメイド SIM2 MAX-D SIM2 マックス-D フェアウェイウッド TENSEI BLUE TM50(2021) 【3W】', 'TENSEI BLUE TM50(2021)', '3W', '16', 'S', '43.25', '14980', '2010510828429', '2021年 1月', '右用', 'CD', '無', '無'],
[21, '2005409388', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005409388', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックス フェアウェイウッド TENSEI BLUE TM50(2021) 【5W】', 'TENSEI BLUE TM50(2021)', '5W', '18', 'S', '42.25', '15282', '2003004976027', '2021年 1月', '右用', 'CD', '無', '無'],
[22, '2006133730', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006133730', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックス フェアウェイウッド TENSEI BLUE TM50(2021) 【5W】', 'TENSEI BLUE TM50(2021)', '5W', '18', 'S', '42.25', '15980', '2010511089331', '2021年 1月', '右用', 'CD', '無', '無'],
[23, '2006116475', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006116475', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックス フェアウェイウッド TENSEI BLUE TM50(2021) 【3W】', 'TENSEI BLUE TM50(2021)', '3W', '15', 'S', '43.25', '12980', '2010704614067', '2021年 1月', '右用', 'D', '無', '無'],
[24, '2006021868', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006021868', 'テーラーメイド', 'テーラーメイド SIM2 MAX US フェアウェイウッド VENTUS BLUE FW 5(VELOCOREなし) 【5W】', 'VENTUS BLUE FW 5(VELOCOREなし)', '5W', '18', 'R', '42.25', '11980', '2010510749625', '2021年 1月', '右用', 'D', '無', '無'],
[25, '2006107580', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006107580', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) アイアン MP1000', 'MP1000', '', '', 'R', '', '33980', '2010511022772', '2017年 12月', '右用', 'C', '5本:#6 #7 #8 #9 PW', '無'],
[26, '2005756966', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005756966', 'ダンロップ', 'ダンロップ XXIO(2020)ﾚｯﾄﾞ ゼクシオ イレブン(レッド) アイアン XXIO MP1100', 'XXIO MP1100', '', '', 'R', '', '33980', '2010510193022', '2019年 12月', '右用', 'CD', '5本:#6 #7 #8 #9 PW', '無'],
[27, '2006119145', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006119145', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) アイアン MP1000', 'MP1000', '', '', 'R', '', '35980', '2001804346095', '2017年 12月', '右用', 'CD', '6本:#6 #7 #8 #9 PW AW', '無'],
[28, '2006118378', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006118378', 'ダンロップ', 'ダンロップ XXIO(2022)ﾚｯﾄﾞ ゼクシオ(2022) レッド アイアン XXIO MP1200', 'XXIO MP1200', '', '', 'R', '', '45980', '2010511055084', '2021年 12月', '右用', 'CD', '5本:#6 #7 #8 #9 PW', '無'],
[29, '2006126482', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006126482', 'ダンロップ', 'ダンロップ XXIO(2016) ゼクシオ ナイン(2016) アイアン N.S.PRO 890GH DST for XXIO', 'N.S.PRO 890GH DST for XXIO', '', '', 'R', '', '20980', '2001004047129', '2015年 12月', '右用', 'CD', '5本:#6 #7 #8 #9 PW', '無'],
[30, '2005758220', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005758220', 'ダンロップ', 'ダンロップ XXIO(2012) ゼクシオ セブン(2012) アイアン MP700', 'MP700', '', '', 'R', '', '19980', '2001804169823', '2011年 12月', '右用', 'D', '5本:#6 #7 #8 #9 PW', '無'],
[31, '2006108136', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006108136', 'ダンロップ', 'ダンロップ XXIO(2016) ゼクシオ ナイン(2016) アイアン MP900', 'MP900', '', '', 'R', '', '18980', '2003702039109', '2015年 12月', '右用', 'D', '5本:#6 #7 #8 #9 PW', '無'],
[32, '2006130425', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006130425', 'ダンロップ', 'ダンロップ SRIXON Z585 スリクソン Z585 アイアン Miyazaki Mahana', 'Miyazaki Mahana', '', '', 'S', '', '43980', '2010511082400', '2018年 9月', '右用', 'CD', '6本:#5 #6 #7 #8 #9 PW', '無'],
[33, '2006118231', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006118231', 'ピン', 'ピン G425 アイアン N.S.PRO MODUS3 TOUR 120', 'N.S.PRO MODUS3 TOUR 120', '', '', 'S', '', '49980', '2010511050720', '2020年 10月', '右用', 'D', '6本:#5 #6 #7 #8 #9 W', '無'],
[34, '2005496700', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005496700', 'ピン', 'ピン G425 LST ドライバー PING TOUR 173-55', 'PING TOUR 173-55', '', '10.5', 'S', '45', '23783', '2010509423406', '2020年 9月', '右用', 'C', '無', 'やや汚れ'],
[35, '2005417334', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005417334', 'ピン', 'ピン G425 LST ドライバー Speeder 661 EVOLUTION VII', 'Speeder 661 EVOLUTION VII', '', '9', 'S', '45', '22933', '2010509165313', '2020年 9月', '右用', 'D', '無', '無'],
[36, '2006085360', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006085360', 'ピン', 'ピン G425 MAX ドライバー ALTA J CB SLATE', 'ALTA J CB SLATE', '', '9', 'SR', '45.75', '19980', '2001804320941', '2020年 9月', '右用', 'D', '無', '無'],
[37, '2006107531', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006107531', 'ピン', 'ピン G425 SFT ドライバー PING TOUR 173-65', 'PING TOUR 173-65', '', '10.5', 'S', '45.25', '21980', '2010704588504', '2020年 9月', '右用', 'D', '無', '無'],
[38, '2005451087', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005451087', 'ピン', 'ピン G425 MAX ドライバー ALTA J CB SLATE', 'ALTA J CB SLATE', '', '9', 'S', '45.75', '21233', '2010509284823', '2020年 9月', '右用', 'CD', '無', '無'],
[39, '2005489991', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005489991', 'ピン', 'ピン G425 LST ドライバー ALTA J CB SLATE', 'ALTA J CB SLATE', '', '10.5', 'X', '45.75', '21233', '2010509397936', '2020年 9月', '右用', 'CD', '無', '無'],
[40, '2006108271', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006108271', 'ピン', 'ピン G425 MAX ドライバー ALTA J CB SLATE', 'ALTA J CB SLATE', '', '9', 'R', '45.5', '19980', '2010511019406', '2020年 9月', '-', 'D', '無', '無'],
[41, '2006133674', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006133674', 'ピン', 'ピン G425 SFT ドライバー ALTA J CB RED', 'ALTA J CB RED', '', '10.5', 'SR', '45.75', '19980', '2010511089737', '2020年 9月', '右用', 'D', '無', '無'],
[42, '2005756967', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005756967', 'ダンロップ', 'ダンロップ XXIO(2022)ﾚｯﾄﾞ ゼクシオ(2022) レッド ドライバー XXIO MP1200', 'XXIO MP1200', '', '10.5', 'R', '45.75', '27980', '2010510193039', '2021年 12月', '右用', 'CD', '無', '有'],
[43, '2005875450', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005875450', 'ダンロップ', 'ダンロップ XXIO(2022)ﾚｯﾄﾞ ゼクシオ(2022) レッド ドライバー XXIO MP1200', 'XXIO MP1200', '', '10.5', 'R', '45.75', '26980', '2010510526936', '2021年 12月', '右用', 'CD', '無', '有'],
[44, '2005986304', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005986304', 'ダンロップ', 'ダンロップ XXIO(2022)ﾚｯﾄﾞ ゼクシオ(2022) レッド ドライバー XXIO MP1200', 'XXIO MP1200', '', '10.5', 'R', '45.75', '25980', '2010510628180', '2021年 12月', '右用', 'CD', '無', '無'],
[45, '2006104639', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006104639', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) ドライバー MP1000', 'MP1000', '', '10.5', 'SR', '45.75', '9980', '2010511009094', '2017年 12月', '右用', 'CD', '無', '無'],
[46, '2006105575', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006105575', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) ドライバー MP1000', 'MP1000', '', '10.5', 'SR', '45.75', '9980', '2003005463687', '2017年 12月', '右用', 'CD', '無', '無'],
[47, '2006102888', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006102888', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) ドライバー MP1000', 'MP1000', '', '10.5', 'R', '45.75', '8980', '2002403617869', '2017年 12月', '右用', 'D', '無', '無'],
[48, '2005395352', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005395352', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) ドライバー MP1000', 'MP1000', '', '9.5', 'S', '45.75', '8483', '2010509070860', '2017年 12月', '右用', 'CD', '無', '無'],
[49, '2006111364', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006111364', 'テーラーメイド', 'テーラーメイド M2(2017) ドライバー TM1-217', 'TM1-217', '', '10.5', 'R', '45.75', '15980', '2010704606277', '2017年 3月', '右用', 'CD', '無', '有'],
[50, '2006106428', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006106428', 'テーラーメイド', 'テーラーメイド M2(2017) ドライバー TM1-217', 'TM1-217', '', '9.5', 'S', '45.75', '14980', '2010511018348', '2017年 3月', '右用', 'CD', '無', '無'],
[51, '2006117000', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006117000', 'テーラーメイド', 'テーラーメイド M2(2017) ドライバー TENSEI RED TM50(2022)', 'TENSEI RED TM50(2022)', '', '9.5', 'SR', '45.75', '14980', '2003005472658', '2017年 3月', '右用', 'C', '無', '無'],
[52, '2006105301', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006105301', 'テーラーメイド', 'テーラーメイド M2(2017) ドライバー TM1-217', 'TM1-217', '', '9.5', 'S', '45.75', '13980', '2010511000749', '2017年 3月', '右用', 'CD', '無', '無'],
[53, '2006138388', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006138388', 'テーラーメイド', 'テーラーメイド STEALTH ステルス ドライバー Diamana Black TM60(2025)', 'Diamana Black TM60(2025)', '', '10.5', 'S', '45.5', '17980', '2010511099620', '2022年 2月', '右用', 'CD', '無', '無'],
[54, '2005401298', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005401298', 'テーラーメイド', 'テーラーメイド STEALTH PLUS ステルス PLUS ドライバー Diamana PD 60', 'Diamana PD 60', '', '10.5', 'S', '45.25', '17833', '2003800212213', '2022年 2月', '右用', 'CD', '無', '無'],
[55, '2006128902', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006128902', 'テーラーメイド', 'テーラーメイド SIM2 ドライバー TENSEI SILVER TM50(2021)', 'TENSEI SILVER TM50(2021)', '', '10.5', 'SR', '45.75', '21980', '2010704623984', '2021年 2月', '右用', 'CD', '無', '有'],
[56, '2006045577', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006045577', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックス ドライバー Diamana Black TM60(2025)', 'Diamana Black TM60(2025)', '', '9', 'S', '45.5', '24980', '2010510795813', '2021年 2月', '右用', 'C', '無', '有'],
[57, '2006062319', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006062319', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックス ドライバー Diamana Silver TM55(2025)', 'Diamana Silver TM55(2025)', '', '9', 'S', '45.5', '24980', '2010510865097', '2021年 2月', '右用', 'C', '無', '有'],
[58, '2006068604', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006068604', 'テーラーメイド', 'テーラーメイド SIM2 ドライバー TENSEI BLUE TM50(2021)', 'TENSEI BLUE TM50(2021)', '', '10.5', 'R', '45.75', '23980', '2010510891300', '2021年 2月', '右用', 'C', '無', '無'],
[59, '2006106633', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006106633', 'テーラーメイド', 'テーラーメイド SIM2 ドライバー カーボンシャフト', 'カーボンシャフト', '', '9', 'X', '45.25', '23980', '2001804336355', '2021年 2月', '右用', 'C', '無', '無'],
[60, '2006108001', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006108001', 'テーラーメイド', 'テーラーメイド SIM2 MAX-D SIM2 マックス-D ドライバー TENSEI BLUE TM50(2021)', 'TENSEI BLUE TM50(2021)', '', '10.5', 'R', '45.75', '22980', '2010511025353', '2021年 2月', '右用', 'CD', '無', '無'],
[61, '2005425722', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005425722', 'テーラーメイド', 'テーラーメイド SIM2 ドライバー Speeder 661 EVOLUTION V', 'Speeder 661 EVOLUTION V', '', '9', 'S', '45.25', '22933', '2010509190131', '2021年 2月', '右用', 'CD', '無', 'やや汚れ'],
[62, '2006114946', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006114946', 'テーラーメイド', 'テーラーメイド SIM2 ドライバー KURO KAGE BLUE 70', 'KURO KAGE BLUE 70', '', '9', 'S', '45.25', '21980', '2003005469801', '2021年 2月', '右用', 'C', '無', '有'],
[63, '2006119335', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006119335', 'テーラーメイド', 'テーラーメイド SIM2 MAX-D SIM2 マックス-D ドライバー TENSEI RED TM50(2022)', 'TENSEI RED TM50(2022)', '', '9', 'R', '45.75', '19980', '2010511053394', '2021年 2月', '右用', 'CD', '無', '無'],
[64, '2005417078', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005417078', 'テーラーメイド', 'テーラーメイド SIM2 MAX-D SIM2 マックス-D ドライバー TENSEI BLUE TM50(2021)', 'TENSEI BLUE TM50(2021)', '', '10.5', 'S', '45.75', '19533', '2010509165696', '2021年 2月', '右用', 'CD', '無', '無'],
[65, '2006125330', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006125330', 'テーラーメイド', 'テーラーメイド SIM2 MAX SIM2 マックス ドライバー TENSEI BLUE TM50(2021)', 'TENSEI BLUE TM50(2021)', '', '10.5', 'S', '45.75', '18980', '2010511055855', '2021年 2月', '右用', 'D', '無', '無'],
[66, '2006133959', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006133959', 'キャロウェイゴルフ', 'キャロウェイゴルフ ROGUE ST MAX FAST ローグ ST MAX FAST ドライバー ELDIO 40 for Callaway レディス', 'ELDIO 40 for Callaway', '', '12', 'L', '43.5', '19980', '2002403633890', '2022年 3月', '右用', 'C', '無', '有'],
[67, '2006069123', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006069123', 'テーラーメイド', 'テーラーメイド M6 ドライバー Tour AD XC-4 レディス', 'Tour AD XC-4', '', '12', 'R2', '44', '17980', '2010510888935', '2019年 2月', '右用', 'CD', '無', '無'],
[68, '2006112664', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006112664', 'テーラーメイド', 'テーラーメイド M6 ドライバー FUBUKI TM4 2019 レディス', 'FUBUKI TM4 2019', '', '12', 'A', '44', '14980', '2010511033495', '2019年 2月', '右用', 'CD', '無', '無'],
[69, '2006015579', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006015579', 'テーラーメイド', 'テーラーメイド SIM MAX SIM マックス ドライバー TENSEI BLUE TM40 レディス', 'TENSEI BLUE TM40', '', '12', 'L', '43.75', '12980', '2002403567065', '2020年 2月', '右用', 'D', '無', '無'],
[70, '2006108384', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006108384', 'キャロウェイゴルフ', 'キャロウェイゴルフ MAVRIK MAX LITE マーベリック マックス ライト ドライバー Diamana 40 for Callaway レディス', 'Diamana 40 for Callaway', '', '11.5', 'A', '44.25', '12980', '2010511018317', '2020年 4月', '右用', 'D', '無', '無'],
[71, '2006130750', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006130750', 'ミズノ', 'ミズノ ZEPHYR ZL-02 ゼファー ZL-02 ドライバー ZEPHYR レディス', 'ZEPHYR', '', '13.5', 'L', '43.25', '5980', '2001804350764', '2013年 4月', '右用', 'D', '無', '無'],
[72, '2006132283', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006132283', 'ブリヂストン', 'ブリヂストン ViQ CL(2012) ドライバー TOURSTAGE VT-401W レディス', 'TOURSTAGE VT-401W', '', '11', 'R', '44.5', '5980', '2003702058629', '2011年 11月', '右用', 'D', '無', '無'],
[73, '2006113174', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006113174', 'ダンロップ', 'ダンロップ XXIO(2020)ﾎﾞﾙﾄﾞｰ ゼクシオ ドライバー(ボルドー) ドライバー XXIO MP1100L レディス', 'XXIO MP1100L', '', '12.5', 'A', '44', '19980', '2010511031002', '2019年 12月', '右用', 'CD', '無', '無'],
[74, '2005833153', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005833153', 'ウイルソン', 'ウイルソン HARMONIZED M2 HOPE パター スチールシャフト レディス 【33】', '', '', '', '', '33', '6980', '2001003927408', '2012年 1月', '右用', 'B', '無', '有'],
[75, '2006085723', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006085723', 'オデッセイ', 'オデッセイ TEN TRIPLE TRACK TEN トリプルトラック パター カーボンスチール複合シャフト レディス 【32】', '', '', '', '', '32', '10980', '2010510950526', '2021年 9月', '右用', 'D', '無', '有'],
[76, '2006093507', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006093507', 'オデッセイ', 'オデッセイ STROKE LAB(2019) SEVEN LDY ストロークラボ 19 SEVEN LDY パター カーボンスチール複合シャフト レディス 【32】', '', '', '', '', '32', '8980', '2010510976984', '2019年 2月', '右用', 'D', '無', 'やや汚れ'],
[77, '2006112841', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006112841', 'オデッセイ', 'オデッセイ STROKE LAB(2019) SEVEN LDY ストロークラボ 19 SEVEN LDY パター カーボンスチール複合シャフト レディス 【32】', '', '', '', '', '32', '8980', '2010511033419', '2019年 2月', '右用', 'D', '無', '有'],
[78, '2006129102', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006129102', 'オデッセイ', 'オデッセイ STROKE LAB(2019) ONE ストロークラボ 19 ONE パター カーボンスチール複合シャフト レディス 【32】', '', '', '', '', '32', '8980', '2010704624424', '2019年 2月', '右用', 'D', '無', '無'],
[79, '2006108286', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006108286', 'クリーブランド', 'クリーブランド RTZ TOUR SATIN RTZ ツアーサテン ウェッジ N.S.PRO 950GH neo レフティ 【56-10】', 'N.S.PRO 950GH neo', 'SW', '56-10', '判別不能', '', '10980', '2010511019017', '2025年 2月', '左用', 'D', '無', '無'],
[80, '2005975693', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005975693', 'テーラーメイド', 'テーラーメイド MILLED GRIND4 ミルドグラインド4 ウェッジ N.S.PRO MODUS3 TOUR 105 レフティ 【50-09】', 'N.S.PRO MODUS3 TOUR 105', 'AW', '50-09', 'S', '', '9980', '2010510593532', '2023年 9月', '左用', 'C', '無', '無'],
[81, '2005975706', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005975706', 'テーラーメイド', 'テーラーメイド MILLED GRIND4 ミルドグラインド4 ウェッジ N.S.PRO MODUS3 TOUR 105 レフティ 【54-11】', 'N.S.PRO MODUS3 TOUR 105', 'AW', '54-11', 'S', '', '9980', '2010510593549', '2023年 9月', '左用', 'C', '無', '無'],
[82, '2005973667', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005973667', 'テーラーメイド', 'テーラーメイド MILLED GRIND4 ミルドグラインド4 ウェッジ N.S.PRO MODUS3 TOUR 105 レフティ 【52-09】', 'N.S.PRO MODUS3 TOUR 105', 'AW', '52-09', 'S', '', '8980', '2010510581140', '2023年 9月', '左用', 'CD', '無', '無'],
[83, '2006077569', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006077569', 'クリーブランド', 'クリーブランド RTX4 ツアーサテン仕上げ ウェッジ Dynamic Gold レフティ 【56-10】', 'Dynamic Gold', 'SW', '56-10', 'S200', '', '5980', '2001004013049', '2018年 9月', '左用', 'D', '無', '無'],
[84, '2006126495', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006126495', 'ピン', 'ピン GLIDE 3.0 WS ウェッジ N.S.PRO 950GH neo レフティ 【56-14】', 'N.S.PRO 950GH neo', 'SW', '56-14', 'S', '', '5980', '2010511067087', '2019年 9月', '左用', 'CD', '無', '無'],
[85, '2006008447', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006008447', 'タイトリスト', 'タイトリスト Vokey SM9 TOUR CHROME ボーケイ SM9 TOUR CHROME ウェッジ Aerotech SteelFiber fc70 レフティ 【56-12】', 'Aerotech SteelFiber fc70', 'SW', '56-12', 'F2', '', '13980', '2010510699593', '2022年 3月', '左用', 'C', '無', '無'],
[86, '2006126485', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006126485', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ BV105 レフティ 【56-14】', 'BV105', 'SW', '56-14', '設定無', '', '13980', '2010511063812', '2024年 3月', '左用', 'CD', '無', '無'],
[87, '2006111469', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006111469', 'タイトリスト', 'タイトリスト Vokey SM9 TOUR CHROME ボーケイ SM9 TOUR CHROME ウェッジ N.S.PRO 950GH neo レフティ 【48-10】', 'N.S.PRO 950GH neo', 'PW', '48-10', 'S', '', '12980', '2010704605843', '2022年 3月', '左用', 'CD', '無', '無'],
[88, '2006086902', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006086902', 'タイトリスト', 'タイトリスト Vokey SM9 TOUR CHROME ボーケイ SM9 TOUR CHROME ウェッジ N.S.PRO MODUS3 WEDGE 115 レフティ 【60-08】', 'N.S.PRO MODUS3 WEDGE 115', 'LW', '60-08', 'WEDGE', '', '11980', '2010510955507', '2022年 3月', '左用', 'CD', '無', '無'],
[89, '2006063947', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006063947', 'タイトリスト', 'タイトリスト Vokey SM9 TOUR CHROME ボーケイ SM9 TOUR CHROME ウェッジ スチールシャフト レフティ 【60-04】', 'スチールシャフト', 'LW', '60-04', '判別不能', '', '9980', '2010510869408', '2022年 3月', '左用', 'D', '無', '無'],
[90, '2006111333', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006111333', 'タイトリスト', 'タイトリスト Vokey SM8 TOUR CHROME ボーケイ SM8 ツアークローム ウェッジ N.S.PRO 950GH neo レフティ 【56-14】', 'N.S.PRO 950GH neo', 'SW', '56-14', '判別不能', '', '8980', '2010704605836', '2020年 3月', '左用', 'D', '無', '無'],
[91, '2006074216', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006074216', 'タイトリスト', 'タイトリスト Vokey SM10 JET BLACK ボーケイ SM10 ジェットブラック ウェッジ N.S.PRO 950GH neo 【56-10】', 'N.S.PRO 950GH neo', 'SW', '56-10', 'S', '', '12980', '2010510913132', '2024年 3月', '右用', 'D', '無', '無'],
[92, '2006113115', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006113115', 'タイトリスト', 'タイトリスト Vokey SM10 JET BLACK ボーケイ SM10 ジェットブラック ウェッジ Dynamic Gold 【60-12】', 'Dynamic Gold', 'LW', '60-12', 'WEDGE', '', '12980', '2010511039916', '2024年 3月', '右用', 'D', '無', '無'],
[93, '2006113138', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006113138', 'タイトリスト', 'タイトリスト Vokey SM10 JET BLACK ボーケイ SM10 ジェットブラック ウェッジ Dynamic Gold 【56-14】', 'Dynamic Gold', 'SW', '56-14', 'WEDGE', '', '12980', '2010511039909', '2024年 3月', '右用', 'D', '無', '無'],
[94, '2005691091', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005691091', 'タイトリスト', 'タイトリスト Vokey SM10 JET BLACK ボーケイ SM10 ジェットブラック ウェッジ スチールシャフト 【52-12】', 'スチールシャフト', 'AW', '52-12', '判別不能', '', '10980', '2010510085693', '2024年 3月', '右用', 'D', '無', '無'],
[95, '2006083239', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006083239', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ KBS TOUR LITE 【50-12】', 'KBS TOUR LITE', 'AW', '50-12', 'X相当', '', '13980', '2010510936018', '2024年 3月', '右用', 'C', '無', '無'],
[96, '2006112596', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006112596', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ BV105 【52-08】', 'BV105', 'AW', '52-08', '設定無', '', '13980', '2010511034140', '2024年 3月', '右用', 'CD', '無', '無'],
[97, '2006118919', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006118919', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ N.S.PRO 950GH neo 【56-14】', 'N.S.PRO 950GH neo', 'SW', '56-14', 'S', '', '12980', '2010511057989', '2024年 3月', '右用', 'CD', '無', '無'],
[98, '2006107634', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006107634', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold 【56-12】', 'Dynamic Gold', 'SW', '56-12', 'WEDGE', '', '12980', '2010704602514', '2024年 3月', '右用', 'CD', '無', '無'],
[99, '2006064282', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006064282', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ MCI MILD 85 SILVER 【60-08】', 'MCI MILD 85 SILVER', 'LW', '60-08', 'MILD', '', '11980', '2010510872729', '2024年 3月', '右用', 'CD', '無', '無'],
[100, '2005995011', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005995011', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold 【56-10】', 'Dynamic Gold', 'SW', '56-10', 'WEDGE', '', '10980', '2010510652024', '2024年 3月', '-', 'D', '無', '無'],
[101, '2006005325', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006005325', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold 【56-14】', 'Dynamic Gold', 'SW', '56-14', 'WEDGE', '', '10980', '2010510693218', '2024年 3月', '右用', 'D', '無', '無'],
[102, '2006099038', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006099038', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold 【60-12】', 'Dynamic Gold', 'LW', '60-12', 'WEDGE', '', '10980', '2010510989731', '2024年 3月', '右用', 'D', '無', '無'],
[103, '2006107419', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006107419', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold HT 【58-08】', 'Dynamic Gold HT', 'SW', '58-08', 'WEDGE', '', '10980', '2010704604204', '2024年 3月', '右用', 'D', '無', '無'],
[104, '2006107657', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006107657', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold 【60-12】', 'Dynamic Gold', 'LW', '60-12', 'WEDGE', '', '10980', '2010704602521', '2024年 3月', '右用', 'D', '無', '無'],
[105, '2006116281', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006116281', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ BV105 【56-14】', 'BV105', 'SW', '56-14', '設定無', '', '10980', '2010704614517', '2024年 3月', '右用', 'D', '無', '無'],
[106, '2006045518', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006045518', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ Dynamic Gold 【56-12】', 'Dynamic Gold', 'SW', '56-12', 'WEDGE', '', '9980', '2010510793970', '2024年 3月', '右用', 'D', '無', '無'],
[107, '2006105187', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006105187', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ MCI MILD 85 SILVER 【60-12】', 'MCI MILD 85 SILVER', 'LW', '60-12', 'MILD', '', '9980', '2010511006741', '2024年 3月', '右用', 'D', '無', '無'],
[108, '2006116282', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006116282', 'タイトリスト', 'タイトリスト Vokey SM10 TOUR CHROME ボーケイ SM10 ツアークローム ウェッジ BV105 【60-14】', 'BV105', 'LW', '60-14', '設定無', '', '10980', '2010704614524', '2024年 3月', '右用', 'D', '無', '無'],
[109, '2006116366', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006116366', 'タイトリスト', 'タイトリスト Vokey SM10 JET BLACK ボーケイ SM10 ジェットブラック ウェッジ N.S.PRO 950GH neo 【48-10】', 'N.S.PRO 950GH neo', 'PW', '48-10', 'S', '', '14980', '2010704614128', '2024年 3月', '右用', 'CD', '無', '無'],
[110, '2006114661', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006114661', 'フォーティーン', 'フォーティーン FH Forged V1 ウェッジ スチールシャフト 【52-10】', 'スチールシャフト', 'AW', '52-10', '判別不能', '', '4980', '2003005468781', '2018年 2月', '右用', 'CD', '無', '無'],
[111, '2006114215', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006114215', 'フォーティーン', 'フォーティーン FH Forged V1 ウェッジ FT61w 【44】', 'FT61w', 'PW', '44', 'WEDGE', '', '4980', '2003005468279', '2018年 2月', '右用', 'CD', '無', '無'],
[112, '2006114196', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006114196', 'テーラーメイド', 'テーラーメイド MILLED GRIND HI-TOE(2021) ミルドグラインド HI-TOE(2021) ウェッジ Dynamic Gold 【52-09】', 'Dynamic Gold', 'AW', '52-09', 'S200', '', '4980', '', '', '', '', '', ''],
[113, '2006114974', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006114974', 'ミズノ', 'ミズノ MP G4 ウェッジ N.S.PRO 950GH 【50-06】', 'N.S.PRO 950GH', 'AW', '50-06', 'S', '', '4980', '2001804342875', '2012年 10月', '右用', 'CD', '無', '無'],
[114, '2006117067', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006117067', 'タイトリスト', 'タイトリスト Vokey SM6 ﾂｱｰｸﾛｰﾑ M GRIND ボーケイ SM6 ツアークローム M GRIND ウェッジ スチールシャフト 【56-08】', 'スチールシャフト', 'SW', '56-08', '判別不能', '', '4980', '2010511039091', '2016年 3月', '右用', 'D', '無', '無'],
[115, '2006117097', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006117097', 'タイトリスト', 'タイトリスト Vokey SM6 ﾂｱｰｸﾛｰﾑ F GRIND ボーケイ SM6 ツアークローム F GRIND ウェッジ スチールシャフト 【50-12】', 'スチールシャフト', 'AW', '50-12', '判別不能', '', '4980', '2010511039084', '2016年 3月', '右用', 'D', '無', '無'],
[116, '2006118060', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006118060', 'クリーブランド', 'クリーブランド RTX4 FOＲGＥＤ RTX4 FORGED ウェッジ Dynamic Gold 【56-11】', 'Dynamic Gold', 'SW', '56-11', 'S200', '', '4980', '2010511054933', '2019年 3月', '右用', 'D', '無', '無'],
[117, '2006118853', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006118853', 'テーラーメイド', 'テーラーメイド MILLED GRIND3 CHROME ミルドグラインド3 クローム ウェッジ Dynamic Gold HT 【60-12】', 'Dynamic Gold HT', 'LW', '60-12', 'S200', '', '4980', '2010511058375', '2021年 9月', '右用', 'D', '無', '無'],
[118, '2006127210', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006127210', 'ミズノ', 'ミズノ T22 DENIM COPPER ウェッジ Dynamic Gold EX TOUR ISSUE 【50-07】', 'Dynamic Gold EX TOUR ISSUE', 'AW', '50-07', 'X100', '', '4980', '2010511067131', '2021年 10月', '右用', 'D', '無', '無'],
[119, '2005396679', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005396679', '本間ゴルフ', '本間ゴルフ TOUR WORLD TW-W(2018) T//WORLD TW-W ウェッジ スチールシャフト 【52-09】', 'スチールシャフト', 'AW', '52-09', '判別不能', '', '4784', '2001803906771', '2018年 11月', '右用', 'D', '無', '無'],
[120, '2005423416', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005423416', 'ミズノ', 'ミズノ T7 ウェッジ Dynamic Gold 95 【50-07】', 'Dynamic Gold 95', 'AW', '50-07', 'S200', '', '4784', '2010509183072', '2016年 9月', '右用', 'CD', '無', '無'],
[121, '2005446320', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005446320', 'クリーブランド', 'クリーブランド 588 RTX 2.0 BLACK SATIN ウェッジ スチールシャフト 【52-10】', 'スチールシャフト', 'AW', '52-10', '判別不能', '', '4784', '2003005021948', '2014年 10月', '右用', 'CD', '無', '無'],
[122, '2005523611', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005523611', 'キャロウェイゴルフ', 'キャロウェイゴルフ MD3 MILLED ウェッジ スチールシャフト 【56-12】', 'スチールシャフト', 'SW', '56-12', '判別不能', '', '3984', '2001804012372', '2015年 9月', '右用', 'D', '無', '無'],
[123, '2005751695', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005751695', 'クリーブランド', 'クリーブランド RTX F-FORGED RTX F-FORGED ウェッジ N.S.PRO 850GH 【56-14】', 'N.S.PRO 850GH', 'SW', '56-14', 'WEDGE', '', '3980', '2003701832343', '2016年 4月', '右用', 'DE', '無', '無'],
[124, '2006034245', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006034245', 'ミズノ', 'ミズノ T20 BL T20 ブルーIP仕上げ ウェッジ スチールシャフト 【52-09】', 'スチールシャフト', 'AW', '52-09', '判別不能', '', '3980', '2010510773910', '2019年 9月', '右用', 'D', '無', '無'],
[125, '2006056153', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006056153', 'クリーブランド', 'クリーブランド RTX F-FORGED II RTX F-FORGED II ウェッジ スチールシャフト 【52-12】', 'スチールシャフト', 'AW', '52-12', '判別不能', '', '3980', '2003701986589', '2018年 3月', '右用', 'DE', '無', '無'],
[126, '2006077722', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006077722', 'クリーブランド', 'クリーブランド RTX4 BK RTX4 ブラックサテン仕上げ ウェッジ スチールシャフト 【56-10】', 'スチールシャフト', 'SW', '56-10', '判別不能', '', '3980', '2003005440923', '2018年 9月', '右用', 'DE', '無', '無'],
[127, '2006078638', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006078638', 'テーラーメイド', 'テーラーメイド MILLED GRIND HI-TOE3 ミルドグラインド HI-TOE3 ウェッジ KBS HI-REV 2.0 【58-10】', 'KBS HI-REV 2.0', 'SW', '58-10', '判別不能', '', '3980', '2002403604241', '2022年 9月', '右用', 'DE', '無', '無'],
[128, '2005428823', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005428823', 'キャロウェイゴルフ', 'キャロウェイゴルフ MACK DADDY FORGED BK ウェッジ スチールシャフト 【58-08】', 'スチールシャフト', 'SW', '58-08', '判別不能', '', '3735', '2003701599819', '2016年 9月', '右用', 'D', '無', '無'],
[129, '2006087246', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006087246', 'フォーティーン', 'フォーティーン MT-28 J.SPEC-II ウェッジ スチールシャフト 【50-05】', 'スチールシャフト', 'AW', '50-05', '判別不能', '', '2980', '2001804322952', '2009年 1月', '右用', 'D', '無', '無'],
[130, '2005822740', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005822740', 'ピン', 'ピン VAULT2.0 PIPER ｶｯﾊﾟｰ ヴォルト2.0 パイパー カッパー パター スチールシャフト レフティ 【33】', '', '', '', '', '33', '13980', '2002403511297', '2018年 3月', '左用', 'C', '無', '無'],
[131, '2005983132', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005983132', 'オデッセイ', 'オデッセイ ELEVEN TOUR LINED DB パター カーボンスチール複合シャフト レフティ 【34】', '', '', '', '', '34', '14980', '2010602156867', '2022年 1月', '左用', 'BC', '無', 'やや汚れ'],
[132, '2006126481', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006126481', 'オデッセイ', 'オデッセイ WHITE HOT OG #1 SLｼｬﾌﾄ装着 ホワイトホット オージー #1 SLシャフト装着 パター カーボンスチール複合シャフト レフティ 【34】', '', '', '', '', '34', '12980', '2010511067094', '2021年 4月', '左用', 'C', '無', '有'],
[133, '2006116315', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006116315', 'テーラーメイド', 'テーラーメイド TP ﾊｲﾄﾞﾛﾌﾞﾗｽﾄ JUNO TB1 TP コレクション ハイドロブラスト JUNO TB1 パター スチールシャフト レフティ 【33】', '', '', '', '', '33', '10980', '2010704614104', '2021年 6月', '左用', 'CD', '無', '有'],
[134, '2005982937', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005982937', 'オデッセイ', 'オデッセイ ELEVEN TOUR LINED S パター カーボンスチール複合シャフト レフティ 【34】', '', '', '', '', '34', '12980', '2010602156720', '2022年 1月', '左用', 'BC', '無', '有'],
[135, '2006141499', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006141499', 'スコッティキャメロン', 'スコッティキャメロン PHANTOM X 7.5 19 ファントム X 7.5 パター スチールシャフト レフティ 【34】', '', '', '', '', '34', '32980', '2010511100838', '2019年 5月', '左用', 'B', '無', '有'],
[136, '2005982734', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005982734', 'オデッセイ', 'オデッセイ MICROHINGE #7 S パター スチールシャフト 【34】', '', '', '', '', '34', '13980', '2010602164497', '2024年 11月', '左用', 'BC', '無', '無'],
[137, '2006100616', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006100616', 'ピン', 'ピン VAULT2.0 PIPER ﾌﾟﾗﾁﾅﾑ ヴォルト2.0 パイパー プラチナム パター スチールシャフト レフティ 【34】', '', '', '', '', '34', '14980', '2010510998399', '2018年 3月', '左用', 'C', '無', '有'],
[138, '2005981767', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005981767', 'テーラーメイド', 'テーラーメイド SPIDER EX PL/WH ﾌﾛｰﾈｯｸ スパイダー EX プラチナム／ホワイト フロー パター スチールシャフト 【33】', '', '', '', '', '33', '12980', '2010510614732', '2021年 3月', '右用', 'D', '無', '有'],
[139, '2006112868', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006112868', 'テーラーメイド', 'テーラーメイド SPIDER EX PL/WH ｽﾓｰﾙｽﾗﾝﾄ スパイダー EX プラチナム／ホワイト スモールスラント パター スチールシャフト 【34】', '', '', '', '', '34', '11980', '2010511039152', '2021年 3月', '右用', 'D', '無', '無'],
[140, '2006100010', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006100010', 'テーラーメイド', 'テーラーメイド SPIDER FCG BKWH SMALLSLANT スパイダー FCG ブラック／ホワイト スモールスラント パター スチールシャフト 【34】', '', '', '', '', '34', '7980', '2010510998061', '2020年 9月', '右用', 'D', '無', '有'],
[141, '2006052448', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006052448', 'オデッセイ', 'オデッセイ DFX 2-BALL(2021) DFX 2-BALL パター パター スチールシャフト 【34】', '', '', '', '', '34', '8980', '2003701982574', '2021年 6月', '右用', 'D', '無', '無'],
[142, '2006113035', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006113035', 'オデッセイ', 'オデッセイ O WORKS V-LINE FANG CH パター スチールシャフト 【33】', '', '', '', '', '33', '8980', '2010511034768', '2017年 2月', '右用', 'CD', '無', '無'],
[143, '2006119131', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006119131', 'オデッセイ', 'オデッセイ WHITE HOT OG BIG T パター スチールシャフト 【34】', '', '', '', '', '34', '8980', '2010511046846', '2022年 1月', '右用', 'C', '無', '無'],
[144, '2006119193', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006119193', 'オデッセイ', 'オデッセイ O WORKS BLACK 2BALL FANG S オー・ワークス 17 ブラック2-ボール ファング S パター スチールシャフト 【34】', '', '', '', '', '34', '8980', '2010511053202', '2018年 3月', '右用', 'C', '無', '無'],
[145, '2005564389', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005564389', 'オデッセイ', 'オデッセイ WHITE HOT OG #2M パター スチールシャフト 【33】', '', '', '', '', '33', '7980', '2010509630590', '2022年 1月', '右用', 'CD', '無', '無'],
[146, '2005611856', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005611856', 'オデッセイ', 'オデッセイ DFX DOUBLE WIDE(2021) DFX DOUBLE WIDE パター パター スチールシャフト 【34】', '', '', '', '', '34', '7980', '2010509798665', '2021年 6月', '右用', 'CD', '無', '無'],
[147, '2006131472', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006131472', 'オデッセイ', 'オデッセイ O WORKS TOUR SV R-LINE S オー・ワークス TOUR シルバー R-LINE S パター スチールシャフト 【34】', '', '', '', '', '34', '7980', '2002403631902', '2018年 5月', '右用', 'CD', '無', '無'],
[148, '2005989020', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005989020', 'オデッセイ', 'オデッセイ WHITE HOT RX #1 パター スチールシャフト 【34】', '', '', '', '', '34', '6980', '2010510644326', '2015年 12月', '右用', 'D', '無', '有'],
[149, '2006111722', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006111722', 'オデッセイ', 'オデッセイ WHITE HOT PRO 2BALL BLADE パター スチールシャフト 【34】', '', '', '', '', '34', '5980', '2010511029719', '2013年 3月', '右用', 'CD', '無', '無'],
[150, '2006100905', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006100905', 'オデッセイ', 'オデッセイ WHITE STEEL 2BALL パター スチールシャフト 【35】', '', '', '', '', '35', '4980', '2001804330667', '2004年 9月', '右用', 'D', '無', '無'],
[151, '2006055626', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006055626', 'プロギア', 'プロギア SUPER egg(2022) 高反発ﾓﾃﾞﾙ アイアン（単品） SUPER egg アイアン専用シャフト レディス 【#7】', 'SUPER egg アイアン専用シャフト', '#7', '', 'M30', '37', '6980', '2001003995391', '2022年 4月', '右用', 'C', '無', '無'],
[152, '2005784291', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2005784291', 'その他メーカー', 'その他メーカー その他 単品アイアン ソノ他 単品アイアン アイアン（単品） カーボンシャフト レディス 【#7】', 'カーボンシャフト', '#7', '', 'L', '35.5', '3980', '2001003901217', '-', '右用', 'CD', '無', '無'],
[153, '2006090017', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006090017', 'コブラ', 'コブラ LTDX LTDx アイアン Speeder NX for Cobra レディス', 'Speeder NX for Cobra', '', '', 'A', '', '45980', '2010510962802', '2022年 5月', '右用', 'CD', '7本:#6 #7 #8 #9 PW G SW', '無'],
[154, '2006127302', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006127302', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) アイアン MP1000L レディス', 'MP1000L', '', '', 'L', '', '40980', '2010511070476', '2017年 12月', '右用', 'C', '6本:#7 #8 #9 PW AW SW', '無'],
[155, '2006115071', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006115071', 'ヨネックス', 'ヨネックス Fiore(2016) フィオーレ(2016) アイアン FR500 レディス', 'FR500', '', '', 'L', '', '19980', '2001804343254', '2016年 2月', '右用', 'CD', '5本:#7 #8 #9 PW SW', '無'],
[156, '2006130769', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006130769', 'ミズノ', 'ミズノ ZEPHYR ZL-02 ゼファー ZL-02 アイアン ZEPHYR レディス', 'ZEPHYR', '', '', 'L', '', '9980', '2001804350832', '2013年 4月', '右用', 'D', '4本:#7 #9 PW SW', '無'],
[157, '2006020381', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006020381', 'ダンロップ', 'ダンロップ XXIO(2022)ﾈｲﾋﾞｰ ゼクシオ(2022) ネイビー アイアン N.S.PRO 850GH DST for XXIO レフティ', 'N.S.PRO 850GH DST for XXIO', '', '', 'R', '', '44980', '2010510742633', '2021年 12月', '左用', 'C', '5本:#6 #7 #8 #9 PW', '無'],
[158, '2006028484', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006028484', 'ピン', 'ピン i500 アイアン N.S.PRO 850GH レフティ', 'N.S.PRO 850GH', '', '', 'R', '', '44980', '2010510752250', '2018年 10月', '左用', 'CD', '6本:#6 #7 #8 #9 W U', '無'],
[159, '2006099159', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006099159', 'ダンロップ', 'ダンロップ XXIO(2018) ゼクシオ(2018) アイアン MP1000 レフティ', 'MP1000', '', '', 'R', '', '30980', '2010510985566', '2017年 12月', '左用', 'CD', '5本:#6 #7 #8 #9 PW', '無'],
[160, '2006113866', 'https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO=2006113866', 'ダンロップ', 'ダンロップ XXIO(2016) ゼクシオ ナイン(2016) アイアン N.S.PRO 890GH DST for XXIO レフティ', 'N.S.PRO 890GH DST for XXIO', '', '', '判別不能', '', '27980', '2010511032382', '2016年 1月', '左用', 'D', '7本:#4 #5 #6 #7 #8 #9 PW', '無'],
]


COLUMNS = [
    'No.', 'Goods No', 'Product URL', 'Brand', 'Product Name',
    'Shaft', 'Number', 'Loft', 'Flex', 'Length', 'Price (JPY)',
    'Mgmt Code', 'Sale Start Date', 'Hand', 'Rank', 'Set Contents', 'Head Cover'
]

def save_raw_excel(output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'GDO_Raw_20260418'

    # 헤더 스타일
    header_fill = PatternFill('solid', fgColor='2E4057')
    header_font = Font(bold=True, color='FFFFFF', size=10)
    for col_idx, col_name in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # 데이터 입력
    for row_idx, row in enumerate(RAW_DATA, 2):
        translated = list(row)
        # col 3(idx): Brand → JP_BRAND_MAP 기반 영문 브랜드명
        brand_en = get_brand(row[4])
        translated[3] = brand_en if brand_en else row[3]
        # col 4: Product Name → 영어 번역
        translated[4] = translate_name(row[4])
        # col 12: Sale Start Date → "Jan 2022" 형식
        translated[12] = translate_reg_date(row[12])
        # col 13: Hand → Right-handed / Left-handed
        translated[13] = LEFT_RIGHT_TRANS.get(str(row[13]), row[13])
        # col 15: Set Contents → "5pcs: #6 #7 ..." 형식
        translated[15] = translate_set_contents(str(row[15]))
        # col 16: Head Cover → Yes / No
        translated[16] = YN_TRANS.get(str(row[16]), row[16])

        for col_idx, val in enumerate(translated, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.alignment = Alignment(vertical='center', wrap_text=False)

    # 열 너비 자동 조정
    col_widths = [5, 14, 60, 20, 70, 30, 8, 10, 8, 8, 12, 16, 14, 10, 8, 25, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 20
    wb.save(output_path)
    print(f"저장 완료: {output_path}  ({len(RAW_DATA)}건)")

if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else '../excel-results/GDO_Raw_20260418.xlsx'
    save_raw_excel(out)
