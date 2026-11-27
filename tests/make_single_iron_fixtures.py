# -*- coding: utf-8 -*-
"""
단품 아이언(Single Iron) 회귀테스트 fixture 생성 스크립트 (2026-11-27)

실제 수집 데이터에 단품 아이언이 0건이라 합성 fixture로 커버한다.
커버 범위: #4~#9, 전각 번호, PW/AW/SW/GW/LW, #10/#11, 유틸리티 아이언,
Lefty, Women, flex 미상, 그리고 **세트가 단품으로 오분류되지 않는지** 확인용 세트 행.

실행: python tests/make_single_iron_fixtures.py
"""
import os
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(ROOT, 'tests', 'fixtures')


def save(wb, name):
    os.makedirs(FIX, exist_ok=True)
    path = os.path.join(FIX, name)
    wb.save(path)
    print('  생성:', name)


# ============================================================
# GDO — 수집 원본(GDO_Raw) 포맷
# ============================================================
def make_gdo():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'GDO_SingleIron'
    ws.append(['No.', 'Mgmt Code', 'Product URL', 'Brand', 'Product Name',
               'Shaft', 'Number', 'Loft', 'Flex', 'Length', 'Price (JPY)',
               'Goods No', 'Sale Start Date', 'Hand', 'Rank', 'Set Contents',
               'Head Cover'])

    def row(n, brand, name, shaft, num, loft, flex, hand='右用', setc='無'):
        return [n, f'M{n:02d}', '', brand, name, shaft, num, loft, flex, '',
                10000 + n * 100, f'G{n:02d}', '', hand, 'A', setc, '無']

    rows = [
        # 단품 아이언 #4~#9
        row(1,  'テーラーメイド', 'テーラーメイド P790 アイアン', 'Dynamic Gold', '4', 22.0, 'S'),
        row(2,  'テーラーメイド', 'テーラーメイド P790 アイアン', 'Dynamic Gold', '5', 25.0, 'S'),
        row(3,  'ミズノ',       'ミズノ JPX921 アイアン', 'N.S.PRO 950GH', '6', 27.0, 'R'),
        row(4,  'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', '7', 30.0, 'S'),
        row(5,  'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', '8', 33.0, 'S'),
        row(6,  'キャロウェイ',   'キャロウェイ APEX PRO アイアン', 'Dynamic Gold', '9', 37.0, 'X'),
        # 전각 / 'I' 접미 번호 표기
        row(7,  'テーラーメイド', 'TaylorMade P790 Iron', 'Dynamic Gold', '７Ｉ', 34.0, 'S', setc='No'),
        row(8,  'テーラーメイド', 'TaylorMade P790 Iron', 'Dynamic Gold', '#6', 28.0, 'S', setc='No'),
        # 웨지로 보낼 번호
        row(9,  'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'PW', 46.0, 'S'),
        row(10, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'AW', 50.0, 'S'),
        row(11, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'SW', 56.0, 'S'),
        row(12, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'GW', 52.0, 'S'),
        row(13, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'LW', 60.0, 'S'),
        # 단독 문자 표기
        row(14, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'P', 46.0, 'S'),
        row(15, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', 'A', 50.0, 'S'),
        # 번호식 웨지 (#10=PW, #11=AW)
        row(16, '本間ゴルフ', '本間ゴルフ TW747P アイアン', 'VIZARD', '10', 46.0, 'S'),
        row(17, '本間ゴルフ', '本間ゴルフ TW747P アイアン', 'VIZARD', '11', 50.0, 'S'),
        # 유틸리티 아이언 → Single Iron (Hybrid 아님)
        row(18, 'テーラーメイド', 'テーラーメイド P790 ユーティリティアイアン', 'Dynamic Gold', '3', 20.0, 'S'),
        row(19, 'テーラーメイド', 'TaylorMade UDI Driving Iron', 'Dynamic Gold', '2', 18.0, 'X'),
        # Lefty / Women / flex 미상
        row(20, 'テーラーメイド', 'テーラーメイド レフティ M2 アイアン', 'N.S.PRO 950GH', '7', 30.0, 'S', hand='左用'),
        row(21, 'テーラーメイド', 'テーラーメイド M2 アイアン レディス', 'Graphite', '7', 31.0, 'L'),
        row(22, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', '7', 30.0, '判別不能'),
        # 세트 — 단품으로 오분류되지 않아야 함
        row(23, 'テーラーメイド', 'テーラーメイド M2 アイアン', 'N.S.PRO 950GH', '', '', 'S',
            setc='6本:#5 #6 #7 #8 #9 PW'),
        row(24, 'ミズノ', 'ミズノ JPX921 アイアンセット', 'N.S.PRO 950GH', '', '', 'R',
            setc='7本:#4 #5 #6 #7 #8 #9 PW'),
        # 순수 유틸리티 — Hybrid 유지
        row(25, 'テーラーメイド', 'テーラーメイド SIM2 ユーティリティ', 'TENSEI', 'U4', 22.0, 'S'),
        # 기존 웨지 경로 — 영향 없어야 함
        row(26, 'テーラーメイド', 'テーラーメイド MG3 ウェッジ', 'Dynamic Gold', 'SW', 56.0, 'WEDGE'),
    ]
    for r in rows:
        ws.append(r)
    save(wb, 'GDO_SingleIron_20261127.xlsx')


# ============================================================
# GPR — GolfPartner 즐겨찾기 포맷
# ============================================================
def make_gpr():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'GPR_SingleIron'
    ws.append(['No.', 'Product Name (English)', 'Product Name (Japanese)',
               'Product URL', 'Price (JPY)', 'Update Date', 'Product Code',
               'Shaft', 'Manufacturer Flex', 'Club Type', 'Number', 'Condition',
               'Supplementary Comments', 'Club Set Combinations at Launch',
               'Contents of This Product Club Set', 'Model Year',
               'Head Loft Angle (°)', 'Shaft Length (inches)', 'Gender',
               'Handedness'])

    def row(n, name, shaft, flex, ctype, num, loft, pset=''):
        return [n, name, name, '', 10000 + n * 100, '', f'C{n:02d}', shaft, flex,
                ctype, num, 'A', '', '', pset, '', loft, '', '', '']

    rows = [
        row(1,  'テーラーメイド Ｐ７９０　アイアン', 'Dynamic Gold', 'S', 'アイアン', '4', 22.0),
        row(2,  'ミズノ ＪＰＸ９２１　アイアン', 'N.S.PRO 950GH', 'R', 'アイアン', '6', 27.0),
        row(3,  'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', '7', 30.0),
        row(4,  'キャロウェイ ＡＰＥＸ　ＰＲＯ　アイアン', 'Dynamic Gold', 'X', 'アイアン', '9', 37.0),
        row(5,  'テーラーメイド Ｐ７９０　アイアン', 'Dynamic Gold', 'S', 'アイアン', '７Ｉ', 34.0),
        row(6,  'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', 'PW', 46.0),
        row(7,  'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', 'AW', 50.0),
        row(8,  'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', 'SW', 56.0),
        row(9,  'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', 'GW', 52.0),
        row(10, 'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', 'LW', 60.0),
        row(11, 'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', 'P', 46.0),
        row(12, '本間ゴルフ ＴＷ７４７Ｐ　アイアン', 'VIZARD', 'S', 'アイアン', '10', 46.0),
        row(13, '本間ゴルフ ＴＷ７４７Ｐ　アイアン', 'VIZARD', 'S', 'アイアン', '11', 50.0),
        row(14, 'テーラーメイド Ｐ７９０　ユーティリティアイアン', 'Dynamic Gold', 'S', 'ユーティリティ', '3', 20.0),
        row(15, 'テーラーメイド レフティ　Ｍ２　アイアン', 'N.S.PRO 950GH', 'S', 'アイアン', '7', 30.0),
        row(16, 'テーラーメイド Ｍ２　アイアン　レディース', 'Graphite', 'L', 'アイアン', '7', 31.0),
        row(17, 'テーラーメイド Ｍ２　アイアン', 'N.S.PRO 950GH', '', 'アイアン', '8', 33.0),
        # 세트 — 오분류 방지
        row(18, 'テーラーメイド Ｍ２　アイアンセット', 'N.S.PRO 950GH', 'S', 'アイアンセット', '', 0,
            '5,6,7,8,9,PW'),
        # 순수 유틸리티 / 기존 웨지
        row(19, 'テーラーメイド ＳＩＭ２　ユーティリティ', 'TENSEI', 'S', 'ユーティリティ', 'U4', 22.0),
        row(20, 'テーラーメイド ＭＧ３　ウェッジ', 'Dynamic Gold', 'WEDGE', 'ウェッジ', 'SW', 56.0),
    ]
    for r in rows:
        ws.append(r)
    save(wb, 'GolfPartner_SingleIron_20261127.xlsx')


# ============================================================
# KOR — 패킹리스트(병합형) 포맷
# ============================================================
def make_kor_packing():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '패킹리스트'
    ws.append([None] * 11)   # 1행: 타이틀 자리 (헤더는 2행)
    ws.append([None, 'Box NO', 'No', 'Type', 'Brand', 'Product name', 'FLEX',
               'Quantity', 'Price (won)', 'Price (USD)', 'N.Weight (Kg)'])

    def row(no, typ, brand, pname, flex, price, box=None):
        return [None, box, no, typ, brand, pname, flex, 1, price, 0, 1]

    rows = [
        # 단품 아이언 — '#7' / '7I' 형태 (모델명 끝 숫자와 혼동 없는 표기만 인식)
        row(1, 'Iron', 'TaylorMade', 'M2 #7', 'Steel N.S.PRO 950GH S', 120000, box=1),
        row(2, 'Iron', 'TaylorMade', 'P790 7I', 'Steel Dynamic Gold S', 150000),
        row(3, 'Iron', 'Mizuno', 'JPX921 #6', 'Steel N.S.PRO 950GH R', 140000),
        # 웨지로 보낼 번호
        row(4, 'Iron', 'TaylorMade', 'M2 PW', 'Steel N.S.PRO 950GH S', 90000),
        row(5, 'Iron', 'TaylorMade', 'M2 AW', 'Steel N.S.PRO 950GH S', 90000),
        row(6, 'Iron', 'TaylorMade', 'M2 SW', 'Steel N.S.PRO 950GH S', 90000),
        row(7, 'Iron', 'Honma', 'TW747P #10', 'Steel VIZARD S', 110000),
        row(8, 'Iron', 'Honma', 'TW747P #11', 'Steel VIZARD S', 110000),
        # XXIO 규칙 + Women / Lefty / flex 미상
        row(9, 'Iron', 'xxio', 'mp900 #7', 'Graphite L 41g', 150000),
        row(10, 'Iron', 'TaylorMade', 'P790 #4', 'Steel Dynamic Gold R Left hand', 200000),
        row(11, 'Iron', 'TaylorMade', 'M2 #8', '', 95000),
        # 세트 — 단품으로 오분류되지 않아야 함 (모델명 끝 숫자 포함)
        row(12, 'Iron', 'Mizuno', 'JPX919 5,6,7,8,9,P', 'Steel N.S.PRO 950GH HT R', 350000),
        row(13, 'Iron', 'TaylorMade', 'SIM 2 5,6,7,8,9,P', 'Steel KBS S', 300000),
        row(14, 'Callaway', 'Callaway', 'APEX 6 5,6,7,8,9,P,A', 'Steel Dynamic Gold S', 320000),
        row(15, 'Iron', 'Ping', 'G400 9,P', 'Steel AWT2.0 Lite R', 180000),
        # 기존 간단형 Wedge 경로 — 영향 없어야 함
        row('**', 'wedge', 'Cleveland', '52', '', 80000),
    ]
    for r in rows:
        ws.append(r)
    save(wb, 'KOR_SingleIron_20261127.xlsx')


# ============================================================
# KOR_raw — 컬럼 분리형 포맷
# ============================================================
def make_kor_raw():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'KOR_raw'
    ws.append(['No', 'Box', 'Type', 'Brand', 'Model', 'Etc', 'Iron pcs',
               'Shaft', 'Material', 'Flex', 'P_KOR', 'P_CAD', 'Product name'])

    def row(no, typ, brand, model, etc, pcs, shaft, material, flex, pkor, pcad, pname):
        return [no, 1, typ, brand, model, etc, pcs, shaft, material, flex,
                pkor, pcad, pname]

    rows = [
        # ⚠️ KOR_raw v2 함정: 세트인데 Type='Iron' → Iron Set 유지되어야 함
        row(1, 'Iron', 'TaylorMade', 'SIM 2', '', '7pcs (4,5,6,7,8,9,P)',
            'N.S.PRO 950GH', 'Steel', 'S', 300000, 330, 'SIM2 4,5,6,7,8,9,P'),
        row(2, 'Iron', 'Mizuno', 'JPX 921', '', '6pcs (#5,6,7,8,9,P)',
            'N.S.PRO 950GH', 'Steel', 'R', 280000, 300, 'JPX921 TOUR 5,6,7,8,9,P'),
        # 단품 아이언 (pcs 표기 / 숫자만 표기)
        row(3, 'Iron', 'TaylorMade', 'M2', '', '1pcs (7)',
            'N.S.PRO 950GH', 'Steel', 'S', 120000, 130, 'M2 7'),
        row(4, 'Iron', 'TaylorMade', 'P790', '', '4',
            'Dynamic Gold', 'Steel', 'S', 200000, 210, 'P790 4'),
        # 웨지로 보낼 번호
        row(5, 'Iron', 'TaylorMade', 'M2', '', '1pcs (P)',
            'N.S.PRO 950GH', 'Steel', 'S', 90000, 95, 'M2 P'),
        row(6, 'Iron', 'TaylorMade', 'M2', '', '1pcs (SW)',
            'N.S.PRO 950GH', 'Steel', 'S', 90000, 95, 'M2 SW'),
        row(7, 'Iron', 'Honma', 'TW747P', '', '1pcs (10)',
            'VIZARD', 'Steel', 'S', 110000, 120, 'TW747P 10'),
        row(8, 'Iron', 'Honma', 'TW747P', '', '1pcs (11)',
            'VIZARD', 'Steel', 'S', 110000, 120, 'TW747P 11'),
        # XXIO 규칙 / Women / Lefty / flex 미상
        row(9, 'Iron', 'xxio', 'mp900', 'Women', '1pcs (7)',
            '', 'Graphite', 'L', 150000, 160, 'mp900 7'),
        row(10, 'Iron', 'TaylorMade', 'P790', 'Lefty', '1pcs (4)',
            'Dynamic Gold', 'Steel', 'R', 200000, 210, 'P790 4'),
        row(11, 'Iron', 'TaylorMade', 'M2', '', '1pcs (8)',
            'N.S.PRO 950GH', 'Steel', '', 95000, 100, 'M2 8'),
        # 2개 → 세트
        row(12, 'Iron', 'Ping', 'G400', '', '2pcs (9,P)',
            'AWT2.0 Lite', 'Steel', 'R', 180000, 190, 'G400 9,P'),
        # 기존 Type=wedge 간단형 — 영향 없어야 함
        row(13, 'wedge', 'Cleveland', '52', '', '', '', '', '', 80000, 85, '52'),
    ]
    for r in rows:
        ws.append(r)
    save(wb, 'KOR_raw_SingleIron_20261127.xlsx')


if __name__ == '__main__':
    print('단품 아이언 fixture 생성')
    make_gdo()
    make_gpr()
    make_kor_packing()
    make_kor_raw()
    print('완료')
