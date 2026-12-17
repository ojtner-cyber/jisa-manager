# -*- coding: utf-8 -*-
"""매장 방문 보고서 엑셀 — 새 양식(정보 / 매출정보 / 이력 3탭).

현우가 직접 다듬은 양식("방문보고서_랄츠_인천_3.xlsx")을 그대로 재현한다.
 - 정보 탭: 기본 정보 · 매장 현황 · 자사 입점 브랜드 · 방문/조치/활동비 현황 · 최근 방문 요약
   (방문/조치/활동비/최근 방문 요약은 이력·매출정보 탭을 참조하는 엑셀 수식)
 - 매출정보 탭: 월별 매출액(누계·전월 대비 수식) · 브랜드별 매출 비율(파이차트) · 베스트 제품 TOP5 ·
   주요 제품 월별 판매수량 · 브랜드별 매출액 상세 · 월별 매출 추이(막대차트) · 연도별 매출 비교
 - 이력 탭: 방문 1건 = 카테고리 수만큼의 행(방문일·목적·면담자·매장 동향·조치·활동비는 세로 병합),
   카테고리(F)별로 자사(G)/타사(H) 주요내용

app.py의 헬퍼 함수는 순환 import를 피하려고 `helpers` dict로 받는다.
"""
import re
from datetime import datetime, date

from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.marker import DataPoint
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

FNAME = '맑은 고딕'
LINE = 'FFA6A6A6'
C_TITLE = 'FFF2F2F2'     # 제목/섹션 띠
C_LABEL = 'FFF7F7F7'     # 라벨/표 머리글
C_SUB = 'FFFAFAFA'       # 브랜드 소계 행
C_GROUP = 'FFEDEDED'     # 이력 그룹 머리글
PIE_COLORS = ['B9A9DC', 'A8D5EA', 'F6B9C6', 'FFD3A5', 'BFE3B4', 'FFF0A8', 'D9CFC7', 'CFCFCF']
BAR_COLOR = '8EA9C1'
NUM_FMT = '#,##0;-#,##0;"-"'
PCT_FMT = '0.0%'

_hair = Side(style='hair', color=LINE)
_thin = Side(style='thin', color=LINE)
_med = Side(style='medium', color='FF808080')
BD_HAIR = Border(left=_hair, right=_hair, top=_hair, bottom=_hair)
BD_THIN = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
BD_SECTION = Border(bottom=_thin)


def _fill(c):
    return PatternFill('solid', fgColor=c)


def _font(size=10, bold=False):
    return Font(name=FNAME, size=size, bold=bold)


def _al(h='left', v='center', wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _q(name):
    """시트 이름을 수식용으로 감싼다."""
    return "'" + name.replace("'", "''") + "'"


def _box(ws, r1, c1, r2, c2, border, fill=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            if fill:
                cell.fill = _fill(fill)


def _put(ws, r1, c1, r2, c2, value=None, *, font=None, fill=None, border=BD_HAIR, align=None, fmt=None):
    """(r1,c1)~(r2,c2)를 병합하고 값을 넣는다. 병합 범위의 모든 칸에 테두리/배경을 칠한다."""
    if (r1, c1) != (r2, c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    _box(ws, r1, c1, r2, c2, border, fill)
    cell = ws.cell(row=r1, column=c1)
    if value is not None:
        cell.value = value
    cell.font = font or _font()
    cell.alignment = align or _al()
    if fmt:
        cell.number_format = fmt
    return cell


def _section(ws, row, c1, c2, text):
    cell = _put(ws, row, c1, row, c2, text, font=_font(11, True), fill=C_TITLE, border=BD_SECTION,
                align=_al('left'))
    ws.row_dimensions[row].height = 21
    return cell


def _title(ws, r1, r2, c1, c2, text):
    for r in range(r1, r2 + 1):
        ws.row_dimensions[r].height = 20
    return _put(ws, r1, c1, r2, c2, text, font=_font(16, True), fill=C_TITLE, border=Border(),
                align=_al('center'))


def _est_lines(text, width_chars):
    if not text:
        return 1
    usable = max(width_chars - 1.5, 4)
    total = 0
    for line in str(text).split('\n'):
        w = sum(2 if ord(ch) > 0x2E7F else 1.05 for ch in line)
        total += max(1, int(-(-w // usable)))
    return total


def _to_date(s):
    if not s:
        return None
    if isinstance(s, (datetime, date)):
        return s
    try:
        return datetime.strptime(str(s)[:10], '%Y-%m-%d')
    except Exception:
        return None


# ───────────────────────────── 정보 탭 ─────────────────────────────
def write_info_sheet(ws, data, names):
    hist, sales = _q(names['hist']), _q(names['sales'])
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 2
    for c in range(2, 16):
        ws.column_dimensions[L(c)].width = 10.5
    ws.column_dimensions['P'].width = 2

    _title(ws, 1, 2, 2, 15, '오프라인 매장 정보')

    # 1. 기본 정보
    _section(ws, 4, 2, 15, '1. 기본 정보')
    rank = (data.get('store_rank') or '').replace('위/', '위 / ')
    rows = [
        ('작성일', datetime.now().replace(hour=0, minute=0, second=0, microsecond=0), 'yyyy-mm-dd', False,
         '최근 방문일', f"={hist}!E5", 'yyyy-mm-dd', False),
        ('매장명', data.get('store_name', ''), None, False, '지역', data.get('region') or '', None, False),
        ('자사 매출 순위', rank, None, False, '방문 횟수', f"={hist}!C5", None, False),
        ('담당자', data.get('manager') or '', None, False, '작성자', data.get('author') or '', None, False),
        (f"자사 누적 매출 ('{str(data.get('year', ''))[2:]})", f"={sales}!O7", '#,##0"원"', True,
         '월 평균 매출', f"={sales}!P7", '#,##0"원"', True),
    ]
    for i, (l1, v1, f1, b1, l2, v2, f2, b2) in enumerate(rows):
        r = 5 + i
        ws.row_dimensions[r].height = 19
        _put(ws, r, 2, r, 3, l1, font=_font(10, True), fill=C_LABEL)
        _put(ws, r, 4, r, 8, v1, font=_font(10, b1), fmt=f1)
        _put(ws, r, 9, r, 10, l2, font=_font(10, True), fill=C_LABEL)
        _put(ws, r, 11, r, 15, v2, font=_font(10, b2), fmt=f2)

    # 2. 매장 현황
    cur = 11
    _section(ws, cur, 2, 15, '2. 매장 현황')
    cur += 1
    staff = [s for s in (data.get('staff_rows') or []) if isinstance(s, dict)]
    if not staff:
        staff = [{'title': t, 'count': '', 'entries': []} for t in ('사장', '점장', '직원')]
    flat = []   # (title, count, name, note, first_of_group, group_size)
    for s in staff:
        ents = [e for e in (s.get('entries') or []) if isinstance(e, dict)]
        if not ents:
            flat.append((s.get('title', ''), s.get('count', ''), '', '', True, 1))
        else:
            for i, e in enumerate(ents):
                flat.append((s.get('title', ''), s.get('count', ''), e.get('name', ''), e.get('note', ''),
                             i == 0, len(ents)))
    hdr_row = cur
    _put(ws, hdr_row, 2, hdr_row + len(flat), 3, '직원 현황', font=_font(10, True), fill=C_LABEL,
         align=_al('center'))
    for (c1, c2, t) in ((4, 5, '직함'), (6, 6, '인원'), (7, 8, '이름'), (9, 15, '특이사항')):
        _put(ws, hdr_row, c1, hdr_row, c2, t, font=_font(10, True), fill=C_LABEL, align=_al('center'))
    ws.row_dimensions[hdr_row].height = 19
    r = hdr_row + 1
    i = 0
    while i < len(flat):
        title, count, _, _, _, size = flat[i]
        if size > 1:
            _put(ws, r, 4, r + size - 1, 5, title, align=_al('center'))
            _put(ws, r, 6, r + size - 1, 6, count, align=_al('center'))
        for k in range(size):
            t, cnt, nm, nt, _, _ = flat[i + k]
            rr = r + k
            if size == 1:
                _put(ws, rr, 4, rr, 5, t, align=_al('center'))
                _put(ws, rr, 6, rr, 6, cnt, align=_al('center'))
            _put(ws, rr, 7, rr, 8, nm, align=_al('center'))
            _put(ws, rr, 9, rr, 15, nt, align=_al('left'))
            lines = max(_est_lines(nt, 7 * 10.5), _est_lines(nm, 2 * 10.5))
            ws.row_dimensions[rr].height = max(19, 13.5 * lines + 4)
        r += size
        i += size
    cur = r

    lines = [ln for ln in (data.get('store_status_lines') or []) if str(ln).strip()] or ['']
    top = cur
    _put(ws, top, 2, top + len(lines) - 1, 3, '매장 현황', font=_font(10, True), fill=C_LABEL,
         align=_al('center'))
    for ln in lines:
        _put(ws, cur, 4, cur, 15, ln, align=_al('left'))
        ws.row_dimensions[cur].height = max(19, 13.5 * _est_lines(ln, 12 * 10.5) + 4)
        cur += 1

    vouchers = [v for v in (data.get('voucher_rows') or []) if isinstance(v, dict)] or [{'label': '', 'detail': ''}]
    top = cur
    _put(ws, top, 2, top + len(vouchers) - 1, 3, '지역상품권', font=_font(10, True), fill=C_LABEL,
         align=_al('center'))
    for v in vouchers:
        _put(ws, cur, 4, cur, 5, v.get('label', ''), align=_al('center'))
        _put(ws, cur, 6, cur, 15, v.get('detail', ''), align=_al('left'))
        ws.row_dimensions[cur].height = max(19, 13.5 * _est_lines(v.get('detail', ''), 10 * 10.5) + 4)
        cur += 1
    cur += 1

    # 3. 자사 입점 브랜드
    _section(ws, cur, 2, 15, '3. 자사 입점 브랜드  (진열 · 운영 품목)')
    cur += 1
    brand_cols = ['줄즈', '레카로', '원더폴드', '카오스', 'ABC디자인', '엔픽스', '타프토이즈']
    carried = data.get('carried_brands') or {}
    n_rows = max([5] + [len(carried.get(b, [])) for b in brand_cols])
    for bi, b in enumerate(brand_cols):
        c1 = 2 + bi * 2
        _put(ws, cur, c1, cur, c1 + 1, b, font=_font(9.5, True), fill=C_LABEL, align=_al('center'))
        prods = carried.get(b, [])
        for pi in range(n_rows):
            _put(ws, cur + 1 + pi, c1, cur + 1 + pi, c1 + 1, prods[pi] if pi < len(prods) else '',
                 font=_font(9), align=_al('center'))
    ws.row_dimensions[cur].height = 19
    cur += 1 + n_rows + 1

    # 4. 방문 · 조치 · 영업활동비 현황
    _section(ws, cur, 2, 15, '4. 방문 · 조치 · 영업활동비 현황')
    cur += 1
    ws.row_dimensions[cur].height = 19
    _put(ws, cur, 2, cur, 3, '총 방문 횟수', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 4, cur, 8, f"={hist}!C5", font=_font(10, True))
    _put(ws, cur, 9, cur, 10, '미완료 조치', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 11, cur, 15, f"={hist}!H5", font=_font(10, True))
    cur += 1
    ws.row_dimensions[cur].height = 19
    _put(ws, cur, 2, cur, 3, '누적 영업활동비', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 4, cur, 8, f"={hist}!J5", font=_font(10, True), fmt='#,##0"원"')
    _put(ws, cur, 9, cur, 10, '이번 달 활동비', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 11, cur, 15, f"={hist}!M5", font=_font(10, True), fmt='#,##0"원"')
    cur += 2

    # 5. 최근 방문 요약 — 이력 탭에서 가장 최근 방문일의 행을 찾아오는 수식
    _section(ws, cur, 2, 15, '5. 최근 방문 요약')
    cur += 1
    H = hist

    def pick(col):
        return (f"INDEX({H}!${col}$9:${col}$400,MATCH(MAX({H}!$B$9:$B$400),{H}!$B$9:$B$400,0))")

    ws.row_dimensions[cur].height = 19
    _put(ws, cur, 2, cur, 3, '방문일 · 목적', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 4, cur, 8,
         f'=IFERROR(TEXT(MAX({H}!$B$9:$B$400),"yyyy-mm-dd")&"  ·  "&{pick("C")},"")')
    _put(ws, cur, 9, cur, 10, '면담자', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 11, cur, 15, f'=IFERROR({pick("D")}&"","")')
    cur += 1
    ws.row_dimensions[cur].height = 60
    _put(ws, cur, 2, cur, 3, '매장 동향', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 4, cur, 15, f'=IFERROR({pick("E")}&"","")', align=_al('left', 'top'))
    cur += 1
    ws.row_dimensions[cur].height = 19.5
    _put(ws, cur, 2, cur, 3, '조치사항 · 요청', font=_font(10, True), fill=C_LABEL, align=_al('left'))
    _put(ws, cur, 4, cur, 12, f'=IFERROR({pick("I")}&"","")', align=_al('left', 'top'))
    _put(ws, cur, 13, cur, 15,
         f'=IFERROR(IF({pick("K")}="","",{pick("K")}&IF({pick("J")}="",""," ("&TEXT({pick("J")},"mm/dd")&")")),"")',
         font=_font(10, True), align=_al('center'))

    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f'A1:P{cur}'


# ───────────────────────────── 매출정보 탭 ─────────────────────────────
def write_sales_sheet(ws, data, names, helpers):
    name = names['sales']
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 19
    for c in range(3, 15):
        ws.column_dimensions[L(c)].width = 12
    ws.column_dimensions['O'].width = 14
    ws.column_dimensions['P'].width = 13

    _title(ws, 1, 2, 2, 16, f"매출 정보 — {data.get('store_name', '')}")
    ws.row_dimensions[3].height = 8

    # 월별 매출액
    _section(ws, 5, 2, 16, '월별 매출액  (단위: 원)')
    hdrs = ['구분'] + [f'{m}월' for m in range(1, 13)] + ['합계', '월평균']
    for i, h in enumerate(hdrs):
        _put(ws, 6, 2 + i, 6, 2 + i, h, font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))
    monthly = [(m.get('amount') or 0) for m in (data.get('monthly_trend') or [])] + [0] * 12
    monthly = monthly[:12]
    last_active = ('IFERROR(LOOKUP(2,1/($C$7:$N$7>0),COLUMN($C$7:$N$7)-2),0)')
    _put(ws, 7, 2, 7, 2, '매출액', font=_font(10, True), border=BD_THIN, align=_al('center'))
    for i, v in enumerate(monthly):
        _put(ws, 7, 3 + i, 7, 3 + i, v, border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, 7, 15, 7, 15, '=SUM(C7:N7)', font=_font(10, True), border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, 7, 16, 7, 16, '=IFERROR(O7/COUNTIF(C7:N7,">0"),0)', font=_font(10, True), border=BD_THIN,
         align=_al('right'), fmt=NUM_FMT)
    _put(ws, 8, 2, 8, 2, '누계', font=_font(10, True), border=BD_THIN, align=_al('center'))
    for i in range(12):
        col = L(3 + i)
        _put(ws, 8, 3 + i, 8, 3 + i, f'=IF({i + 1}>{last_active},"",SUM($C$7:{col}7))', border=BD_THIN,
             align=_al('right'), fmt=NUM_FMT)
    _put(ws, 8, 15, 8, 16, None, border=BD_THIN)
    _put(ws, 9, 2, 9, 2, '전월 대비', font=_font(10, True), border=BD_THIN, align=_al('center'))
    _put(ws, 9, 3, 9, 3, None, border=BD_THIN)
    for i in range(1, 12):
        cur_c, prev_c = L(3 + i), L(2 + i)
        _put(ws, 9, 3 + i, 9, 3 + i, f'=IF(OR({prev_c}7=0,{cur_c}7=0),"",{cur_c}7/{prev_c}7-1)', border=BD_THIN,
             align=_al('right'), fmt='[Blue]▲0.0%;[Red]▼0.0%;0.0%')
    _put(ws, 9, 15, 9, 16, None, border=BD_THIN)

    # 브랜드별 매출 비율 + TOP5
    _section(ws, 11, 2, 8, '브랜드별 매출 비율')
    _section(ws, 11, 10, 16, '베스트 제품 TOP5')
    for c1, c2, t in ((10, 10, '순위'), (11, 12, '제품명'), (13, 13, '수량'), (14, 15, '매출액'), (16, 16, '비중')):
        _put(ws, 12, c1, 12, c2, t, font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))
    circ = '①②③④⑤'
    top5 = (data.get('top5_products') or [])[:5]
    for i in range(5):
        r = 13 + i
        ws.row_dimensions[r].height = 22
        p = top5[i] if i < len(top5) else None
        _put(ws, r, 10, r, 10, circ[i], font=_font(10, True), border=BD_THIN, align=_al('center'))
        _put(ws, r, 11, r, 12, p['product'] if p else '', border=BD_THIN, align=_al('center'))
        _put(ws, r, 13, r, 13, p['qty'] if p else '', border=BD_THIN, align=_al('center'), fmt=NUM_FMT)
        _put(ws, r, 14, r, 15, p['amount'] if p else '', border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
        _put(ws, r, 16, r, 16, '=IFERROR(N%d/$O$7,0)' % r if p else '', border=BD_THIN, align=_al('center'),
             fmt=PCT_FMT)

    brands = [b for b in (data.get('brand_breakdown') or []) if (b.get('amount') or 0) > 0]
    brands = brands or [{'brand': '', 'amount': 0}]
    nb = len(brands)
    t0 = 19
    for c1, c2, t in ((10, 12, '브랜드'), (13, 15, '매출액'), (16, 16, '비중')):
        _put(ws, t0, c1, t0, c2, t, font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))
    brand_row = {}
    for i, b in enumerate(brands):
        r = t0 + 1 + i
        brand_row[b['brand']] = r
        _put(ws, r, 10, r, 12, b['brand'], border=BD_THIN, align=_al('center'))
        _put(ws, r, 13, r, 15, b['amount'], border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
        _put(ws, r, 16, r, 16, f'=IFERROR(M{r}/SUM($M${t0 + 1}:$M${t0 + nb}),0)', border=BD_THIN,
             align=_al('center'), fmt=PCT_FMT)
    tot = t0 + nb + 1
    _put(ws, tot, 10, tot, 12, '합계', font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))
    _put(ws, tot, 13, tot, 15, f'=SUM(M{t0 + 1}:M{t0 + nb})', font=_font(10, True), border=BD_THIN,
         align=_al('right'), fmt=NUM_FMT)
    _put(ws, tot, 16, tot, 16, f'=SUM(P{t0 + 1}:P{t0 + nb})', font=_font(10, True), border=BD_THIN,
         align=_al('center'), fmt=PCT_FMT)

    pie = PieChart()
    pie.varyColors = True
    pie.legend = None
    lab = Reference(ws, min_col=10, min_row=t0 + 1, max_row=t0 + nb)
    val = Reference(ws, min_col=13, min_row=t0 + 1, max_row=t0 + nb)
    pie.add_data(val, titles_from_data=False)
    pie.set_categories(lab)
    s = pie.series[0]
    for i in range(nb):
        pt = DataPoint(idx=i)
        pt.graphicalProperties = GraphicalProperties(solidFill=PIE_COLORS[i % len(PIE_COLORS)])
        pt.graphicalProperties.line = LineProperties(solidFill='FFFFFF')
        s.dPt.append(pt)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showCatName = True
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    pie.dataLabels.showLeaderLines = True
    pie.width, pie.height = 13.5, 8.2
    ws.add_chart(pie, 'B13')

    # 주요 제품 월별 판매수량
    r0 = max(30, tot + 3)
    _section(ws, r0, 2, 16, '주요 제품 월별 판매수량  (단위: 개)')
    hdr = ['제품'] + [f'{m}월' for m in range(1, 13)] + ['합계', '최근 3개월']
    for i, h in enumerate(hdr):
        _put(ws, r0 + 1, 2 + i, r0 + 1, 2 + i, h, font=_font(10, True), fill=C_LABEL, border=BD_THIN,
             align=_al('center'))
    pq = data.get('product_monthly_qty') or {}
    for i, p in enumerate(top5):
        r = r0 + 2 + i
        qty = (pq.get(p['product']) or [0] * 12)
        pbrand = (data.get('product_brand') or {}).get(p['product'])
        label = f"[{pbrand}] {p['product']}" if pbrand else p['product']
        _put(ws, r, 2, r, 2, label, font=_font(10, True), border=BD_THIN, align=_al('left'))
        for m in range(12):
            _put(ws, r, 3 + m, r, 3 + m, qty[m] if m < len(qty) else 0, border=BD_THIN, align=_al('center'),
                 fmt=NUM_FMT)
        _put(ws, r, 15, r, 15, f'=SUM(C{r}:N{r})', font=_font(10, True), border=BD_THIN, align=_al('center'),
             fmt=NUM_FMT)
        _put(ws, r, 16, r, 16,
             f'=SUMPRODUCT((COLUMN(C{r}:N{r})-2<={last_active})*(COLUMN(C{r}:N{r})-2>{last_active}-3)*C{r}:N{r})',
             border=BD_THIN, align=_al('center'), fmt=NUM_FMT)
    r_end_prod = r0 + 2 + max(len(top5), 1)

    # 브랜드별 매출액 상세 + 월별 매출 추이(차트)
    d0 = r_end_prod + 1
    _section(ws, d0, 2, 8, '브랜드별 매출액 상세')
    _section(ws, d0, 10, 16, '월별 매출 추이')
    for c1, c2, t in ((2, 2, '브랜드 / 제품'), (3, 3, '수량'), (4, 5, '매출액'), (6, 6, '전체 비중'), (7, 8, '브랜드 내')):
        _put(ws, d0 + 1, c1, d0 + 1, c2, t, font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))
    bpb = data.get('brand_product_breakdown') or {}
    r = d0 + 2
    for b in brands:
        if not b['brand']:
            continue
        prods = bpb.get(b['brand'], [])
        br = r
        pr_first, pr_last = br + 1, br + len(prods)
        _put(ws, br, 2, br, 2, b['brand'], font=_font(10, True), fill=C_SUB, border=BD_THIN, align=_al('left'))
        _put(ws, br, 3, br, 3, f'=IF(SUM(C{pr_first}:C{pr_last})=0,"",SUM(C{pr_first}:C{pr_last}))' if prods else None,
             font=_font(10, True), fill=C_SUB, border=BD_THIN, align=_al('center'), fmt=NUM_FMT)
        _put(ws, br, 4, br, 5, f"=M{brand_row[b['brand']]}", font=_font(10, True), fill=C_SUB, border=BD_THIN,
             align=_al('right'), fmt=NUM_FMT)
        _put(ws, br, 6, br, 6, f'=IFERROR(D{br}/$O$7,0)', font=_font(10, True), fill=C_SUB, border=BD_THIN,
             align=_al('center'), fmt=PCT_FMT)
        _put(ws, br, 7, br, 8, None, fill=C_SUB, border=BD_THIN)
        r += 1
        for p in prods:
            _put(ws, r, 2, r, 2, f"   · {p['product']}", font=_font(9), border=BD_THIN, align=_al('left'))
            _put(ws, r, 3, r, 3, p.get('qty') or 0, font=_font(9), border=BD_THIN, align=_al('center'), fmt=NUM_FMT)
            _put(ws, r, 4, r, 5, p.get('amount') or 0, font=_font(9), border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
            _put(ws, r, 6, r, 6, f'=IFERROR(D{r}/$O$7,0)', font=_font(9), border=BD_THIN, align=_al('center'),
                 fmt=PCT_FMT)
            _put(ws, r, 7, r, 8, f'=IFERROR(D{r}/$D${br},0)', font=_font(9), border=BD_THIN, align=_al('center'),
                 fmt=PCT_FMT)
            r += 1
    detail_end = r

    bar = BarChart()
    bar.type = 'col'
    bar.legend = None
    bar.gapWidth = 60
    bar.add_data(Reference(ws, min_col=3, max_col=14, min_row=7), from_rows=True, titles_from_data=False)
    bar.set_categories(Reference(ws, min_col=3, max_col=14, min_row=6))
    bs = bar.series[0]
    bs.graphicalProperties = GraphicalProperties(solidFill=BAR_COLOR)
    bs.graphicalProperties.line = LineProperties(noFill=True)
    bar.y_axis.numFmt = '#,##0,,"백만"'
    bar.y_axis.delete = False
    bar.x_axis.delete = False
    bar.y_axis.majorGridlines = None
    bar.width, bar.height = 13.5, 6.5
    ws.add_chart(bar, f'J{d0 + 2}')

    # 연도별 매출 비교
    y0 = max(detail_end, d0 + 2 + 14) + 2
    _section(ws, y0, 2, 16, '연도별 매출 비교')
    for c1, c2, t in ((2, 2, '구분'), (3, 4, '기간'), (5, 6, '매출액'), (7, 7, '건수'), (8, 9, '건당 평균'),
                      (10, 11, '전년 동기 대비'), (12, 16, '비고')):
        _put(ws, y0 + 1, c1, y0 + 1, c2, t, font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))
    year = data.get('year') or datetime.now().year
    cm = data.get('cur_month') or 12
    r1, r2, r3 = y0 + 2, y0 + 3, y0 + 4
    ws.row_dimensions[r2].height = 19
    _put(ws, r1, 2, r1, 2, f'{year}년', font=_font(10, True), border=BD_THIN, align=_al('center'))
    _put(ws, r1, 3, r1, 4, f'1~{cm}월', border=BD_THIN, align=_al('center'))
    _put(ws, r1, 5, r1, 6, data.get('this_year_ytd') or 0, font=_font(10, True), border=BD_THIN, align=_al('right'),
         fmt=NUM_FMT)
    _put(ws, r1, 7, r1, 7, data.get('this_year_cnt') or 0, border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, r1, 8, r1, 9, f'=IFERROR(E{r1}/G{r1},"")', border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, r1, 10, r1, 11, f'=IF(OR(E{r2}="",E{r2}=0),"비교불가",E{r1}/E{r2}-1)', font=_font(10, True),
         border=BD_THIN, align=_al('center'), fmt='[Blue]▲0.0%;[Red]▼0.0%;0.0%')
    _put(ws, r1, 12, r1, 16, None, font=_font(9), border=BD_THIN)
    _put(ws, r2, 2, r2, 2, f'{year - 1}년 동기', font=_font(10, True), border=BD_THIN, align=_al('center'))
    _put(ws, r2, 3, r2, 4, f'1~{cm}월', border=BD_THIN, align=_al('center'))
    _put(ws, r2, 5, r2, 6, data.get('last_year_ytd') or 0, font=_font(10, True), border=BD_THIN, align=_al('right'),
         fmt=NUM_FMT)
    _put(ws, r2, 7, r2, 7, data.get('last_year_cnt') or 0, border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, r2, 8, r2, 9, f'=IFERROR(E{r2}/G{r2},"")', border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, r2, 10, r2, 11, None, border=BD_THIN)
    _put(ws, r2, 12, r2, 16, None, font=_font(9), border=BD_THIN)
    _put(ws, r3, 2, r3, 2, f'{year - 1}년 연간', font=_font(10, True), border=BD_THIN, align=_al('center'))
    _put(ws, r3, 3, r3, 4, '연간 전체', border=BD_THIN, align=_al('center'))
    _put(ws, r3, 5, r3, 6, data.get('last_year_full') or 0, font=_font(10, True), border=BD_THIN, align=_al('right'),
         fmt=NUM_FMT)
    _put(ws, r3, 7, r3, 7, data.get('last_year_full_cnt') or '', border=BD_THIN, align=_al('right'), fmt=NUM_FMT)
    _put(ws, r3, 8, r3, 9, None, border=BD_THIN)
    _put(ws, r3, 10, r3, 11, None, border=BD_THIN)
    _put(ws, r3, 12, r3, 16, None, font=_font(9), border=BD_THIN)

    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ───────────────────────────── 이력 탭 ─────────────────────────────
HIST_WIDTHS = {'A': 2, 'B': 11, 'C': 10, 'D': 12, 'E': 34, 'F': 9, 'G': 46, 'H': 38, 'I': 30, 'J': 11,
               'K': 10, 'L': 9, 'M': 11, 'N': 22}
PURPOSES = '"정기방문"'
CATS = '"유모차,카시트,식탁의자,웨건,용품,아기침대,기타"'
STATUSES = '"확인필요,진행중,완료,해당없음"'
EXPENSES = '"식사,회식,간식,기타"'


def write_hist_sheet(ws, data, names, helpers):
    group_blocks = helpers['group_blocks_by_category']
    rebalance = helpers['rebalance_pair']
    bold_brand = helpers['value_with_bold_brand_lines']
    info = _q(names['info'])
    ws.sheet_view.showGridLines = False
    for col, w in HIST_WIDTHS.items():
        ws.column_dimensions[col].width = w

    ws.row_dimensions[2].height = 26
    _put(ws, 2, 2, 2, 14, '매장 방문이력', font=_font(16, True), border=Border(), align=_al('left'))
    _put(ws, 3, 2, 3, 14, f'={info}!D6&"  ·  매출순위 "&{info}!D7&"  ·  담당 "&{info}!D8', font=_font(10, True),
         border=Border(), align=_al('left'))

    ws.row_dimensions[5].height = 22
    kp = [(2, 2, '총 방문', True), (3, 3, '=COUNT($B$9:$B$400)&"회"', False),
          (4, 4, '최근 방문일', True), (5, 5, '=IF(COUNT($B$9:$B$400)=0,"",MAX($B$9:$B$400))', False),
          (6, 7, '미완료 조치 (확인필요·진행중)', True),
          (8, 8, '=COUNTIF($K$9:$K$400,"확인필요")+COUNTIF($K$9:$K$400,"진행중")&"건"', False),
          (9, 9, '누적 활동비', True), (10, 10, '=SUM($M$9:$M$400)', False),
          (11, 12, '이번 달 활동비', True),
          (13, 13, '=SUMPRODUCT((TEXT($B$9:$B$400,"yyyymm")=TEXT(TODAY(),"yyyymm"))*$M$9:$M$400)', False)]
    for c1, c2, v, is_label in kp:
        cell = _put(ws, 5, c1, 5, c2, v, font=_font(10, True), fill=C_LABEL if is_label else None,
                    border=BD_THIN, align=_al('center'))
        if c1 in (10, 13):
            cell.number_format = '#,##0"원"'
        if c1 == 5:
            cell.number_format = 'yyyy-mm-dd'

    for c1, c2, t in ((2, 8, '방문 내용'), (9, 11, '조치 · 후속'), (12, 14, '영업활동비 (식사 · 회식 · 간식 등)')):
        _put(ws, 7, c1, 7, c2, t, font=_font(10, True), fill=C_GROUP, border=BD_THIN, align=_al('center'))
    heads = ['방문일', '방문목적', '면담자', '매장 동향', '카테고리', '자사 주요내용', '타사 주요내용',
             '조치사항 · 요청', '완료(예정)일', '진행상태', '구분', '금액', '내용 (사용처 · 참석자)']
    ws.row_dimensions[8].height = 30
    for i, h in enumerate(heads):
        _put(ws, 8, 2 + i, 8, 2 + i, h, font=_font(10, True), fill=C_LABEL, border=BD_THIN, align=_al('center'))

    W = {k: v for k, v in HIST_WIDTHS.items()}
    r = 9
    visits = data.get('visit_log') or []
    for v in visits:
        o, c = rebalance(v.get('our_content', ''), v.get('competitor_trend', ''))
        og = group_blocks(o)
        cg = group_blocks(c)
        cats = []
        for cat, _ in og + cg:
            if cat not in cats:
                cats.append(cat)
        om, cm_ = {}, {}
        for cat, body in og:
            om[cat] = (om[cat] + '\n\n' + body) if om.get(cat) and body else (om.get(cat) or body)
        for cat, body in cg:
            cm_[cat] = (cm_[cat] + '\n\n' + body) if cm_.get(cat) and body else (cm_.get(cat) or body)
        rows = [(cat, om.get(cat, ''), cm_.get(cat, '')) for cat in cats] or [('', '', '')]
        n = len(rows)
        start, end = r, r + n - 1

        # 카테고리별 행 (F/G/H)
        for i, (cat, ot, ct) in enumerate(rows):
            rr = start + i
            top = _med if i == 0 else _thin
            bd = Border(left=_thin, right=_thin, top=top, bottom=_thin)
            _put(ws, rr, 6, rr, 6, cat, font=_font(10, True), border=bd, align=_al('center'))
            for col, text in ((7, ot), (8, ct)):
                cell = _put(ws, rr, col, rr, col, None, border=bd, align=_al('left', 'top'))
                cell.value = bold_brand(text, FNAME) if text else None
            lines = max(_est_lines(ot, W['G']), _est_lines(ct, W['H']))
            ws.row_dimensions[rr].height = max(30, min(13.2 * lines + 6, 409))

        # 방문 단위 공통 칸 (세로 병합)
        d = _to_date(v.get('visit_date'))
        due = _to_date(v.get('due_date'))
        amt = v.get('expense_amount') or None
        trend = v.get('store_trend') or ''
        common = [
            (2, d or v.get('visit_date', ''), 'center', 'center', 'yyyy-mm-dd'),
            (3, v.get('purpose', ''), 'center', 'center', None),
            (4, v.get('contact_person', ''), 'center', 'center', None),
            (5, trend, 'left', 'top', None),
            (9, v.get('action_item', ''), 'left', 'top', None),
            (10, due or v.get('due_date', ''), 'center', 'center', 'yyyy-mm-dd'),
            (11, v.get('status', ''), 'center', 'center', None),
            (12, v.get('expense_type', ''), 'center', 'center', None),
            (13, amt, 'right', 'center', '#,##0"원"'),
            (14, v.get('expense_note', ''), 'left', 'top', None),
        ]
        for col, val, h, va, fmt in common:
            bd = Border(left=_thin, right=_thin, top=_med, bottom=_thin)
            cell = _put(ws, start, col, end, col, val if val not in ('', None) else None, border=bd,
                        align=_al(h, va), fmt=fmt)
            for rr in range(start, end + 1):
                ws.cell(row=rr, column=col).border = Border(left=_thin, right=_thin,
                                                              top=_med if rr == start else _thin, bottom=_thin)
        # 병합된 칸의 글이 넘치면 마지막 행 높이를 늘려 전체 높이를 맞춘다
        need = max(_est_lines(trend, W['E']), _est_lines(v.get('action_item', ''), W['I']),
                   _est_lines(v.get('expense_note', ''), W['N']))
        need_h = 13.2 * need + 6
        have_h = sum(ws.row_dimensions[rr].height or 30 for rr in range(start, end + 1))
        if need_h > have_h:
            ws.row_dimensions[end].height = (ws.row_dimensions[end].height or 30) + min(need_h - have_h, 400)
        r = end + 1

    last = max(r - 1, 27)
    # 빈 입력칸 서식 (사용자가 바로 이어서 적을 수 있게 27행까지 틀 유지)
    for rr in range(r, last + 1):
        ws.row_dimensions[rr].height = 30
        for col in range(2, 15):
            cell = ws.cell(row=rr, column=col)
            cell.border = BD_THIN
            cell.font = _font(10)
            cell.alignment = _al('left' if col in (5, 7, 8, 9, 14) else 'center',
                                 'top' if col in (5, 7, 8, 9, 14) else 'center')
        ws.cell(row=rr, column=2).number_format = 'yyyy-mm-dd'
        ws.cell(row=rr, column=10).number_format = 'yyyy-mm-dd'
        ws.cell(row=rr, column=13).number_format = '#,##0"원"'

    # 드롭다운
    for sqref, f in ((f'C9:C400', PURPOSES), ('F9:F400', CATS), ('K9:K400', STATUSES), ('L9:L400', EXPENSES)):
        dv = DataValidation(type='list', formula1=f, allow_blank=True)
        dv.add(sqref)
        ws.add_data_validation(dv)
    # 진행상태 색 · 기한 경과 강조
    rng_k, rng_j = f'K9:K{max(last, 27)}', f'J9:J{max(last, 27)}'
    for text, color in (('확인필요', 'FFFCE4D6'), ('진행중', 'FFFFF2CC'), ('완료', 'FFE2EFDA')):
        ws.conditional_formatting.add(rng_k, FormulaRule(formula=[f'K9="{text}"'], fill=_fill(color)))
    ws.conditional_formatting.add(
        rng_j, FormulaRule(formula=['AND(J9<>"",J9<TODAY(),OR(K9="확인필요",K9="진행중"))'],
                           font=Font(bold=True, color='FFC00000')))

    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
