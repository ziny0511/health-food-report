# 엑셀 '시각화'·'집계' 시트. 갱신할 때마다 새로 그리며, 값은 모두 '방송' 시트를 세는 수식이다.
from datetime import date, timedelta
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

F, TOP, BLUE, ORANGE = "맑은 고딕", 20, "257DE0", "F47230"
HEAD, INPUT = PatternFill("solid", fgColor="E9E7E1"), PatternFill("solid", fgColor="FFF2CC")
LINE = Border(bottom=Side(style="thin", color="DDD9CF"))
BOX = Border(*[Side(style="thin", color="D6B656")] * 4)
LIVE = ["CJ온스타일", "GS샵", "현대홈쇼핑", "롯데홈쇼핑", "NS홈쇼핑", "홈앤쇼핑", "공영쇼핑"]
TC = ["CJ온스타일플러스", "GS마이샵", "현대홈쇼핑플러스샵", "롯데원티비", "NS샵플러스", "KT알파쇼핑", "KT알파쇼핑플러스", "SK스토아", "신세계쇼핑", "쇼핑엔티", "W쇼핑"]
PLAIN = "#,##0;;"  # 그래프용: 0은 라벨을 비운다
NUM = '#,##0;-#,##0;"-"'


def build(wb, ings, days, ha, last):
    old = {}
    if "시각화" in wb.sheetnames:  # 골라 둔 조건은 유지
        old = {c: wb["시각화"][c].value for c in ("C5", "C6", "C7", "C8")}
    for n in ("시각화", "집계"):
        if n in wb.sheetnames:
            del wb[n]
    v, z = wb.create_sheet("시각화"), wb.create_sheet("집계")
    R = lambda n: f"'방송'!${L(ha[n])}$2:${L(ha[n])}${last}"
    TYPE, STAT, KEYSEL = "'집계'!$H$2", "'집계'!$H$3", "'집계'!$H$4"
    LIVECAN = '"<>편성 취소·변경"'

    def cnt(key, *more, typ=TYPE, stat=STAT):
        c = [R("집계"), "1", R("방송 유형"), typ, R("상태"), stat] + list(more) + [R("성분키"), key]
        return f"COUNTIFS({','.join(c)})"
    span = lambda a, b: (R("방송일"), f'">="&{a}', R("방송일"), f'"<"&{b}')

    def w(ws, r, c, x, bold=False, fmt=None, fill=None, color="1C1D1F", size=10, al=None, border=None):
        k = ws.cell(r, c, x)
        k.font = Font(name=F, size=size, bold=bold, color=color)
        if fmt: k.number_format = fmt
        if fill: k.fill = fill
        if al: k.alignment = al
        if border: k.border = border
        return k
    mid, wrap = Alignment(horizontal="center", vertical="center"), Alignment(horizontal="center", vertical="center", wrap_text=True)

    d0, d1 = date.fromisoformat(days[0]), date.fromisoformat(days[-1])
    months, m = [], d0.replace(day=1)
    while m <= d1:
        months.append(m); m = (m.replace(day=28) + timedelta(days=4)).replace(day=1)
    weeks, k = [], d0 - timedelta(days=d0.weekday())
    while k <= d1:
        weeks.append(k); k += timedelta(days=7)
    weeks = weeks[-26:]
    alld = [d0 + timedelta(days=i) for i in range((d1 - d0).days + 1)][-120:]
    chans = LIVE + TC

    # ---------- 집계 ----------
    for c, t in enumerate(["성분", "찾는 값", "횟수", "순위용"], 1):
        w(z, 1, c, t, True, fill=HEAD)
    for i, n in enumerate(ings, 2):
        w(z, i, 1, n); w(z, i, 2, "*|" + n.replace(" ", "") + "|*")
        w(z, i, 3, "=" + cnt(f"$B{i}"), fmt=NUM); w(z, i, 4, f"=C{i}-ROW()/100000", fmt="0.00000")
    e = len(ings) + 1
    w(z, 1, 7, "조건", True, fill=HEAD); w(z, 1, 8, "수식용 값", True, fill=HEAD)
    for r, t, x in ((2, "방송 유형", "=IF('시각화'!$C$5=\"전체\",\"*\",'시각화'!$C$5)"),
                    (3, "방송 상태", "=IF('시각화'!$C$6=\"전체\",\"<>편성 취소·변경\",'시각화'!$C$6)"),
                    (4, "골라 본 성분", "=\"*|\"&SUBSTITUTE('시각화'!$C$7,\" \",\"\")&\"|*\"")):
        w(z, r, 7, t); w(z, r, 8, x)
    # TOP 성분 이름·찾는 값·라이브·T커머스 (J~N)
    for c, t in enumerate(["순위", "성분", "찾는 값", "라이브", "T커머스"], 10):
        w(z, 1, c, t, True, fill=HEAD)
    for i in range(1, TOP + 1):
        r = i + 1
        pos = f"MATCH(LARGE($D$2:$D${e},{i}),$D$2:$D${e},0)"
        w(z, r, 10, i)
        w(z, r, 11, f'=IFERROR(IF(INDEX($C$2:$C${e},{pos})=0,"",INDEX($A$2:$A${e},{pos})),"")')
        w(z, r, 12, f'=IF(K{r}="","|없음|","*|"&SUBSTITUTE(K{r}," ","")&"|*")')
        for c, t in ((13, "라이브"), (14, "T커머스")):
            w(z, r, c, f"=IF(OR('시각화'!$C$5=\"전체\",'시각화'!$C$5=\"{t}\"),{cnt(f'$L{r}', typ=chr(34) + t + chr(34))},0)", fmt=PLAIN)
    # TOP 성분 × 채널 (P~), 동률은 앞 채널 우선
    c0 = 16
    w(z, 1, c0, "성분별 채널", True, fill=HEAD)
    for j, n in enumerate(chans):
        w(z, 1, c0 + 1 + j, n, True, fill=HEAD)
        for r in range(2, TOP + 2):
            w(z, r, c0 + 1 + j, f"={cnt(f'$L{r}', R('판매처'), f'{L(c0 + 1 + j)}$1')}-COLUMN()/100000", fmt="0")
    cA, cB = L(c0 + 1), L(c0 + len(chans))
    # 골라 본 성분: 채널 / 주차 / 일
    g = TOP + 5
    for c, t in ((10, "채널"), (11, "횟수"), (12, "정렬한 채널"), (13, "정렬한 횟수"), (15, "주 시작(월)"), (16, "횟수"), (17, "주 이름"), (21, "날짜 이름"), (18, "날짜"), (19, "지난 방송"), (20, "예정")):
        w(z, g, c, t, True, fill=HEAD)
    for j, n in enumerate(chans):
        r = g + 1 + j
        w(z, r, 10, n); w(z, r, 11, f"={cnt(KEYSEL, R('판매처'), f'$J{r}')}-ROW()/100000", fmt="0")
        a, b = g + 1, g + len(chans)
        w(z, r, 12, f"=INDEX($J${a}:$J${b},MATCH(LARGE($K${a}:$K${b},{j + 1}),$K${a}:$K${b},0))")
        w(z, r, 13, f"=ROUND(LARGE($K${a}:$K${b},{j + 1}),0)", fmt=PLAIN)
    for j, d in enumerate(weeks):
        r = g + 1 + j
        w(z, r, 15, d, fmt='m"/"d"~"'); w(z, r, 16, "=" + cnt(KEYSEL, *span(f"$O{r}", f"$O{r}+7")), fmt=PLAIN); w(z, r, 17, f"{d.month}/{d.day}~")
    for j, d in enumerate(alld):
        r = g + 1 + j
        w(z, r, 18, d, fmt='m"/"d'); w(z, r, 21, f"{d.month}/{d.day}")
        for c, t in ((19, '"지난 방송"'), (20, '"예정"')):
            w(z, r, c, "=" + cnt(KEYSEL, R("방송일"), f"$R{r}", stat=t), fmt=NUM)
    for c in range(1, c0 + len(chans) + 1):
        z.column_dimensions[L(c)].width = 13
    z.column_dimensions["A"].width = z.column_dimensions["K"].width = 24
    z.freeze_panes = "A2"

    # ---------- 시각화 ----------
    v.sheet_view.showGridLines = False
    v.column_dimensions["A"].width, v.column_dimensions["B"].width = 6, 27
    for c in range(3, 3 + max(len(weeks), len(chans), 16) + 2):
        v.column_dimensions[L(c)].width = 10
    w(v, 1, 1, "홈쇼핑 건강식품: 성분별 방송 횟수", True, size=16)
    w(v, 2, 1, f"{d0.year}년 {d0.month}월 {d0.day}일 ~ {d1.year}년 {d1.month}월 {d1.day}일 편성, 18개 채널. 메인상품 성분만 셉니다. 성분이 2개면 각각 1회입니다.", color="55585E")
    w(v, 4, 1, "노란 칸을 바꾸면 아래 표와 그래프가 함께 바뀝니다", True)
    keep = lambda c, d, ok=None: old[c] if old.get(c) not in (None, "") and (ok is None or old[c] in ok) else d
    st = old.get("C8")
    for r, t, x, note in ((5, "방송 유형", keep("C5", "전체", ["전체", "라이브", "T커머스"]), "전체 / 라이브(TV홈쇼핑 7개) / T커머스(11개)"),
                          (6, "방송 상태", keep("C6", "지난 방송", ["전체", "지난 방송", "예정"]), "지난 방송 / 예정(앞으로 7일) / 전체"),
                          (7, "골라 볼 성분", keep("C7", ings[0], ings), "아래 파란 그래프 세 개가 이 성분을 보여 줍니다"),
                          (8, "일별 표 시작일", st if st and not (isinstance(st, str) and st.startswith("=")) else "=TODAY()-6", "이 날짜부터 14일을 보여 줍니다. 비우지 말고 날짜를 적어 주세요")):
        w(v, r, 2, t, True)
        v.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        for c in (3, 4, 5):
            v.cell(r, c).fill, v.cell(r, c).border = INPUT, BOX
        w(v, r, 3, x, True, fill=INPUT, al=mid, border=BOX, fmt="yyyy-mm-dd" if r == 8 else None)
        w(v, r, 6, note, color="55585E")
    for cell, f in (("C5", '"전체,라이브,T커머스"'), ("C6", '"지난 방송,예정,전체"'), ("C7", f"'집계'!$A$2:$A${e}")):
        dv = DataValidation(type="list", formula1=f, allow_blank=False)
        v.add_data_validation(dv); dv.add(cell)

    def bar(title, cats, series, colors, at, wd, ht, horiz=False, stacked=False, skip=None, labels=True):
        ch = BarChart()
        ch.type, ch.style = "bar" if horiz else "col", 10
        ch.title, ch.width, ch.height, ch.gapWidth = title, wd, ht, 45
        for s in series:
            ch.add_data(s, titles_from_data=True)
        ch.set_categories(cats)
        if stacked:
            ch.grouping, ch.overlap = "stacked", 100
        for s, col in zip(ch.series, colors):
            s.graphicalProperties = GraphicalProperties(solidFill=col)
            s.graphicalProperties.line.noFill = True
        ch.roundedCorners = False
        ch.title.overlay = False
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=None)
        ch.y_axis.majorGridlines.spPr.line.solidFill = "ECEBE5"
        ch.y_axis.number_format, ch.y_axis.numFmt.sourceLinked = "#,##0", False
        if horiz:
            ch.x_axis.scaling.orientation = "maxMin"
            ch.y_axis.delete = True  # 막대마다 값이 붙어 있어 눈금은 뺀다
        if skip:
            ch.x_axis.tickLblSkip = ch.x_axis.tickMarkSkip = skip
        if len(series) > 1:
            ch.legend.position, ch.legend.overlay = "t", False
        else:
            ch.legend = None
        if labels:
            ch.dataLabels = DataLabelList()
            ch.dataLabels.showVal = True
            for q in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
                setattr(ch.dataLabels, q, False)
            ch.dataLabels.numFmt = "#,##0;;"
        v.add_chart(ch, at)
    ref = lambda c, a, b: Reference(z, min_col=c, min_row=a, max_row=b)
    bar("성분 TOP 15 방송 횟수", ref(11, 2, 16), [ref(13, 1, 16), ref(14, 1, 16)], [BLUE, ORANGE], "A10", 19, 13, horiz=True, stacked=True)
    bar("골라 본 성분: 판매처별", ref(12, g + 1, g + len(chans)), [ref(13, g, g + len(chans))], [BLUE], "J10", 19, 13, horiz=True)
    bar("골라 본 성분: 주차별", ref(17, g + 1, g + len(weeks)), [ref(16, g, g + len(weeks))], [BLUE], "A36", 19, 8.5)
    bar("골라 본 성분: 일별(주황은 예정)", ref(21, g + 1, g + len(alld)), [ref(19, g, g + len(alld)), ref(20, g, g + len(alld))], [BLUE, ORANGE], "J36", 19, 8.5, stacked=True, skip=7, labels=False)

    row = 56

    def table(title, note, heads, cell, fmt=None, heat=True, hw=None):
        nonlocal row
        w(v, row, 1, title, True, size=13); w(v, row + 1, 1, note, color="55585E")
        h = row + 2
        w(v, h, 1, "순위", True, fill=HEAD, al=mid, border=LINE); w(v, h, 2, "성분", True, fill=HEAD, border=LINE, al=Alignment(vertical="center"))
        for j, x in enumerate(heads):
            w(v, h, 3 + j, x, True, fmt=fmt, fill=HEAD, al=wrap, border=LINE)
        v.row_dimensions[h].height = hw or 22
        for i in range(TOP):
            r = h + 1 + i
            w(v, r, 1, i + 1, al=mid, border=LINE, color="55585E"); w(v, r, 2, f"='집계'!K{i + 2}", True, border=LINE)
            for j in range(len(heads)):
                w(v, r, 3 + j, "=" + cell(i + 2, j, f"{L(3 + j)}${h}"), fmt=NUM, al=mid, border=LINE)
        if heat:
            v.conditional_formatting.add(f"C{h + 1}:{L(2 + len(heads))}{h + TOP}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="percentile", end_value=98, end_color="6AABF1"))
        row = h + TOP + 3
        return h
    K = lambda r: f"'집계'!$L{r}"

    # 월별 + 주 판매처
    nm = len(months)
    h = table("월별 방송 횟수와 주 판매처", f"{d0.month}월은 {d0.day}일부터의 자료입니다. 진행 중인 달은 다 찬 달과 바로 비교하지 마세요.", months,
              lambda r, j, hd: cnt(K(r), *span(hd, f"EDATE({hd},1)")), fmt='yy"년 "m"월"')
    c = 3 + nm
    for j, t in enumerate(["합계", "라이브", "T커머스"]):
        w(v, h, c + j, t, True, fill=HEAD, al=mid, border=LINE)
    for q in range(3):
        a = c + 3 + q * 2
        v.merge_cells(start_row=h, start_column=a, end_row=h, end_column=a + 1)
        w(v, h, a, f"주 판매처 {q + 1}위", True, fill=HEAD, al=mid, border=LINE)
    for i in range(TOP):
        r, s = h + 1 + i, i + 2
        w(v, r, c, f"='집계'!M{s}+'집계'!N{s}", True, fmt=NUM, al=mid, border=LINE)
        w(v, r, c + 1, f"='집계'!M{s}", fmt=NUM, al=mid, border=LINE); w(v, r, c + 2, f"='집계'!N{s}", fmt=NUM, al=mid, border=LINE)
        rng = f"'집계'!${cA}${s}:${cB}${s}"
        for q in range(3):
            a = c + 3 + q * 2
            v.merge_cells(start_row=r, start_column=a, end_row=r, end_column=a + 1)
            big = f"LARGE({rng},{q + 1})"
            w(v, r, a, f"=IF(ROUND({big},0)<=0,\"\",INDEX('집계'!${cA}$1:${cB}$1,MATCH({big},{rng},0))&\" \"&ROUND({big},0))", border=LINE)
            v.cell(r, a + 1).border = LINE
    table("주차별 방송 횟수", "월요일~일요일 기준이고 제목은 주가 시작하는 월요일입니다. 첫 주와 이번 주는 일부 날짜만 들어 있습니다.", weeks,
          lambda r, j, hd: cnt(K(r), *span(hd, f"{hd}+7")), fmt='m"/"d"~"')
    h = table("일별 방송 횟수", "'일별 표 시작일'부터 14일입니다. 이 표는 '방송 상태'와 관계없이 지난 방송과 예정 방송을 모두 셉니다.", [None] * 14,
              lambda r, j, hd: cnt(K(r), R("방송일"), hd, stat=LIVECAN), fmt='m"/"d(aaa)')
    for j in range(14):
        v.cell(h, 3 + j).value = "=$C$8" if j == 0 else f"={L(2 + j)}{h}+1"
    table("판매처별 방송 횟수", "앞의 7개가 라이브, 뒤의 11개가 T커머스입니다.", chans, lambda r, j, hd: cnt(K(r), R("판매처"), hd), hw=34)
    v.freeze_panes = "A9"
    v.sheet_view.zoomScale = 90
    v.page_setup.orientation, v.page_setup.fitToWidth, v.page_setup.fitToHeight = "landscape", 1, 0
    v.sheet_properties.pageSetUpPr.fitToPage = True
