"""엑셀 중급 15강 — 그래프(차트) 만들기 · 계열 추가 · 보조 축 · 축 최소/최대/단위 · 차트 종류 바꾸기 · 행/열 전환
(컴활 2급 실기 차트작업 유형 연습). 문제 · 데이터 · 문장은 모두 컴활 2급 실기 출제기준에 맞춰 새로 만든 실전 연습 문제다. 이름 · 숫자는 지어낸 것.

하는 일
1. 실습.xlsx(문제 시트 + 차트작업-43 · 44 · 45 시트, 44 · 45 에는 고치기 전 차트) · 정답.xlsx(세 차트를 지시대로 마친 것)
   — 작성자 · 마지막 저장자 CODINGNOW
2. 이 PC 엑셀에서 차트를 만들고 고친 뒤(ChartObjects.Add · SetSourceData · NewSeries · ChartType · AxisGroup · Axes · PlotBy · PlotVisibleOnly)
   계열 이름 · 식(=SERIES) · 종류 · 축 값 · 범례 자리 · 데이터 레이블 글자 · 막대 · 표식 위치를 그대로 읽어 measure.json 에 적는다.
3. 자주 틀리는 것(합계 줄까지 고름 · 머리글 빼고 고름 · 가로 막대 순서 · 달성률을 기본 축에 · 차트 전체 종류 바꾸기 ·
   최대값을 데이터보다 작게 · 숨긴 행 · 행/열 전환 순서 · 100% 기준 누적)도 같은 자리에서 — 저장하지 않는 사본으로.
4. 그림: Chart.Export 로 엑셀이 그린 차트를 PNG 로(96dpi) → 볼 곳(계열 · 축 · 범례 · 레이블)에 빨간 테두리 → shots/*.png
   빨간 테두리 자리는 엑셀이 알려 주는 요소 위치(점 단위 Left · Top · Width · Height)를 픽셀로 바꾼 것이다.

엑셀은 따로 띄워(DispatchEx) 숨긴 채(Visible=False) 쓴다. 창을 앞으로 가져오기 · 키 보내기 · 클립보드 · 화면 캡처를 쓰지 않는다
(content_hub 공용 규칙 '바탕화면 · 포커스', 2026-11-12). 그래서 리본 · 대화 상자 화면은 없다.
실행: python make_measure.py   (pywin32 · pillow)"""
import datetime
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile

import pythoncom
import pywintypes
import win32com.client as win32
import win32gui
import win32process
from PIL import Image, ImageDraw

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
SHOTS = os.path.join(HERE, "shots")
TMP = tempfile.mkdtemp(prefix="xl_mid15_")
os.makedirs(SHOTS, exist_ok=True)
NOTICE = "※ 컴활 2급 실기 출제기준에 맞춰 새로 만든 실전 연습 문제입니다. 이름 · 숫자는 모두 가상입니다."
WHO = "CODINGNOW"
COL_CLUSTER, COL_STACK, COL_STACK100, BAR_CLUSTER, LINE, LINE_MARK = 51, 52, 53, 57, 4, 65
CAT, VAL, PRIMARY, SECONDARY = 1, 2, 1, 2
LEGEND_BOTTOM = -4107
BY_ROWS, BY_COLS = 1, 2

HEAD = ["지점", "1분기", "2분기", "3분기", "4분기", "목표", "달성률"]
DATA = [["서울", 320, 345, 380, 410, 1400], ["부산", 210, 198, 236, 251, 900],
        ["대구", 150, 172, 165, 188, 700], ["광주", 120, 131, 128, 142, 520]]
PLACE = "I2:Q20"
T43 = dict(
    key="q43", sheet="차트작업-43", level="기본",
    text="[A2:D6] 영역을 이용하여 '묶은 세로 막대형' 차트를 만들고, 차트 제목을 '지점별 분기 매출'로 입력한 뒤 [I2:Q20] 영역에 위치시키시오.",
    use="A2:D6 선택 → 삽입 → 차트 → 세로 또는 가로 막대형 차트 삽입 → 묶은 세로 막대형 → 차트 제목을 눌러 입력 → Alt 를 누른 채 끌어 I2:Q20 에 맞춤",
)
T44 = dict(
    key="q44", sheet="차트작업-44", level="응용",
    text="차트를 지시사항에 따라 수정하시오. ① '4분기' 계열을 추가하시오. ② '달성률' 계열을 추가하고, 차트 종류를 '표식이 있는 꺾은선형'으로 변경한 뒤 보조 축으로 지정하시오. "
         "③ 기본 세로 (값) 축의 최소값은 0, 최대값은 450, 주 단위는 150으로 지정하시오. ④ 차트 제목은 '지점별 분기 매출과 달성률'로 입력하고, 범례는 '아래쪽'에 표시하시오. "
         "⑤ '4분기' 계열에만 데이터 레이블 '값'을 표시하시오.",
    use="차트 선택 → 차트 디자인 → 데이터 선택 → 추가(계열 이름 E2 · 계열 값 E3:E6, 다시 추가 G2 · G3:G6) → 달성률 계열 오른쪽 단추 → 계열 차트 종류 변경 → 표식이 있는 꺾은선형 · 보조 축 → "
        "세로 축 오른쪽 단추 → 축 서식 → 최소 0 · 최대 450 · 기본 150 → 차트 제목 입력 → 범례 서식 아래쪽 → 4분기 계열 오른쪽 단추 → 데이터 레이블 추가",
)
T45 = dict(
    key="q45", sheet="차트작업-45", level="응용",
    text="차트를 지시사항에 따라 수정하시오. ① '1분기' 계열을 삭제하시오. ② 행/열을 전환하여 가로 (항목) 축에 분기가, 범례에 지점이 표시되도록 하시오. "
         "③ 차트 종류를 '누적 세로 막대형'으로 변경하시오. ④ 숨겨진 6행(광주)의 데이터도 차트에 표시되도록 하시오.",
    use="1분기 계열 클릭 → Delete → 차트 디자인 → 행/열 전환 → 차트 종류 변경 → 누적 세로 막대형 → 데이터 선택 → 숨겨진 셀/빈 셀 → 숨겨진 행 및 열에 데이터 표시",
)
TABLES = [T43, T44, T45]
FIRST_N = 43
LESSON = "엑셀 중급 15강 — 그래프(차트) 만들기 · 계열 추가 · 보조 축 · 차트 종류 바꾸기 (컴활 2급 실기 유형 연습)"
LESSON_NO = "엑셀 중급 15강"


def author(wb):
    for k in ("Author", "Last Author"):
        wb.BuiltinDocumentProperties(k).Value = WHO


def fix_package(path):
    """저장하면 엑셀이 '마지막 수정한 사람'을 이 PC 사용자 이름으로 쓴다 → 파일 안 xml 을 직접 CODINGNOW 로."""
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "docProps/core.xml":
                s = data.decode("utf-8")
                for tag in ("dc:creator", "cp:lastModifiedBy"):
                    s = re.sub(f"<{tag}>[^<]*</{tag}>", f"<{tag}>{WHO}</{tag}>", s)
                data = s.encode("utf-8")
            zout.writestr(info, data, compress_type=info.compress_type)
    shutil.move(tmp, path)


def package_info(path):
    with zipfile.ZipFile(path) as z:
        s = z.read("docProps/core.xml").decode("utf-8")
        out = {tag: (re.search(f"<{tag}>([^<]*)</{tag}>", s) or [None, None])[1] for tag in ("dc:creator", "cp:lastModifiedBy")}
        out["charts"] = sorted(n for n in z.namelist() if n.startswith("xl/charts/chart"))
    return out


def build_table(ws, n):
    ws.Range("A1").Value = f"[표{n}] 지점별 분기 매출 (단위: 만 원)"
    ws.Range("A1").Font.Bold = True
    r = ws.Range("A2:G2")
    r.Value = (tuple(HEAD),)
    r.Font.Bold = True
    r.Interior.Color = 0xEADBC8
    r.HorizontalAlignment = -4108
    for i, row in enumerate(DATA, start=3):
        ws.Range(f"A{i}:F{i}").Value = (tuple(row),)
        ws.Range(f"G{i}").Formula = f"=SUM(B{i}:E{i})/F{i}"
    ws.Range("A7").Value = "합계"
    for c in "BCDEF":
        ws.Range(f"{c}7").Formula = f"=SUM({c}3:{c}6)"
    ws.Range("G7").Formula = "=SUM(B7:E7)/F7"
    ws.Range("A2:G7").Borders.LineStyle = 1
    ws.Range("A3:A7").HorizontalAlignment = -4108
    ws.Range("B3:F7").NumberFormat = "#,##0"
    ws.Range("G3:G7").NumberFormat = "0.0%"
    ws.Columns("A:G").ColumnWidth = 9
    ws.Columns("H").ColumnWidth = 2
    ws.Columns("I:Q").ColumnWidth = 10


def add_chart(ws, src, kind=COL_CLUSTER, title=None, plot_by=None):
    p = ws.Range(PLACE)
    co = ws.ChartObjects().Add(p.Left, p.Top, p.Width, p.Height)
    ch = co.Chart
    ch.ChartType = kind
    if plot_by:
        ch.SetSourceData(ws.Range(src), plot_by)
    else:
        ch.SetSourceData(ws.Range(src))
    if title:
        ch.HasTitle = True
        ch.ChartTitle.Text = title
    return ch


def build43(ws):
    build_table(ws, 43)


def build44(ws):
    build_table(ws, 44)
    add_chart(ws, "A2:D6", COL_CLUSTER, "지점별 분기 매출")


def build45(ws):
    build_table(ws, 45)
    add_chart(ws, "A2:E6", COL_CLUSTER, "지점별 분기 매출", BY_COLS)
    ws.Rows(6).Hidden = True


BUILD = {"q43": build43, "q44": build44, "q45": build45}


def build_problem_sheet(ws):
    ws.Range("A1").Value = LESSON
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = NOTICE
    ws.Range("A2").Font.Color = 0x3030C0
    line = 4
    for n, t in enumerate(TABLES, start=FIRST_N):
        ws.Range(f"A{line}").Value = f"{n}. ({t['level']}) '{t['sheet']}' 시트 — {t['text']}"
        ws.Range(f"A{line + 1}").Value = f"   ▶ {t['use']}"
        line += 3
    ws.Range(f"A{line}").Value = f"풀이 · 실측 값 · 자주 틀리는 곳: https://www.coding-now.com/blog/excel ({LESSON_NO})"
    ws.Columns("A").ColumnWidth = 120


# ── 고치기(정답 순서) ─────────────────────────────
def add_series(ws, ch, name_cell, values):
    s = ch.SeriesCollection().NewSeries()
    s.Name = f"='{ws.Name}'!${name_cell[0]}${name_cell[1:]}"
    s.Values = ws.Range(values)
    s.XValues = ws.Range("A3:A6")
    return s


def series_by_name(ch, name):
    for i in range(1, ch.SeriesCollection().Count + 1):
        if ch.SeriesCollection(i).Name == name:
            return ch.SeriesCollection(i)
    return None


def fix44(ws, ch, steps=("q4", "rate", "axis", "title", "label")):
    if "q4" in steps:
        add_series(ws, ch, "E2", "E3:E6")
    if "rate" in steps:
        s = add_series(ws, ch, "G2", "G3:G6")
        s.ChartType = LINE_MARK
        s.AxisGroup = SECONDARY
    if "axis" in steps:
        ax = ch.Axes(VAL, PRIMARY)
        ax.MinimumScale, ax.MaximumScale, ax.MajorUnit = 0, 450, 150
    if "title" in steps:
        ch.HasTitle = True
        ch.ChartTitle.Text = "지점별 분기 매출과 달성률"
        ch.HasLegend = True
        ch.Legend.Position = LEGEND_BOTTOM
    if "label" in steps:
        s4 = series_by_name(ch, "4분기")
        s4.HasDataLabels = True
        s4.DataLabels().ShowValue = True


def settle(ch):
    """단계마다 계열 식을 한 번 읽는다. 코드로 지운 뒤 읽지 않고 바로 행/열 전환하면 엑셀이 지우기 전 범위(B2:E2)로 전환한 적이 있다
    (12/9 실측 — 사이에 읽으면 화면에서 하듯 C2:E2). 사람이 리본으로 할 때는 단계마다 차트가 다시 그려지므로 읽는 쪽이 맞다."""
    return [ch.SeriesCollection(i).Formula for i in range(1, ch.SeriesCollection().Count + 1)]


def fix45(ch, delete=True, switch=True, kind=COL_STACK, show_hidden=True):
    if delete:
        series_by_name(ch, "1분기").Delete()
        settle(ch)
    if switch:
        ch.PlotBy = BY_ROWS
        settle(ch)
    if kind:
        ch.ChartType = kind
        settle(ch)
    if show_hidden:
        ch.PlotVisibleOnly = False
        settle(ch)


# ── 읽기 ─────────────────────────────
def safe(fn, default=None):
    try:
        return fn()
    except pywintypes.com_error:
        return default


def axis_info(ch, group=PRIMARY):
    ax = safe(lambda: ch.Axes(VAL, group))
    if ax is None:
        return None
    return {"min": ax.MinimumScale, "max": ax.MaximumScale, "major": ax.MajorUnit,
            "min_auto": bool(ax.MinimumScaleIsAuto), "max_auto": bool(ax.MaximumScaleIsAuto),
            "format": safe(lambda: ax.TickLabels.NumberFormat)}


def info(ch):
    ch.Refresh()
    ser = []
    for i in range(1, ch.SeriesCollection().Count + 1):
        s = ch.SeriesCollection(i)
        item = {"name": s.Name, "formula": s.Formula, "type": s.ChartType, "axis": s.AxisGroup,
                "values": list(s.Values or ()), "labels": bool(s.HasDataLabels)}
        if s.HasDataLabels:
            item["label_text"] = [s.Points(j).DataLabel.Text for j in range(1, s.Points().Count + 1)]
        ser.append(item)
    cats = list(safe(lambda: ch.SeriesCollection(1).XValues, ()) or ())
    return {"type": ch.ChartType, "plot_by": ch.PlotBy, "visible_only": bool(ch.PlotVisibleOnly),
            "title": safe(lambda: ch.ChartTitle.Text) if ch.HasTitle else None,
            "legend": safe(lambda: ch.Legend.Position) if ch.HasLegend else None,
            "series": ser, "categories": cats, "axis1": axis_info(ch, PRIMARY), "axis2": axis_info(ch, SECONDARY),
            "plot_inside": [round(ch.PlotArea.InsideLeft, 1), round(ch.PlotArea.InsideTop, 1),
                            round(ch.PlotArea.InsideWidth, 1), round(ch.PlotArea.InsideHeight, 1)]}


def pt_box(o):
    return [o.Left, o.Top, o.Left + o.Width, o.Top + o.Height]


def point_boxes(ch, s):
    return [[round(v, 1) for v in pt_box(s.Points(j))] for j in range(1, s.Points().Count + 1)]


def union(boxes, pad=4):
    return [min(b[0] for b in boxes) - pad, min(b[1] for b in boxes) - pad, max(b[2] for b in boxes) + pad, max(b[3] for b in boxes) + pad]


def element(ch, what):
    """빨간 테두리 자리(차트 영역 기준 점 단위)."""
    kind, arg = (what, None) if isinstance(what, str) else what
    if kind == "title":
        return union([pt_box(ch.ChartTitle)], 3)
    if kind == "legend":
        return union([pt_box(ch.Legend)], 3)
    if kind == "vaxis":
        return union([pt_box(ch.Axes(VAL, PRIMARY))], 3)
    if kind == "vaxis2":
        return union([pt_box(ch.Axes(VAL, SECONDARY))], 3)
    if kind == "caxis":
        return union([pt_box(ch.Axes(CAT, PRIMARY))], 3)
    if kind == "plot":
        p = ch.PlotArea
        return [p.InsideLeft, p.InsideTop, p.InsideLeft + p.InsideWidth, p.InsideTop + p.InsideHeight]
    if kind == "point":
        sname, j = arg
        return union([pt_box(series_by_name(ch, sname).Points(j))], 5)
    s = series_by_name(ch, arg) if isinstance(arg, str) else ch.SeriesCollection(arg)
    if kind == "series":
        return union([pt_box(s.Points(j)) for j in range(1, s.Points().Count + 1)], 5)
    if kind == "labels":
        return union([pt_box(s.Points(j).DataLabel) for j in range(1, s.Points().Count + 1)], 3)
    raise ValueError(what)


def shot(ch, name, boxes=()):
    ch.Refresh()
    path = os.path.join(SHOTS, f"mid-15-{name}.png")
    ok = ch.Export(path)
    im = Image.open(path).convert("RGB")
    k = im.width / ch.ChartArea.Width
    dw = ImageDraw.Draw(im)
    drawn = []
    for b in boxes:
        x0, y0, x1, y1 = [round(v * k) for v in element(ch, b)]
        x0, y0, x1, y1 = max(x0, 1), max(y0, 1), min(x1, im.width - 2), min(y1, im.height - 2)
        dw.rectangle([x0, y0, x1, y1], outline=(220, 20, 20), width=3)
        drawn.append([x0, y0, x1, y1])
    im.save(path)
    return {"file": os.path.basename(path), "export_ok": bool(ok), "size": list(im.size), "boxes": drawn}


def err_text(e):
    return (e.excepinfo[2] if getattr(e, "excepinfo", None) and e.excepinfo[2] else str(e))[:300]


def front():
    try:
        return win32process.GetWindowThreadProcessId(win32gui.GetForegroundWindow())[1]
    except Exception:
        return None


R = {"run": datetime.datetime.now().isoformat(timespec="seconds"), "notice": NOTICE,
     "how": "코드로 실행(ChartObjects.Add · SetSourceData · NewSeries · ChartType · AxisGroup · Axes · PlotBy · PlotVisibleOnly) — 리본 · 대화 상자를 눌러 한 것이 아님",
     "problems": {}, "traps": {}, "shots": {}}
pythoncom.CoInitialize()
xl = win32.DispatchEx("Excel.Application")
try:
    xl.Visible = False
    xl.DisplayAlerts = False
    EXCEL_PID = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    R["excel"] = {"version": xl.Version, "build": xl.Build}
    R["front_before"] = front() == EXCEL_PID

    def new_book():
        wb = xl.Workbooks.Add()
        while wb.Worksheets.Count < 4:
            wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))
        wb.Worksheets(1).Name = "문제"
        build_problem_sheet(wb.Worksheets(1))
        for k, t in enumerate(TABLES):
            ws = wb.Worksheets(k + 2)
            ws.Name = t["sheet"]
            BUILD[t["key"]](ws)
        return wb

    paths = {f: os.path.join(HERE, f) for f in ("실습.xlsx", "정답.xlsx")}
    for p in paths.values():
        if os.path.exists(p):
            os.remove(p)

    wb = new_book()
    R["practice"] = {"q44_before": info(wb.Worksheets(T44["sheet"]).ChartObjects(1).Chart),
                     "q45_before": info(wb.Worksheets(T45["sheet"]).ChartObjects(1).Chart)}
    R["shots"]["q44_before"] = shot(wb.Worksheets(T44["sheet"]).ChartObjects(1).Chart, "q44-before")
    R["shots"]["q45_before"] = shot(wb.Worksheets(T45["sheet"]).ChartObjects(1).Chart, "q45-before", ["caxis"])
    wb.Worksheets(1).Activate()
    author(wb)
    wb.SaveAs(paths["실습.xlsx"], 51)
    wb.Close(False)

    wb = new_book()
    ws = wb.Worksheets(T43["sheet"])
    ch = add_chart(ws, "A2:D6", COL_CLUSTER, "지점별 분기 매출")
    co = ws.ChartObjects(1)
    R["problems"]["q43"] = {"text": T43["text"], "chart": info(ch), "place": [co.TopLeftCell.Address, co.BottomRightCell.Address]}
    R["shots"]["q43_result"] = shot(ch, "q43-result", ["title", "legend"])
    ws = wb.Worksheets(T44["sheet"])
    ch = ws.ChartObjects(1).Chart
    fix44(ws, ch)
    R["problems"]["q44"] = {"text": T44["text"], "chart": info(ch),
                            "rate_points": point_boxes(ch, series_by_name(ch, "달성률")),
                            "q4_points": point_boxes(ch, series_by_name(ch, "4분기"))}
    R["shots"]["q44_result"] = shot(ch, "q44-result", [("series", "달성률"), "vaxis2"])
    ws = wb.Worksheets(T45["sheet"])
    ch = ws.ChartObjects(1).Chart
    steps = {}
    series_by_name(ch, "1분기").Delete()
    steps["1_delete"] = info(ch)
    ch.PlotBy = BY_ROWS
    steps["2_switch"] = info(ch)
    ch.ChartType = COL_STACK
    steps["3_stack"] = info(ch)
    ch.PlotVisibleOnly = False
    steps["4_show_hidden"] = info(ch)
    R["problems"]["q45"] = {"text": T45["text"], "steps": steps, "row6_hidden": bool(ws.Rows(6).Hidden)}
    R["shots"]["q45_result"] = shot(ch, "q45-result", ["caxis", "legend"])
    wb.Worksheets("문제").Activate()
    author(wb)
    wb.SaveAs(paths["정답.xlsx"], 51)
    wb.Close(False)
    for p in paths.values():
        fix_package(p)
        R.setdefault("package", {})[os.path.basename(p)] = package_info(p)

    tmp_pr = os.path.join(TMP, "pr.xlsx")
    shutil.copy(paths["실습.xlsx"], tmp_pr)
    tmp_ans = os.path.join(TMP, "ans.xlsx")
    shutil.copy(paths["정답.xlsx"], tmp_ans)
    wb = xl.Workbooks.Open(tmp_ans)
    R["reopened"] = {t["key"]: info(wb.Worksheets(t["sheet"]).ChartObjects(1).Chart) for t in TABLES}
    wb.Close(False)

    def trap(key, table, why, fn):
        book = xl.Workbooks.Open(tmp_pr)
        sheet = book.Worksheets(table["sheet"])
        item = {"why": why}
        try:
            fn(sheet, item)
        except pywintypes.com_error as e:
            item["rejected"] = err_text(e)
        R["traps"][key] = item
        book.Close(False)

    # 43 ─────────────────────────────
    def t43_total(w, item):
        ch = add_chart(w, "A2:D7", COL_CLUSTER, "지점별 분기 매출")
        item["chart"] = info(ch)
        item["shot"] = shot(ch, "trap-total", [("point", ("1분기", 5)), ("point", ("2분기", 5)), ("point", ("3분기", 5)), "vaxis"])

    def t43_nohead(w, item):
        ch = add_chart(w, "B3:D6", COL_CLUSTER)
        item["chart"] = info(ch)
        item["shot"] = shot(ch, "trap-nohead", ["legend", "caxis"])

    def t43_bar(w, item):
        ch = add_chart(w, "A2:D6", BAR_CLUSTER, "지점별 분기 매출")
        s = ch.SeriesCollection(1)
        item["chart"] = info(ch)
        item["seoul_top"], item["gwangju_top"] = round(s.Points(1).Top, 1), round(s.Points(4).Top, 1)
        item["shot"] = shot(ch, "trap-bar-order", ["caxis"])
        ax = ch.Axes(CAT, PRIMARY)
        ax.ReversePlotOrder = True
        item["reversed"] = {"seoul_top": round(s.Points(1).Top, 1), "gwangju_top": round(s.Points(4).Top, 1),
                            "value_axis_top": round(ch.Axes(VAL, PRIMARY).Top, 1), "plot_top": round(ch.PlotArea.InsideTop, 1)}
        item["shot_reversed"] = shot(ch, "trap-bar-reversed", ["caxis", "vaxis"])
        ax.Crosses = 2  # xlMaximum — 값 축을 아래로
        item["crosses_max"] = {"value_axis_top": round(ch.Axes(VAL, PRIMARY).Top, 1),
                               "plot_bottom": round(ch.PlotArea.InsideTop + ch.PlotArea.InsideHeight, 1)}
        item["shot_fixed"] = shot(ch, "trap-bar-fixed", ["caxis", "vaxis"])

    # 44 ─────────────────────────────
    def t44_primary(w, item):
        ch = w.ChartObjects(1).Chart
        add_series(w, ch, "E2", "E3:E6")
        add_series(w, ch, "G2", "G3:G6")
        item["chart"] = info(ch)
        item["rate_points"] = point_boxes(ch, series_by_name(ch, "달성률"))
        item["shot"] = shot(ch, "trap-rate-primary", [("series", "달성률")])

    def t44_line_primary(w, item):
        ch = w.ChartObjects(1).Chart
        add_series(w, ch, "E2", "E3:E6")
        s = add_series(w, ch, "G2", "G3:G6")
        s.ChartType = LINE_MARK
        item["chart"] = info(ch)
        item["rate_points"] = point_boxes(ch, s)
        item["shot"] = shot(ch, "trap-rate-line-primary", [("series", "달성률")])

    def t44_whole(w, item):
        ch = w.ChartObjects(1).Chart
        add_series(w, ch, "E2", "E3:E6")
        add_series(w, ch, "G2", "G3:G6")
        ch.ChartType = LINE_MARK
        item["chart"] = info(ch)
        item["shot"] = shot(ch, "trap-whole-type", ["plot"])

    def t44_max400(w, item):
        ch = w.ChartObjects(1).Chart
        fix44(w, ch)
        ax = ch.Axes(VAL, PRIMARY)
        ax.MaximumScale, ax.MajorUnit = 400, 100
        s4 = series_by_name(ch, "4분기")
        item["chart"] = info(ch)
        item["seoul_q4"] = {"value": s4.Values[0], "point": [round(v, 1) for v in pt_box(s4.Points(1))],
                            "plot_top": round(ch.PlotArea.InsideTop, 1), "label": s4.Points(1).DataLabel.Text}
        item["shot"] = shot(ch, "trap-max400", [("point", ("4분기", 1)), "vaxis"])

    def t44_rate_auto(w, item):
        ch = w.ChartObjects(1).Chart
        fix44(w, ch)
        item["axis2"] = axis_info(ch, SECONDARY)

    # 45 ─────────────────────────────
    def t45_hidden(w, item):
        ch = w.ChartObjects(1).Chart
        fix45(ch, show_hidden=False)
        item["chart"] = info(ch)
        item["shot"] = shot(ch, "trap-hidden", ["legend"])

    def t45_switch_first(w, item):
        ch = w.ChartObjects(1).Chart
        ch.PlotBy = BY_ROWS
        item["after_switch"] = info(ch)
        item["series_named_1q"] = series_by_name(ch, "1분기") is not None

    def t45_default(w, item):
        ch = add_chart(w, "A2:E6", COL_CLUSTER)
        item["auto"] = info(ch)

    def t45_100(w, item):
        ch = w.ChartObjects(1).Chart
        fix45(ch, kind=COL_STACK100)
        item["chart"] = info(ch)
        item["shot"] = shot(ch, "trap-stack100", ["vaxis"])

    trap("q43_total", T43, "합계 줄(7행)까지 골라 차트를 만듦", t43_total)
    trap("q43_nohead", T43, "머리글(2행 · A열) 빼고 B3:D6 만 골라 차트를 만듦", t43_nohead)
    trap("q43_bar", T43, "같은 범위로 '묶은 가로 막대형' — 지점 순서", t43_bar)
    trap("q44_primary", T44, "달성률 계열을 추가만 하고 종류 · 축을 안 바꿈(기본 축 막대)", t44_primary)
    trap("q44_line_primary", T44, "달성률을 꺾은선으로만 바꾸고 보조 축은 안 함", t44_line_primary)
    trap("q44_whole", T44, "달성률 계열이 아니라 차트 전체 종류를 '표식이 있는 꺾은선형'으로 바꿈", t44_whole)
    trap("q44_max400", T44, "최대값을 데이터(서울 4분기 410)보다 작은 400 으로", t44_max400)
    trap("q44_rate_auto", T44, "보조 축을 자동으로 두면 범위가 어떻게 잡히나", t44_rate_auto)
    trap("q45_hidden", T45, "숨긴 행 표시를 안 함(①~③만)", t45_hidden)
    trap("q45_switch_first", T45, "1분기 계열을 지우기 전에 행/열 전환부터", t45_switch_first)
    trap("q45_default", T45, "지점 4 × 분기 4(같은 수)인 A2:E6 으로 그냥 만들면 계열을 어느 쪽으로 잡나(6행 숨김 그대로)", t45_default)
    trap("q45_100", T45, "누적 대신 '100% 기준 누적 세로 막대형'", t45_100)
    R["front_after"] = front() == EXCEL_PID
finally:
    xl.Quit()
    shutil.rmtree(TMP, ignore_errors=True)

with open(os.path.join(HERE, "measure.json"), "w", encoding="utf-8") as f:
    json.dump(R, f, ensure_ascii=False, indent=1, default=str)
print("ok", R["excel"], "front", R["front_before"], R["front_after"], "traps", {k: ("rejected" in v) for k, v in R["traps"].items()})
