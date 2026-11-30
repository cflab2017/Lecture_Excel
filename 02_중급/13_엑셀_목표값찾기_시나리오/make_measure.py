"""엑셀 중급 13강 — 목표값 찾기 · 시나리오(컴활 2급 실기 분석작업 유형 연습).
문제 · 데이터 · 문장은 모두 컴활 2급 실기 출제기준에 맞춰 새로 만든 실전 연습 문제다. 이름 · 숫자는 지어낸 것.

하는 일
1. 실습.xlsx(문제 시트 + 분석작업-37 · 38 · 39 시트) · 정답.xlsx(목표값 찾기를 마친 값 + 시나리오 2개 + '시나리오 요약' 시트) 만들기
   — 작성자 · 마지막 저장자 · 시나리오를 만든 사람 모두 CODINGNOW
2. 이 PC 엑셀에서 목표값 찾기(Range.GoalSeek) · 시나리오(Scenarios.Add · Show · CreateSummary)를 실행하고 칸의 값을 그대로 읽는다
3. 자주 틀리는 것(값을 바꿀 셀을 다른 칸으로 · 수식 셀에 값 칸 · 변화 한도값 0.001 · 65% 대신 65 · 이름 정의 안 함 ·
   표시 뒤 원래 값 · 요약 뒤 원본 바꿈 · 변경 셀에 수식 · 설명 칸의 만든 사람)도 같은 자리에서 — 저장하지 않는 사본에서
4. 그림: 범위를 PDF 로 내보내(행 · 열 머리글 · 눈금선 포함) pymupdf 로 그림 → 볼 곳에 빨간 테두리 → shots/*.png

엑셀은 따로 띄워(DispatchEx) 숨긴 채(Visible=False) 쓴다. 창을 앞으로 가져오기 · 키 보내기 · 클립보드 · 화면 캡처를 쓰지 않는다
(content_hub 공용 규칙 '바탕화면 · 포커스', 2026-11-12). 그래서 '목표값 찾기' · '시나리오 관리자' 대화 상자 화면은 없다.
변화 한도값(Application.MaxChange)은 잴 때만 바꾸고 파일을 저장하기 전에 0.001 로 되돌린다(통합 문서에 같이 저장되는 설정이라).
설명 칸에 엑셀이 넣는 만든 사람(이 PC 사용자 이름)은 measure.json 에 적지 않고 '(사용자 이름)'으로 바꿔 적는다.
결과: 실습.xlsx · 정답.xlsx · measure.json · shots/*.png (shots 는 저장소에 올리지 않음)
실행: python make_measure.py   (pywin32 · pymupdf · pillow)"""
import datetime
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile

import fitz
import pythoncom
import pywintypes
import win32com.client as win32
import win32gui
import win32process
from PIL import Image, ImageDraw

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
SHOTS = os.path.join(HERE, "shots")
TMP = tempfile.mkdtemp(prefix="xl_mid13_")
os.makedirs(SHOTS, exist_ok=True)
NOTICE = "※ 컴활 2급 실기 출제기준에 맞춰 새로 만든 실전 연습 문제입니다. 이름 · 숫자는 모두 가상입니다."
WHO = "CODINGNOW"
DEFAULT_CHANGE = 0.001
FINE_CHANGE = 0.0000001
SUMMARY, PIVOT_SUMMARY = 1, -4148  # xlStandardSummary · xlSummaryPivotTable
SUM_NAME = "시나리오 요약"

T37 = dict(
    key="q37", sheet="분석작업-37", level="기본", title="[표37] 겨울 소품 판매", head=["상품", "단가", "판매량", "판매금액"],
    rows=[["우산", 9000, 60], ["장갑", 7000, 50], ["텀블러", 15000, 20], ["머그컵", 8000, 45], ["양말", 3000, 80]],
    area="A1:D8",
    text="목표값 찾기 기능을 이용하여 [표37]에서 판매금액 합계[D8]가 2,000,000 이 되려면 텀블러의 판매량[C5]이 얼마가 되어야 하는지 계산하시오.",
    use="데이터 → 가상 분석 → 목표값 찾기 → 수식 셀 D8 · 찾는 값 2000000 · 값을 바꿀 셀 C5 → 확인",
)
T38 = dict(
    key="q38", sheet="분석작업-38", level="응용", title="[표38] 문구 할인 행사", head=["상품", "정가", "판매량", "판매금액", "이익"],
    rows=[["다이어리", 12000, 45], ["필통", 8000, 60], ["메모지", 3000, 180], ["만년필", 24000, 15], ["스티커", 2000, 140]],
    area="A1:E12",
    text="[표38]에서 할인율[B11]과 원가율[B12]이 다음과 같이 바뀔 때 이익합계[E8]가 어떻게 달라지는지 시나리오를 작성하시오. "
         "▶ [B11] 셀은 '할인율', [B12] 셀은 '원가율', [E8] 셀은 '이익합계'로 이름을 정의하시오. "
         "▶ 시나리오 이름 '할인확대' : 할인율 20%, 원가율 55% ▶ 시나리오 이름 '할인축소' : 할인율 5%, 원가율 62% "
         "▶ '시나리오 요약' 시트는 '분석작업-38' 시트 바로 앞에 있도록 하시오.",
    use="이름 상자에서 이름 3개 정의 → 데이터 → 가상 분석 → 시나리오 관리자 → 추가(이름 · 변경 셀 B11:B12 · 값 0.2 와 0.55 / 0.05 와 0.62) 두 번 → 요약 → 시나리오 요약 · 결과 셀 E8",
)
T39 = dict(
    key="q39", sheet="분석작업-39", level="함정", title="[표39] 카페 메뉴 이익률", head=["메뉴", "판매가", "재료비", "판매량"],
    rows=[["아메리카노", 4000, 1000, 100], ["카페라떼", 5000, 1900, 80], ["샌드위치", 5000, 3000, 40], ["쿠키", 2500, 800, 60]],
    area="A1:D11",
    text="목표값 찾기 기능을 이용하여 [표39]에서 이익률[B11]이 65%가 되려면 샌드위치의 판매가[B5]가 얼마가 되어야 하는지 계산하시오. "
         "▶ 먼저 엑셀 옵션의 '변화 한도값'을 0.0000001 로 바꾸고, 계산이 끝나면 0.001 로 되돌리시오.",
    use="파일 → 옵션 → 수식 → 변화 한도값 0.0000001 → 데이터 → 가상 분석 → 목표값 찾기 → 수식 셀 B11 · 찾는 값 0.65 · 값을 바꿀 셀 B5 → 확인 → 변화 한도값 0.001",
)
TABLES = [T37, T38, T39]
FIRST_N = 37
LESSON = "엑셀 중급 13강 — 목표값 찾기 · 시나리오 (컴활 2급 실기 분석작업 유형 연습)"
LESSON_NO = "엑셀 중급 13강"
SCEN = [("할인확대", (0.20, 0.55)), ("할인축소", (0.05, 0.62))]
NAMES = [("할인율", "$B$11"), ("원가율", "$B$12"), ("이익합계", "$E$8")]


def author(wb):
    for k in ("Author", "Last Author"):
        wb.BuiltinDocumentProperties(k).Value = WHO


def fix_package(path):
    """저장하면 엑셀이 '마지막 수정한 사람'과 시나리오의 user 를 이 PC 사용자 이름으로 쓴다 → 파일 안 xml 을 직접 CODINGNOW 로."""
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "docProps/core.xml":
                s = data.decode("utf-8")
                for tag in ("dc:creator", "cp:lastModifiedBy"):
                    s = re.sub(f"<{tag}>[^<]*</{tag}>", f"<{tag}>{WHO}</{tag}>", s)
                data = s.encode("utf-8")
            elif info.filename.startswith("xl/worksheets/sheet"):
                s = data.decode("utf-8")
                if "<scenario " in s:
                    s = re.sub(r'(<scenario [^>]*?\buser=")[^"]*(")', rf"\g<1>{WHO}\g<2>", s)
                    data = s.encode("utf-8")
            zout.writestr(info, data, compress_type=info.compress_type)
    shutil.move(tmp, path)


def package_info(path):
    """작성자 · 시나리오 만든 사람 · 저장된 계산 설정(calcPr) 확인용"""
    out = {}
    with zipfile.ZipFile(path) as z:
        s = z.read("docProps/core.xml").decode("utf-8")
        for tag in ("dc:creator", "cp:lastModifiedBy"):
            out[tag] = (re.search(f"<{tag}>([^<]*)</{tag}>", s) or [None, None])[1]
        out["calcPr"] = (re.search(r"<calcPr[^>]*>", z.read("xl/workbook.xml").decode("utf-8")) or [""])[0]
        out["scenario_tags"] = [m for n in z.namelist() if n.startswith("xl/worksheets/sheet")
                                for m in re.findall(r"<scenario [^>]*>", z.read(n).decode("utf-8"))]
    return out


def frame(ws, t, last_col):
    ws.Range("A1").Value = t["title"]
    ws.Range("A1").Font.Bold = True
    hdr = ws.Range(f"A2:{last_col}2")
    hdr.Value = (tuple(t["head"]),)
    hdr.Font.Bold = True
    hdr.Interior.Color = 0xEADBC8
    hdr.HorizontalAlignment = -4108
    for i, row in enumerate(t["rows"]):
        for j, v in enumerate(row):
            ws.Cells(3 + i, 1 + j).Value2 = v
    for col, w in zip("ABCDEF", (16, 13, 13, 14, 14, 13)):
        ws.Columns(col).ColumnWidth = w


def total_row(ws, r, last_col):
    ws.Range(f"A{r}").Value2 = "합계"
    ws.Range(f"A{r}").HorizontalAlignment = -4108
    ws.Range(f"A{r}:{last_col}{r}").Font.Bold = True


def build37(ws):
    frame(ws, T37, "D")
    for r in range(3, 8):
        ws.Range(f"D{r}").Formula = f"=B{r}*C{r}"
    total_row(ws, 8, "D")
    ws.Range("D8").Formula = "=SUM(D3:D7)"
    ws.Range("A2:D8").Borders.LineStyle = 1
    ws.Range("B3:B7").NumberFormat = "#,##0"
    ws.Range("D3:D8").NumberFormat = "#,##0"


def build38(ws):
    frame(ws, T38, "E")
    for r in range(3, 8):
        ws.Range(f"D{r}").Formula = f"=B{r}*C{r}*(1-$B$11)"
        ws.Range(f"E{r}").Formula = f"=D{r}-B{r}*C{r}*$B$12"
    total_row(ws, 8, "E")
    ws.Range("D8").Formula = "=SUM(D3:D7)"
    ws.Range("E8").Formula = "=SUM(E3:E7)"
    ws.Range("A2:E8").Borders.LineStyle = 1
    ws.Range("B3:B7").NumberFormat = "#,##0"
    ws.Range("D3:E8").NumberFormat = "#,##0"
    for r, (label, v) in enumerate((("할인율", 0.1), ("원가율", 0.6)), start=11):
        ws.Range(f"A{r}").Value2 = label
        ws.Range(f"B{r}").Value2 = v
    ws.Range("B11:B12").NumberFormat = "0%"
    ws.Range("A11:B12").Borders.LineStyle = 1
    ws.Range("A11:A12").HorizontalAlignment = -4108


def build39(ws):
    frame(ws, T39, "D")
    ws.Range("A2:D6").Borders.LineStyle = 1
    ws.Range("B3:C6").NumberFormat = "#,##0"
    for r, (label, f) in enumerate((("총매출", "=SUMPRODUCT(B3:B6,D3:D6)"), ("총재료비", "=SUMPRODUCT(C3:C6,D3:D6)"), ("이익률", "=(B9-B10)/B9")), start=9):
        ws.Range(f"A{r}").Value2 = label
        ws.Range(f"B{r}").Formula = f
    ws.Range("B9:B10").NumberFormat = "#,##0"
    ws.Range("B11").NumberFormat = "0.0%"
    ws.Range("A9:B11").Borders.LineStyle = 1
    ws.Range("A9:A11").HorizontalAlignment = -4108


BUILD = {"q37": build37, "q38": build38, "q39": build39}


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


def define_names(wb, ws):
    for n, a in NAMES:
        wb.Names.Add(n, f"='{ws.Name}'!{a}")


def add_scenarios(ws, comment=WHO):
    for name, vals in SCEN:
        if comment is None:
            ws.Scenarios().Add(name, ws.Range("B11:B12"), vals)
        else:
            ws.Scenarios().Add(name, ws.Range("B11:B12"), vals, comment)


def dump(ws):
    ur = ws.UsedRange
    r1, c1 = ur.Row + ur.Rows.Count - 1, ur.Column + ur.Columns.Count - 1
    return [{"r": r, "hidden": bool(ws.Rows(r).Hidden), "text": [ws.Cells(r, c).Text for c in range(1, c1 + 1)]} for r in range(1, r1 + 1)]


# ── 그림: 범위 → PDF → PNG (8~12강과 같은 방식 · 숨은 행은 빼고 셈) ───────────
def merge(v, tol=1.2):
    out = []
    for x in v:
        if not out or x - out[-1] > tol:
            out.append(x)
    return out


def front():
    """지금 맨 앞 창 — 종류와 '내 엑셀의 창인가'만 바로 적는다(다른 프로그램 이름 · 제목은 적지 않음).
    예전에는 나중에 창 종류만 봐서, 잠깐 떴다 닫힌 대화 상자(#32770)가 엑셀 것인지 알 수 없었다(11/30)."""
    h = win32gui.GetForegroundWindow()
    if not h:
        return None
    try:
        return {"h": h, "class": win32gui.GetClassName(h), "my_excel": win32process.GetWindowThreadProcessId(h)[1] == EXCEL_PID}
    except Exception:  # noqa: BLE001
        return {"h": h, "class": "(닫힘)", "my_excel": None}


def export(ws, rng, name, boxes=()):
    fg_before = front()
    ps = ws.PageSetup
    ps.PrintArea = rng
    ps.PrintHeadings = True
    ps.PrintGridlines = True
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = 1
    for m in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin"):
        setattr(ps, m, 14)
    pdf = os.path.join(TMP, name + ".pdf")
    ws.ExportAsFixedFormat(0, pdf)
    fg_after = front()
    doc = fitz.open(pdf)
    page = doc[0]
    xs, ys = set(), set()
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p1.x - p2.x) < 0.5:
                    xs.add(round(p1.x, 1))
                elif abs(p1.y - p2.y) < 0.5:
                    ys.add(round(p1.y, 1))
            elif it[0] == "re":
                r = it[1]
                xs.update({round(r.x0, 1), round(r.x1, 1)})
                ys.update({round(r.y0, 1), round(r.y1, 1)})
    xs, ys = merge(sorted(xs)), merge(sorted(ys))
    z = 2.0
    pix = page.get_pixmap(matrix=fitz.Matrix(z, z))
    im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    area = ws.Range(rng)
    row0, col0 = area.Row, area.Column
    rows = [r for r in range(row0, row0 + area.Rows.Count) if not ws.Rows(r).Hidden]
    cols = list(range(col0, col0 + area.Columns.Count))
    if boxes:
        # 선을 세지 않고 엑셀의 행 높이 · 열 너비 비율로 자리를 잡는다 — 요약 시트는 숨은 행(4행)과 굵은 테두리 때문에
        # 선 개수가 어긋나 빨간 테두리가 한 줄 아래로 갔었다(11/30). 머리글 칸 다음 선(xs[1] · ys[1])에서 끝 선까지를 나눈다.
        def spread(start, end, sizes):
            out, acc, total = [start], 0.0, sum(sizes)
            for s_ in sizes:
                acc += s_
                out.append(start + (end - start) * acc / total)
            return out
        colx = spread(xs[1], xs[-1], [ws.Columns(c).Width for c in cols])
        rowy = spread(ys[1], ys[-1], [ws.Rows(r).Height for r in rows])
        dw = ImageDraw.Draw(im)
        for b in boxes:
            br = ws.Range(b)
            c0, c1 = br.Column - col0, br.Column - col0 + br.Columns.Count
            r0 = rows.index(br.Row)
            r1 = rows.index(br.Row + br.Rows.Count - 1) + 1
            dw.rectangle((colx[c0] * z - 3, rowy[r0] * z - 3, colx[c1] * z + 3, rowy[r1] * z + 3), outline=(220, 30, 30), width=4)
    im = im.crop((int(max(0, xs[0] * z - 12)), int(max(0, ys[0] * z - 12)), int(min(im.width, xs[-1] * z + 12)), int(min(im.height, ys[-1] * z + 12))))
    im.save(os.path.join(SHOTS, name + ".png"))
    doc.close()
    mine = [f["my_excel"] for f in (fg_before, fg_after) if f]
    return {"png": "shots/" + name + ".png", "size": im.size,
            "foreground_changed": (fg_before or {}).get("h") != (fg_after or {}).get("h"), "my_excel_in_front": any(m for m in mine)}


def err_text(e):
    return (e.excepinfo[2] if getattr(e, "excepinfo", None) and e.excepinfo[2] else str(e))[:300]


R = {"run": datetime.datetime.now().isoformat(timespec="seconds"), "notice": NOTICE,
     "how": "코드로 실행(Range.GoalSeek · Scenarios.Add / Show / CreateSummary) — 대화 상자를 눌러 한 것이 아님",
     "problems": {}, "traps": {}, "shots": {}}
pythoncom.CoInitialize()
xl = win32.DispatchEx("Excel.Application")
try:
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    EXCEL_PID = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    user_name = xl.UserName

    def mask(s):
        return s.replace(user_name, "(사용자 이름)") if user_name else s

    tmp_book = xl.Workbooks.Add()
    R["excel"] = {"version": xl.Version, "build": xl.Build, "max_change_default": xl.MaxChange, "max_iterations_default": xl.MaxIterations,
                  "iteration_on": bool(xl.Iteration)}
    tmp_book.Close(False)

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

    # 실습 — 표만
    wb = new_book()
    wb.Worksheets(1).Activate()
    author(wb)
    xl.MaxChange = DEFAULT_CHANGE
    wb.SaveAs(paths["실습.xlsx"], 51)
    wb.Close(False)

    # 정답 — 목표값 찾기 · 이름 · 시나리오 · 요약
    wb = new_book()
    ws = wb.Worksheets(T37["sheet"])
    b37 = {"C5": ws.Range("C5").Value2, "D8": ws.Range("D8").Value2}
    ok = ws.Range("D8").GoalSeek(2000000, ws.Range("C5"))
    R["problems"]["q37"] = {"text": T37["text"], "before": b37, "returned": ok, "after": {"C5": ws.Range("C5").Value2, "D5": ws.Range("D5").Value2, "D8": ws.Range("D8").Value2},
                            "C5_has_formula": bool(ws.Range("C5").HasFormula)}
    ws = wb.Worksheets(T38["sheet"])
    define_names(wb, ws)
    ws.Activate()
    add_scenarios(ws)
    base38 = {"B11": ws.Range("B11").Text, "B12": ws.Range("B12").Text, "D8": ws.Range("D8").Text, "E8": ws.Range("E8").Text}
    ws.Scenarios().CreateSummary(SUMMARY, ws.Range("E8"))
    R["problems"]["q38"] = {"text": T38["text"], "base": base38, "sheets": [s.Name for s in wb.Worksheets], "summary": dump(wb.Worksheets(SUM_NAME))}
    ws = wb.Worksheets(T39["sheet"])
    b39 = {"B5": ws.Range("B5").Value2, "B11": ws.Range("B11").Value2, "B11_text": ws.Range("B11").Text}
    xl.MaxChange = FINE_CHANGE
    ok = ws.Range("B11").GoalSeek(0.65, ws.Range("B5"))
    R["problems"]["q39"] = {"text": T39["text"], "before": b39, "max_change": xl.MaxChange, "returned": ok,
                            "after": {"B5": ws.Range("B5").Value2, "B5_text": ws.Range("B5").Text, "B11": ws.Range("B11").Value2, "B11_text": ws.Range("B11").Text}}
    xl.MaxChange = DEFAULT_CHANGE
    wb.Worksheets("문제").Activate()
    author(wb)
    wb.SaveAs(paths["정답.xlsx"], 51)
    wb.Close(False)
    for p in paths.values():
        fix_package(p)

    tmp_ans, tmp_pr = os.path.join(TMP, "ans.xlsx"), os.path.join(TMP, "pr.xlsx")
    shutil.copy(paths["정답.xlsx"], tmp_ans)
    shutil.copy(paths["실습.xlsx"], tmp_pr)

    # 저장한 정답을 다시 열어 읽고 그림
    wb = xl.Workbooks.Open(tmp_ans)
    R["reopened"] = {"max_change": xl.MaxChange, "q37": [wb.Worksheets(T37["sheet"]).Range(c).Text for c in ("C5", "D8")],
                     "q39": [wb.Worksheets(T39["sheet"]).Range(c).Text for c in ("B5", "B11")],
                     "names": [(n.Name, n.RefersTo) for n in wb.Names], "sheets": [s.Name for s in wb.Worksheets],
                     "scenarios": [(s.Name, mask(s.Comment)) for s in wb.Worksheets(T38["sheet"]).Scenarios()]}
    R["shots"]["q37_result"] = export(wb.Worksheets(T37["sheet"]), T37["area"], "q37_result", ["C5", "D8"])
    R["shots"]["q39_result"] = export(wb.Worksheets(T39["sheet"]), T39["area"], "q39_result", ["B5", "B11"])
    s = wb.Worksheets(SUM_NAME)
    lines = dump(s)
    res = next(x["r"] for x in lines if "이익합계" in x["text"])
    R["shots"]["q38_summary"] = export(s, f"A1:G{lines[-1]['r']}", "q38_summary", [f"C{res - 3}:C{res - 2}", f"D{res}:F{res}"])
    wb.Close(False)

    def trap(key, table, why, fn):
        """실습 사본(표만 있음)을 매번 새로 열어 fn(wb, ws, item) — 저장하지 않음"""
        book = xl.Workbooks.Open(tmp_pr)
        sheet = book.Worksheets(table["sheet"])
        sheet.Activate()
        xl.MaxChange = DEFAULT_CHANGE
        item = {"why": why}
        try:
            fn(book, sheet, item)
        except pywintypes.com_error as e:
            item["rejected"] = err_text(e)
        xl.MaxChange = DEFAULT_CHANGE
        R["traps"][key] = item
        book.Close(False)

    # 37 ─────────────────────────────
    def t37_after(book, w, item):
        w.Range("D8").GoalSeek(2000000, w.Range("C5"))
        item["found"] = [w.Range("C5").Value2, w.Range("D8").Value2]
        w.Range("B5").Value2 = 16000
        item["after_B5_16000"] = [w.Range("C5").Value2, w.Range("D8").Value2]
    trap("q37_after", T37, "목표값을 찾은 뒤 텀블러 단가 B5 를 15,000 → 16,000", t37_after)

    def t37_wrong(book, w, item):
        item["returned"] = w.Range("D8").GoalSeek(2000000, w.Range("B5"))
        item["B5"], item["C5"], item["D8"] = w.Range("B5").Value2, w.Range("C5").Value2, w.Range("D8").Value2
        item["shot"] = export(w, T37["area"], "trap_q37_wrongcell", ["B5", "D8"])
    trap("q37_wrongcell", T37, "값을 바꿀 셀을 판매량 C5 가 아니라 단가 B5 로", t37_wrong)

    def t37_value(book, w, item):
        w.Range("C6").GoalSeek(2000000, w.Range("C5"))
    trap("q37_valuecell", T37, "수식 셀에 수식이 없는 값 칸(C6)", t37_value)

    def t37_formula(book, w, item):
        w.Range("D8").GoalSeek(2000000, w.Range("D5"))
    trap("q37_formulachange", T37, "값을 바꿀 셀에 수식이 든 칸(D5)", t37_formula)

    def t37_unrelated(book, w, item):
        item["returned"] = w.Range("D8").GoalSeek(2000000, w.Range("F1"))
        item["F1"], item["D8"] = w.Range("F1").Value2, w.Range("D8").Value2
    trap("q37_unrelated", T37, "값을 바꿀 셀이 합계와 이어지지 않은 빈 칸(F1)", t37_unrelated)

    # 38 ─────────────────────────────
    def t38_noname(book, w, item):
        add_scenarios(w)
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        sh = book.Worksheets(SUM_NAME)
        item["summary"] = dump(sh)
        rr = next(x["r"] for x in item["summary"] if "$E$8" in x["text"])
        item["shot"] = export(sh, f"A1:G{item['summary'][-1]['r']}", "trap_q38_noname", [f"C{rr - 3}:C{rr - 2}", f"C{rr}"])
    trap("q38_noname", T38, "이름을 정의하지 않고 요약", t38_noname)

    def t38_latename(book, w, item):
        add_scenarios(w)
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        define_names(book, w)
        item["old_summary_labels"] = [x["text"][2] for x in dump(book.Worksheets(SUM_NAME)) if x["text"][2]]
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        item["sheets"] = [x.Name for x in book.Worksheets]
        item["new_summary_labels"] = [x["text"][2] for x in dump(book.Worksheets(SUM_NAME + " 2")) if x["text"][2]]
    trap("q38_latename", T38, "요약을 만든 뒤에 이름을 정의하고 다시 요약", t38_latename)

    def t38_show(book, w, item):
        define_names(book, w)
        add_scenarios(w)
        item["before"] = [w.Range(c).Text for c in ("B11", "B12", "E8")]
        w.Scenarios("할인확대").Show()
        item["after_show"] = [w.Range(c).Text for c in ("B11", "B12", "E8")]
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        item["summary_after_show"] = [x["text"] for x in dump(book.Worksheets(SUM_NAME)) if x["text"][2] in ("할인율", "원가율", "이익합계")]
    trap("q38_show", T38, "할인확대를 표시한 뒤 시트의 값 · 그 상태로 요약", t38_show)

    def t38_snapshot(book, w, item):
        define_names(book, w)
        add_scenarios(w)
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        w.Range("C3").Value2 = 100
        item["sheet_E8"] = w.Range("E8").Text
        item["old_summary"] = [x["text"][2:6] for x in dump(book.Worksheets(SUM_NAME)) if x["text"][2] == "이익합계"]
        item["old_cell_has_formula"] = bool(book.Worksheets(SUM_NAME).Range("D9").HasFormula)
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        item["sheets"] = [x.Name for x in book.Worksheets]
        item["new_summary"] = [x["text"][2:6] for x in dump(book.Worksheets(SUM_NAME + " 2")) if x["text"][2] == "이익합계"]
    trap("q38_snapshot", T38, "요약을 만든 뒤 원본 C3 을 45 → 100, 그리고 다시 요약", t38_snapshot)

    def t38_percent(book, w, item):
        w.Scenarios().Add("잘못", w.Range("B11:B12"), (20, 55), WHO)
        w.Scenarios("잘못").Show()
        item["shown"] = [w.Range(c).Text for c in ("B11", "B12", "E8")]
    trap("q38_percent", T38, "값에 20% · 55% 대신 20 · 55 가 들어감(코드로)", t38_percent)

    def t38_formula(book, w, item):
        w.Range("B11").Formula = "=B12/6"
        item["formula_before"] = w.Range("B11").Formula
        w.Scenarios().Add("한번", w.Range("B11"), (0.2,), WHO)
        w.Scenarios("한번").Show()
        item["after_show"] = {"formula": str(w.Range("B11").Formula), "has_formula": bool(w.Range("B11").HasFormula)}
    trap("q38_formulacell", T38, "변경 셀에 수식이 있을 때 시나리오를 표시", t38_formula)

    def t38_comment(book, w, item):
        add_scenarios(w, comment=None)
        item["comment_default"] = [mask(x.Comment) for x in w.Scenarios()]
        w.Scenarios().CreateSummary(SUMMARY, w.Range("E8"))
        rows = dump(book.Worksheets(SUM_NAME))
        item["summary_row4"] = {"hidden": rows[3]["hidden"], "text": [mask(x) for x in rows[3]["text"]]}
    trap("q38_comment", T38, "설명 칸을 고치지 않음 — 엑셀이 넣는 글과 요약 4행", t38_comment)

    def t38_valueresult(book, w, item):
        add_scenarios(w)
        w.Scenarios().CreateSummary(SUMMARY, w.Range("B3"))
        item["summary"] = [x["text"][2:6] for x in dump(book.Worksheets(SUM_NAME)) if x["text"][2] == "$B$3"]
    trap("q38_valueresult", T38, "결과 셀을 시나리오와 상관없는 값 칸(B3)으로", t38_valueresult)

    def t38_pivot(book, w, item):
        define_names(book, w)
        add_scenarios(w)
        w.Scenarios().CreateSummary(PIVOT_SUMMARY, w.Range("E8"))
        item["sheets"] = [x.Name for x in book.Worksheets]
    trap("q38_pivot", T38, "보고서 종류를 시나리오 피벗 테이블 보고서로", t38_pivot)

    # 39 ─────────────────────────────
    def t39_default(book, w, item):
        item["starts"] = []
        for start in (5000, 5500, 4000, 6000):
            rec = {"start": start}
            for label, mc in (("기본 0.001", DEFAULT_CHANGE), ("0.0000001", FINE_CHANGE)):
                w.Range("B5").Value2 = start
                xl.MaxChange = mc
                ok = w.Range("B11").GoalSeek(0.65, w.Range("B5"))
                rec[label] = {"returned": ok, "B5": w.Range("B5").Value2, "B5_text": w.Range("B5").Text, "B11": w.Range("B11").Value2, "B11_text": w.Range("B11").Text}
            item["starts"].append(rec)
        xl.MaxChange = DEFAULT_CHANGE
        w.Range("B5").Value2 = 5000
        w.Range("B11").GoalSeek(0.65, w.Range("B5"))
        item["shot"] = export(w, T39["area"], "trap_q39_default", ["B5", "B11"])
        w.Range("B5").Value2 = 6250
        item["check_6250"] = {"B9": w.Range("B9").Value2, "B10": w.Range("B10").Value2, "B11": w.Range("B11").Value2}
    trap("q39_default", T39, "변화 한도값 0.001(기본) · 0.0000001 로 시작 판매가를 바꿔 가며 65% 찾기", t39_default)

    def t39_65(book, w, item):
        item["returned"] = w.Range("B11").GoalSeek(65, w.Range("B5"))
        item["B5"], item["B11"] = w.Range("B5").Value2, w.Range("B11").Value2
        item["texts"] = [w.Range("B5").Text, w.Range("B11").Text]
    trap("q39_65", T39, "찾는 값에 65% 대신 65", t39_65)

    wb = xl.Workbooks.Open(tmp_pr)
    for t in TABLES:
        R["shots"][f"{t['key']}_start"] = export(wb.Worksheets(t["sheet"]), t["area"], f"{t['key']}_start")
    wb.Close(False)
    R["file_props"] = {k: package_info(p) for k, p in paths.items()}
    # 이 PC 사용자 이름이 파일에 남았나 — 이름이 XML 속성 이름(user=)과 같을 수 있어 '값'만 본다
    people = [v for info in R["file_props"].values() for v in (info["dc:creator"], info["cp:lastModifiedBy"])]
    people += [v for info in R["file_props"].values() for tag in info["scenario_tags"] for v in re.findall(r'\b(?:user|comment)="([^"]*)"', tag)]
    R["people_in_files"] = sorted(set(people))
finally:
    xl.Quit()
    shutil.rmtree(TMP, ignore_errors=True)

with open(os.path.join(HERE, "measure.json"), "w", encoding="utf-8") as f:
    json.dump(R, f, ensure_ascii=False, indent=1, default=str)
print(json.dumps(R, ensure_ascii=False, indent=1, default=str))
