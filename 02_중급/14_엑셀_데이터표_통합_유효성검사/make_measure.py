"""엑셀 중급 14강 — 데이터 표 · 통합 · 데이터 유효성 검사(컴활 2급 실기 분석작업 · 기본작업 유형 연습).
문제 · 데이터 · 문장은 모두 컴활 2급 실기 출제기준에 맞춰 새로 만든 실전 연습 문제다. 이름 · 숫자는 지어낸 것.

하는 일
1. 실습.xlsx(문제 시트 + 분석작업-40 · 41 · 기본작업-42 시트) · 정답.xlsx(데이터 표 · 통합을 마친 값 + 유효성 검사 규칙) 만들기
   — 작성자 · 마지막 저장자 CODINGNOW
2. 이 PC 엑셀에서 데이터 표(Range.Table) · 통합(Range.Consolidate) · 데이터 유효성 검사(Validation.Add)를 실행하고 칸의 값을 그대로 읽는다
3. 자주 틀리는 것(행 · 열 입력 셀을 바꿔 넣음 · 표 안 한 칸 고치기 · 계산 옵션 「데이터 표만 수동」 · 모서리 수식 없음 /
   왼쪽 열 안 고름 · 한 칸만 골라 통합 · 레이블 띄어쓰기 · 와일드카드 · 원본 바꾼 뒤 · 같은 시트에 원본 연결 · 평균 /
   이미 있던 잘못된 값 · 정수와 소수점 · 목록 원본의 띄어쓰기 · 제목 글자 수)도 같은 자리에서 — 저장하지 않는 사본에서
4. 그림: 범위를 PDF 로 내보내(행 · 열 머리글 · 눈금선 포함) pymupdf 로 그림 → 볼 곳에 빨간 테두리 → shots/*.png

엑셀은 따로 띄워(DispatchEx) 숨긴 채(Visible=False) 쓴다. 창을 앞으로 가져오기 · 키 보내기 · 클립보드 · 화면 캡처를 쓰지 않는다
(content_hub 공용 규칙 '바탕화면 · 포커스', 2026-11-12). 그래서 대화 상자 · 설명 메시지 풍선 화면은 없다.
계산 방식(Application.Calculation)은 잴 때만 바꾸고 저장 전에 자동으로 되돌린다.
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
TMP = tempfile.mkdtemp(prefix="xl_mid14_")
os.makedirs(SHOTS, exist_ok=True)
NOTICE = "※ 컴활 2급 실기 출제기준에 맞춰 새로 만든 실전 연습 문제입니다. 이름 · 숫자는 모두 가상입니다."
WHO = "CODINGNOW"
AUTO, SEMI, MANUAL = -4105, 2, -4135  # xlCalculationAutomatic · Semiautomatic(데이터 표만 수동) · Manual
XL_SUM, XL_AVG = -4157, -4106
V_WHOLE, V_DECIMAL, V_LIST = 1, 2, 3
ALERT_STOP, BETWEEN = 1, 1

T40 = dict(
    key="q40", sheet="분석작업-40", level="기본", area="A1:H7",
    text="데이터 표 기능을 이용하여 [표40]의 연이율[B3]과 기간[B4]의 변화에 따른 월 상환액을 [E3:H7] 영역에 계산하시오.",
    use="[D2]에 =B5 가 있는지 확인 → D2:H7 선택 → 데이터 → 가상 분석 → 데이터 표 → 행 입력 셀 B4 · 열 입력 셀 B3 → 확인",
)
T41 = dict(
    key="q41", sheet="분석작업-41", level="응용", area="A1:G21",
    text="데이터 통합 기능을 이용하여 [표41-1], [표41-2], [표41-3]에 대한 상품별 '판매량'과 '판매금액'의 합계를 [표41-4]의 [F3:G6] 영역에 계산하시오.",
    use="E2:G6 선택 → 데이터 → 데이터 도구 → 통합 → 함수 합계 · 참조에 A2:C6 · A9:C13 · A16:C21 을 차례로 추가 → 사용할 레이블 첫 행 · 왼쪽 열 → 확인",
)
T42 = dict(
    key="q42", sheet="기본작업-42", level="함정", area="A1:C10",
    text="[C3:C10] 영역에는 1부터 100까지의 정수만 입력되도록 데이터 유효성 검사를 설정하시오. "
         "▶ 셀을 선택하면 제목 '수량 입력', 내용 '1~100 사이의 정수를 입력하세요.'인 설명 메시지를 표시하시오. "
         "▶ 잘못 입력하면 스타일 '중지', 제목 '입력 오류', 내용 '1~100 사이의 정수만 입력할 수 있습니다.'인 오류 메시지를 표시하시오. "
         "▶ [B3:B10] 영역에는 '서울', '부산', '대구' 중 하나만 목록으로 고르도록 설정하시오.",
    use="C3:C10 선택 → 데이터 → 데이터 도구 → 데이터 유효성 검사 → 설정: 제한 대상 정수 · 해당 범위 · 최소값 1 · 최대값 100 → 설명 메시지 · 오류 메시지 탭 → "
        "B3:B10 선택 → 제한 대상 목록 · 원본 서울,부산,대구",
)
TABLES = [T40, T41, T42]
FIRST_N = 40
LESSON = "엑셀 중급 14강 — 데이터 표 · 통합 · 데이터 유효성 검사 (컴활 2급 실기 유형 연습)"
LESSON_NO = "엑셀 중급 14강"
RATES = [0.03, 0.035, 0.04, 0.045, 0.05]
MONTHS = [12, 24, 36, 48]
M1 = [["머그컵", 30, 360000], ["텀블러", 12, 180000], ["종이컵", 200, 100000], ["컵받침", 25, 75000]]
M2 = [["텀블러", 15, 225000], ["머그컵", 28, 336000], ["컵받침", 40, 120000], ["종이컵", 150, 75000]]
M3 = [["종이컵", 180, 90000], ["머그컵", 35, 420000], ["텀블러", 10, 150000], ["보온병", 8, 200000], ["컵받침", 20, 60000]]
Q41_LABELS = ["머그컵", "텀블러", "종이컵", "컵받침"]
PEOPLE = [["김하늘", "서울", 12], ["이도윤", "부산", 5], ["박서연", "대구", 150], ["최민준", "인천", 3],
          ["정유나", "서울", 40], ["한지호", "부산", 25], ["오세린", "대구", 8], ["윤태경", "서울", 60]]
IN_T, IN_M = "수량 입력", "1~100 사이의 정수를 입력하세요."
ER_T, ER_M = "입력 오류", "1~100 사이의 정수만 입력할 수 있습니다."
LIST_OK, LIST_SPACE = "서울,부산,대구", "서울, 부산, 대구"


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
    out = {}
    with zipfile.ZipFile(path) as z:
        s = z.read("docProps/core.xml").decode("utf-8")
        for tag in ("dc:creator", "cp:lastModifiedBy"):
            out[tag] = (re.search(f"<{tag}>([^<]*)</{tag}>", s) or [None, None])[1]
        out["calcPr"] = (re.search(r"<calcPr[^>]*>", z.read("xl/workbook.xml").decode("utf-8")) or [""])[0]
        out["dataValidations"] = [m for n in z.namelist() if n.startswith("xl/worksheets/sheet")
                                  for m in re.findall(r"<dataValidation [^>]*>", z.read(n).decode("utf-8"))]
    return out


def head(ws, rng, labels):
    r = ws.Range(rng)
    r.Value = (tuple(labels),)
    r.Font.Bold = True
    r.Interior.Color = 0xEADBC8
    r.HorizontalAlignment = -4108


def title(ws, cell, text):
    ws.Range(cell).Value = text
    ws.Range(cell).Font.Bold = True


def build40(ws):
    title(ws, "A1", "[표40] 대출 월 상환액")
    for r, (label, v) in enumerate((("대출금", 20000000), ("연이율", 0.045), ("기간(개월)", 36)), start=2):
        ws.Range(f"A{r}").Value2 = label
        ws.Range(f"B{r}").Value2 = v
    ws.Range("A5").Value2 = "월 상환액"
    ws.Range("B5").Formula = "=PMT(B3/12,B4,-B2)"
    ws.Range("B2").NumberFormat = "#,##0"
    ws.Range("B3").NumberFormat = "0.0%"
    ws.Range("B5").NumberFormat = "#,##0"
    ws.Range("A2:B5").Borders.LineStyle = 1
    ws.Range("A2:A5").HorizontalAlignment = -4108
    title(ws, "D1", "[표40-2] 연이율 · 기간별 월 상환액")
    ws.Range("D2").Formula = "=B5"
    ws.Range("E2:H2").Value = (tuple(MONTHS),)
    for i, r in enumerate(RATES):
        ws.Range(f"D{3 + i}").Value2 = r
    ws.Range("D2:H7").Borders.LineStyle = 1
    ws.Range("D2:H2").Font.Bold = True
    ws.Range("D2:H2").Interior.Color = 0xEADBC8
    ws.Range("D3:D7").Interior.Color = 0xEADBC8
    ws.Range("D2").NumberFormat = "#,##0"
    ws.Range("E2:H2").NumberFormat = '0"개월"'
    ws.Range("D3:D7").NumberFormat = "0.0%"
    ws.Range("E3:H7").NumberFormat = "#,##0"
    for col, w in zip("ABCDEFGH", (12, 13, 2, 12, 12, 12, 12, 12)):
        ws.Columns(col).ColumnWidth = w


def block41(ws, row, name, rows):
    title(ws, f"A{row}", name)
    head(ws, f"A{row + 1}:C{row + 1}", ["상품", "판매량", "판매금액"])
    for i, rr in enumerate(rows):
        for j, v in enumerate(rr):
            ws.Cells(row + 2 + i, 1 + j).Value2 = v
    ws.Range(f"A{row + 1}:C{row + 1 + len(rows)}").Borders.LineStyle = 1
    ws.Range(f"C{row + 2}:C{row + 1 + len(rows)}").NumberFormat = "#,##0"


def build41(ws):
    block41(ws, 1, "[표41-1] 1월", M1)
    block41(ws, 8, "[표41-2] 2월", M2)
    block41(ws, 15, "[표41-3] 3월", M3)
    title(ws, "E1", "[표41-4] 1분기 합계")
    head(ws, "E2:G2", ["상품", "판매량", "판매금액"])
    for i, v in enumerate(Q41_LABELS):
        ws.Range(f"E{3 + i}").Value2 = v
    ws.Range("E2:G6").Borders.LineStyle = 1
    ws.Range("F3:G6").NumberFormat = "#,##0"
    for col, w in zip("ABCDEFG", (11, 9, 12, 2, 11, 9, 12)):
        ws.Columns(col).ColumnWidth = w


def build42(ws):
    title(ws, "A1", "[표42] 동아리 물품 신청")
    head(ws, "A2:C2", ["신청자", "지점", "수량"])
    for i, rr in enumerate(PEOPLE):
        for j, v in enumerate(rr):
            ws.Cells(3 + i, 1 + j).Value2 = v
    ws.Range("A2:C10").Borders.LineStyle = 1
    ws.Range("B3:C10").HorizontalAlignment = -4108
    for col, w in zip("ABC", (12, 10, 10)):
        ws.Columns(col).ColumnWidth = w


BUILD = {"q40": build40, "q41": build41, "q42": build42}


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


def table40(ws, row_in="B4", col_in="B3"):
    ws.Range("D2:H7").Table(ws.Range(row_in), ws.Range(col_in))


def grid(ws, rng):
    return [[ws.Cells(r, c).Text for c in range(ws.Range(rng).Column, ws.Range(rng).Column + ws.Range(rng).Columns.Count)]
            for r in range(ws.Range(rng).Row, ws.Range(rng).Row + ws.Range(rng).Rows.Count)]


def srcs41(ws):
    return tuple(f"'{ws.Name}'!R{a}C1:R{b}C3" for a, b in ((2, 6), (9, 13), (16, 21)))


def consolidate41(ws, dest="E2:G6", func=XL_SUM, top=True, left=True, links=False):
    ws.Range(dest).Consolidate(srcs41(ws), func, top, left, links)


def valid42(ws, list_src=LIST_OK, kind=V_WHOLE):
    v = ws.Range("C3:C10").Validation
    v.Delete()
    v.Add(kind, ALERT_STOP, BETWEEN, "1", "100")
    v.IgnoreBlank = True
    v.InputTitle, v.InputMessage, v.ErrorTitle, v.ErrorMessage = IN_T, IN_M, ER_T, ER_M
    v.ShowInput = True
    v.ShowError = True
    w = ws.Range("B3:B10").Validation
    w.Delete()
    w.Add(V_LIST, ALERT_STOP, BETWEEN, list_src)
    w.InCellDropdown = True


def invalid_cells(ws, rng="B3:C10"):
    out = []
    for c in ws.Range(rng):
        try:
            if not c.Validation.Value:
                out.append(c.Address.replace("$", ""))
        except pywintypes.com_error:
            pass
    return out


# ── 그림: 범위 → PDF → PNG (13강과 같은 방식) ───────────
def merge(v, tol=1.2):
    out = []
    for x in v:
        if not out or x - out[-1] > tol:
            out.append(x)
    return out


def front():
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
     "how": "코드로 실행(Range.Table · Range.Consolidate · Validation.Add) — 대화 상자를 눌러 한 것이 아님",
     "problems": {}, "traps": {}, "shots": {}}
pythoncom.CoInitialize()
xl = win32.DispatchEx("Excel.Application")
try:
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    EXCEL_PID = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    tmp_book = xl.Workbooks.Add()
    R["excel"] = {"version": xl.Version, "build": xl.Build, "calculation_default": xl.Calculation}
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

    wb = new_book()
    wb.Worksheets(1).Activate()
    author(wb)
    xl.Calculation = AUTO
    wb.SaveAs(paths["실습.xlsx"], 51)
    wb.Close(False)

    wb = new_book()
    ws = wb.Worksheets(T40["sheet"])
    table40(ws)
    R["problems"]["q40"] = {"text": T40["text"], "B5": ws.Range("B5").Text, "D2": ws.Range("D2").Text, "grid": grid(ws, "D2:H7"),
                            "E3_formula": ws.Range("E3").Formula, "E3_has_array": bool(ws.Range("E3").HasArray),
                            "E3_value": ws.Range("E3").Value2}
    ws = wb.Worksheets(T41["sheet"])
    consolidate41(ws)
    R["problems"]["q41"] = {"text": T41["text"], "grid": grid(ws, "E2:G6"), "F3_has_formula": bool(ws.Range("F3").HasFormula)}
    ws = wb.Worksheets(T42["sheet"])
    valid42(ws)
    v = ws.Range("C3").Validation
    R["problems"]["q42"] = {"text": T42["text"], "C3": {"type": v.Type, "f1": v.Formula1, "f2": v.Formula2, "alert": v.AlertStyle,
                                                      "in": [v.InputTitle, v.InputMessage], "err": [v.ErrorTitle, v.ErrorMessage],
                                                      "ignore_blank": bool(v.IgnoreBlank)},
                            "B3": {"type": ws.Range("B3").Validation.Type, "f1": ws.Range("B3").Validation.Formula1,
                                   "dropdown": bool(ws.Range("B3").Validation.InCellDropdown)},
                            "invalid_existing": invalid_cells(ws)}
    xl.Calculation = AUTO
    wb.Worksheets("문제").Activate()
    author(wb)
    wb.SaveAs(paths["정답.xlsx"], 51)
    wb.Close(False)
    for p in paths.values():
        fix_package(p)

    tmp_ans, tmp_pr = os.path.join(TMP, "ans.xlsx"), os.path.join(TMP, "pr.xlsx")
    shutil.copy(paths["정답.xlsx"], tmp_ans)
    shutil.copy(paths["실습.xlsx"], tmp_pr)

    wb = xl.Workbooks.Open(tmp_ans)
    R["reopened"] = {"calculation": xl.Calculation, "q40_E3_H7": grid(wb.Worksheets(T40["sheet"]), "E3:H7"),
                     "q41": grid(wb.Worksheets(T41["sheet"]), "F3:G6"), "q42_invalid": invalid_cells(wb.Worksheets(T42["sheet"]))}
    R["shots"]["q40_result"] = export(wb.Worksheets(T40["sheet"]), T40["area"], "q40_result", ["E3:H7", "G6"])
    R["shots"]["q41_result"] = export(wb.Worksheets(T41["sheet"]), T41["area"], "q41_result", ["F3:G6"])
    bad = R["reopened"]["q42_invalid"]
    R["shots"]["q42_invalid"] = export(wb.Worksheets(T42["sheet"]), T42["area"], "q42_invalid", bad)
    wb.Close(False)

    def trap(key, table, why, fn):
        book = xl.Workbooks.Open(tmp_pr)
        sheet = book.Worksheets(table["sheet"])
        sheet.Activate()
        xl.Calculation = AUTO
        item = {"why": why}
        try:
            fn(book, sheet, item)
        except pywintypes.com_error as e:
            item["rejected"] = err_text(e)
        xl.Calculation = AUTO
        R["traps"][key] = item
        book.Close(False)

    # 40 ─────────────────────────────
    def t40_swap(book, w, item):
        table40(w, row_in="B3", col_in="B4")
        item["grid"] = grid(w, "D2:H7")
        item["E3_formula"] = w.Range("E3").Formula
        item["shot"] = export(w, T40["area"], "trap_q40_swap", ["E3:H7"])
    trap("q40_swap", T40, "행 입력 셀에 연이율 B3, 열 입력 셀에 기간 B4 (바꿔 넣음)", t40_swap)

    def t40_edit(book, w, item):
        table40(w)
        try:
            w.Range("F4").Value2 = 1
            item["F4_after"] = w.Range("F4").Text
        except pywintypes.com_error as e:
            item["edit_one"] = err_text(e)
        try:
            w.Range("E3:H7").ClearContents()
            item["clear_all"] = "지워짐 — " + w.Range("E3").Text
        except pywintypes.com_error as e:
            item["clear_all"] = err_text(e)
    trap("q40_edit", T40, "표 안 한 칸(F4)만 고치기 · 계산된 칸 전체(E3:H7) 지우기", t40_edit)

    def t40_semi(book, w, item):
        table40(w)
        item["before"] = {"B5": w.Range("B5").Text, "G6": w.Range("G6").Text}
        xl.Calculation = SEMI
        item["mode_set"] = xl.Calculation
        w.Range("B2").Value2 = 30000000
        item["after_change"] = {"B5": w.Range("B5").Text, "D2": w.Range("D2").Text, "G6": w.Range("G6").Text, "E3": w.Range("E3").Text}
        xl.Calculate()
        item["after_F9"] = {"B5": w.Range("B5").Text, "G6": w.Range("G6").Text, "E3": w.Range("E3").Text}
        item["after_F9_grid"] = grid(w, "E3:H7")
        w.Range("B2").Value2 = 20000000
        xl.Calculation = AUTO
        item["auto_again"] = {"G6": w.Range("G6").Text}
    trap("q40_semi", T40, "계산 옵션 「데이터 표만 수동」에서 대출금 B2 를 20,000,000 → 30,000,000", t40_semi)

    def t40_auto_change(book, w, item):
        table40(w)
        w.Range("B2").Value2 = 30000000
        item["auto"] = {"B5": w.Range("B5").Text, "G6": w.Range("G6").Text, "E3": w.Range("E3").Text}
    trap("q40_auto_change", T40, "계산 옵션 자동에서 대출금 B2 를 30,000,000 (비교용)", t40_auto_change)

    def t40_nocorner(book, w, item):
        w.Range("D2").ClearContents()
        table40(w)
        item["grid"] = grid(w, "D2:H7")
    trap("q40_nocorner", T40, "모서리 D2 의 =B5 를 지우고 데이터 표", t40_nocorner)

    def t40_inside(book, w, item):
        w.Range("E3:H7").Table(w.Range("B4"), w.Range("B3"))
        item["grid"] = grid(w, "D2:H7")
    trap("q40_inside", T40, "범위를 모서리 · 머리글 없이 E3:H7 만 골라 데이터 표", t40_inside)

    # 41 ─────────────────────────────
    def t41_noleft(book, w, item):
        consolidate41(w, left=False)
        item["grid"] = grid(w, "E2:G6")
        item["shot"] = export(w, T41["area"], "trap_q41_noleft", ["E3:G6"])
    trap("q41_noleft", T41, "사용할 레이블에서 왼쪽 열을 고르지 않음", t41_noleft)

    def t41_onecell(book, w, item):
        consolidate41(w, dest="I2")
        item["grid"] = grid(w, "I2:K8")
    trap("q41_onecell", T41, "레이블 없는 빈 칸 I2 하나만 골라 통합", t41_onecell)

    def t41_space(book, w, item):
        w.Range("E3").Value2 = "머그 컵"
        consolidate41(w)
        item["grid"] = grid(w, "E2:G6")
    trap("q41_space", T41, "[표41-4] 레이블을 '머그 컵'(띄어 씀)으로", t41_space)

    def t41_wild(book, w, item):
        w.Range("E3").Value2 = "*컵"
        consolidate41(w)
        item["grid"] = grid(w, "E2:G6")
    trap("q41_wild", T41, "[표41-4] 첫 레이블을 '*컵'(와일드카드)으로", t41_wild)

    def t41_after(book, w, item):
        consolidate41(w)
        item["before"] = grid(w, "F3:G3")
        w.Range("B3").Value2 = 40
        item["after_B3_40"] = {"F3": w.Range("F3").Text, "F3_has_formula": bool(w.Range("F3").HasFormula)}
    trap("q41_after", T41, "통합한 뒤 1월 머그컵 판매량 B3 을 30 → 40", t41_after)

    def t41_links(book, w, item):
        consolidate41(w, links=True)
        item["grid"] = grid(w, "E2:G6")
    trap("q41_links", T41, "원본 데이터에 연결을 고름(원본과 결과가 같은 시트)", t41_links)

    def t41_avg(book, w, item):
        consolidate41(w, func=XL_AVG)
        item["grid"] = grid(w, "E2:G6")
    trap("q41_avg", T41, "함수를 합계 대신 평균으로", t41_avg)

    # 42 ─────────────────────────────
    def t42_values(book, w, item):
        valid42(w)
        item["existing_invalid"] = invalid_cells(w)
        tests = []
        for v in (3.5, 0, 1, 100, 101, -5, "50", None):
            if v is None:
                w.Range("C4").ClearContents()
            else:
                w.Range("C4").Value2 = v
            tests.append({"put": "(빈칸)" if v is None else v, "shown": w.Range("C4").Text, "valid": bool(w.Range("C4").Validation.Value)})
        item["C4_tests"] = tests
        item["code_put_blocked"] = "코드로 넣은 값은 막히지 않고 칸에 들어감(Validation.Value 로만 판정)"
    trap("q42_values", T42, "정수 1~100 규칙에서 3.5 · 0 · 1 · 100 · 101 · -5 · 글자 '50' · 빈칸", t42_values)

    def t42_decimal(book, w, item):
        valid42(w, kind=V_DECIMAL)
        w.Range("C4").Value2 = 3.5
        item["decimal_3.5_valid"] = bool(w.Range("C4").Validation.Value)
    trap("q42_decimal", T42, "제한 대상을 정수 대신 소수점으로", t42_decimal)

    def t42_space(book, w, item):
        valid42(w, list_src=LIST_SPACE)
        item["formula1"] = w.Range("B3").Validation.Formula1
        res = []
        for v in ("서울", "부산", " 부산", "대구", " 대구"):
            w.Range("B4").Value2 = v
            res.append({"put": v, "valid": bool(w.Range("B4").Validation.Value)})
        item["B4_tests"] = res
    trap("q42_space", T42, "목록 원본을 '서울, 부산, 대구'(쉼표 뒤 띄어 씀)로", t42_space)

    def t42_titles(book, w, item):
        valid42(w)
        v = w.Range("C3:C10").Validation
        out = {}
        for name, n in (("InputTitle", 32), ("InputTitle", 33), ("ErrorTitle", 32), ("ErrorTitle", 33), ("InputMessage", 255), ("InputMessage", 256)):
            try:
                setattr(v, name, "가" * n)
                out[f"{name}_{n}"] = f"들어감({len(getattr(v, name))}자)"
            except pywintypes.com_error as e:
                out[f"{name}_{n}"] = "거부: " + err_text(e)
        item["lengths"] = out
    trap("q42_titles", T42, "설명 · 오류 메시지 제목 32 · 33자, 내용 255 · 256자", t42_titles)

    def t42_circle(book, w, item):
        valid42(w)
        try:
            w.CircleInvalid()
            item["circle"] = "실행됨"
            item["shapes_after"] = w.Shapes.Count
        except pywintypes.com_error as e:
            item["circle"] = err_text(e)
    trap("q42_circle", T42, "잘못된 데이터에 동그라미(CircleInvalid) — 그림에 남는지", t42_circle)

    wb = xl.Workbooks.Open(tmp_pr)
    for t in TABLES:
        R["shots"][f"{t['key']}_start"] = export(wb.Worksheets(t["sheet"]), t["area"], f"{t['key']}_start")
    wb.Close(False)
    R["file_props"] = {k: package_info(p) for k, p in paths.items()}
    R["people_in_files"] = sorted({v for info in R["file_props"].values() for v in (info["dc:creator"], info["cp:lastModifiedBy"])})
finally:
    try:
        xl.Calculation = AUTO
    except Exception:  # noqa: BLE001
        pass
    xl.Quit()
    shutil.rmtree(TMP, ignore_errors=True)

with open(os.path.join(HERE, "measure.json"), "w", encoding="utf-8") as f:
    json.dump(R, f, ensure_ascii=False, indent=1, default=str)
print("끝 — measure.json · shots", len(os.listdir(SHOTS)))
