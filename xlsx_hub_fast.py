"""xlsx_hub_fast.py：門市主檔「專案／HUB 檢核」改用計算分頁（專案檢核），大幅減少重算時間。
用法：python xlsx_hub_fast.py 原檔.xlsx 輸出檔.xlsx
需與 xl_engine.py / xl_writer.py / pm_merge.py 放在同一資料夾。可重複執行（已轉換過就只做檢查）。

做法：
  專案檢核 分頁的第 r 列 對應 IM 第 r 列，先算好「這筆 IM 屬於哪家店（#店編）、命中哪個專案」。
  門市主檔 I～X 欄改成用 MATCH／COUNTIF 查這個分頁（原本每格都要掃過整張 IM 做文字搜尋）。
  門市主檔各欄的位置、意義、數值都不變（網站讀的是門市主檔 A～O 欄）。"""
import sys, re, io, zipfile, datetime
from xl_engine import Workbook, colnum
from xl_writer import Book, escape, unescape, recalc, apply_stamps
from pm_merge import CALC, CALC_MARGIN, calc_formulas, sync_calc_sheet

MAIN = "門市主檔"



def main_formulas(r):
    key = f'"#"&A{r}'
    hit = lambda col: f"ISNUMBER(MATCH({key},{CALC}!${col}:${col},0))"
    first = lambda col: f'IFERROR(INDEX(IM!$AM:$AM,MATCH({key},{CALC}!${col}:${col},0)),"")'
    return {
        "I": f'IF({hit("B")},$C$1,"")',
        "J": first("B"),
        "K": f'COUNTIF({CALC}!$H:$H,{key})',
        "L": f'IF(K{r}>0,IFERROR(HYPERLINK("#\'IM\'!AC"&MATCH({key},{CALC}!$B:$B,0),"檢核"),"未登錄"),"")',
        "N": f'IF(W{r}=$I$1,$I$1,"")',
        "Q": f'IF({hit("C")},$D$1,"")', "R": first("C"),
        "S": f'IF({hit("D")},$E$1,"")', "T": first("D"),
        "U": f'IF({hit("E")},$F$1,"")', "V": first("E"),
        "W": f"IF(AND(IFERROR(VLOOKUP(A{r},'0919門市清單主檔'!$B:$AC,28,FALSE),\"\")=$I$1,{hit('G')}),$I$1,\"\")",
        "X": f'IF({hit("F")},$J$1,"")',
    }


SHEET_XML = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
             'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
             '<dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
             '<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="8" width="14" customWidth="1"/></cols>'
             '<sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')


def add_sheet_part(raw):
    """在 xlsx 最後面新增一個（隱藏的）空白分頁 CALC。"""
    zin = zipfile.ZipFile(io.BytesIO(raw))
    wbx = zin.read("xl/workbook.xml").decode("utf-8")
    rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    ct = zin.read("[Content_Types].xml").decode("utf-8")
    nums = [int(m) for m in re.findall(r"xl/worksheets/sheet(\d+)\.xml", "\n".join(zin.namelist()))]
    part = f"xl/worksheets/sheet{max(nums) + 1}.xml"
    rid = "rId" + str(max(int(x) for x in re.findall(r'Id="rId(\d+)"', rels)) + 1)
    sid = max(int(x) for x in re.findall(r'<sheet [^>]*sheetId="(\d+)"', wbx)) + 1
    wbx = wbx.replace("</sheets>", f'<sheet name="{CALC}" sheetId="{sid}" state="hidden" r:id="{rid}"/></sheets>')
    rels = rels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="{part[3:]}"/></Relationships>')
    ct = ct.replace("</Types>", f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for zi in zin.infolist():
            d = zin.read(zi.filename)
            if zi.filename == "xl/workbook.xml": d = wbx.encode("utf-8")
            elif zi.filename == "xl/_rels/workbook.xml.rels": d = rels.encode("utf-8")
            elif zi.filename == "[Content_Types].xml": d = ct.encode("utf-8")
            z.writestr(zi, d)
        zi = zipfile.ZipInfo(part, (2026, 1, 1, 0, 0, 0)); zi.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(zi, SHEET_XML.encode("utf-8"))
    return out.getvalue()


def setf(sx, r, c, text):
    x = sx.cell(r, c, True)
    new = escape(text)
    if x.has_f and x.ftext == new and not x.fattrs: return 0
    x.fattrs = {}; x.ftext = new; x.is_ = None
    if x.v is None: x.v = ""
    for k in ("cm", "vm"): x.attrs.pop(k, None)
    x.dirty = True; sx.rows[r].dirty = True; sx.touched = True
    return 1


def main(src, dst):
    raw = open(src, "rb").read()
    base = Workbook(raw)
    baseline = {(sh, r, c): cl.v for sh, ws in base.sheets.items() for (r, c), cl in ws.cells.items() if cl.f is not None}
    created = CALC not in base.order
    if created: raw = add_sheet_part(raw)
    book = Book(raw)

    # 1) 計算分頁：標題列 + 每筆 IM 一列（另預留 CALC_MARGIN 列）
    cx = book.sheet(CALC)
    heads = ["店編(#)", "專案1 C1", "專案2 D1", "專案3 E1", "專案4 F1", "EDC J1", "HUB I1(季內)", "專案1且完工O"]
    for c, h in enumerate(heads, 1):
        x = cx.cell(1, c)
        if x is None or x.is_ is None: cx.set_const(1, c, h)
    if not cx.cell(2, 1):
        for c, f in enumerate(calc_formulas(2), 1): setf(cx, 2, c, f)
    added = sync_calc_sheet(book)

    # 2) 門市主檔 I～X：改查計算分頁
    m = book.sheet(MAIN); m.unshare(); n = 0
    last = max(r for r, row in m.rows.items() if r >= 22 and 1 in row.cells and (row.cells[1].v is not None or row.cells[1].is_ is not None))
    for r in range(22, last + 1):
        for col, f in main_formulas(r).items(): n += setf(m, r, colnum(col), f)

    vals, todo = recalc(book, datetime.date.today(), baseline)
    k = apply_stamps(book, todo)
    open(dst, "wb").write(book.to_bytes())
    print(f"{'新增' if created else '已有'}「{CALC}」分頁（計算列延伸 {added} 列）；門市主檔改寫 {n} 格公式（第 22～{last} 列）；寫回 {k} 個計算結果 → {dst}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
