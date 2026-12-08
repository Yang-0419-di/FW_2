"""xlsx_tidy.py：data.xlsx 公式整理（安全修正，不改版面、不改網站讀取的位置）。
用法：python xlsx_tidy.py 原檔.xlsx 輸出檔.xlsx
需要與 xl_engine.py / xl_writer.py 放在同一資料夾（PM 工具那一份）。"""
import sys, re, io, zipfile, datetime
from xl_engine import Workbook, Engine, same, colnum
from xl_writer import Book, escape, unescape, recalc, apply_stamps

ENG = ["吳宗鴻", "湯家瑋", "劉柏均", "狄澤洋"]
LOG = []


def ftext(sx, r, c):
    x = sx.cell(r, c)
    return None if x is None or not x.has_f or x.ftext is None else unescape(x.ftext)


def setf(sx, sh, ref, new, why):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref); r, c = int(m.group(2)), colnum(m.group(1))
    x = sx.cell(r, c)
    if x is None or not x.has_f: raise SystemExit(f"{sh}!{ref} 不是公式格，檔案結構和預期不同，停止")
    old = unescape(x.ftext or "")
    if old == new: return 0
    x.ftext = escape(new); x.dirty = True; sx.rows[r].dirty = True; sx.touched = True
    LOG.append((sh, ref, why)); return 1


def delete(sx, sh, ref, why):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref); r, c = int(m.group(2)), colnum(m.group(1))
    row = sx.rows.get(r)
    if row and c in row.cells:
        del row.cells[c]; row.dirty = True; sx.touched = True; LOG.append((sh, ref, why))


def main(src, dst):
    raw = open(src, "rb").read()
    base_wb = Workbook(raw)
    baseline = {(sh, r, c): cl.v for sh, ws in base_wb.sheets.items() for (r, c), cl in ws.cells.items() if cl.f is not None}
    book = Book(raw)

    # 1) 工程師分頁：統計區範圍統一到第 400 列（原本 148～251、1048576 不一致）；未完工統計範圍 15 列 → 500 列
    for sh in ENG:
        sx = book.sheet(sh); sx.unshare()
        for r in range(2, 7):
            for c in range(1, 12):
                t = ftext(sx, r, c)
                if not t: continue
                n = re.sub(r"(?<![!'\w])(\$?[A-Z]{1,2}\$?)8:(\$?[A-Z]{1,2}\$?)(\d+)\b",
                           lambda m: f"{m.group(1)}8:{m.group(2)}400" if int(m.group(3)) >= 140 else m.group(0), t)
                n = n.replace("未完工清單!A1:A15", "未完工清單!A1:A500").replace("未完工清單!H1:L15", "未完工清單!H1:L500")
                if n != t:
                    ref = f"{'ABCDEFGHIJK'[c - 1]}{r}"
                    setf(sx, sh, ref, n, "統計範圍統一" if "未完工清單" not in t else "未完工清單範圍 15→500 列")

    # 2) 門市狀態
    sx = book.sheet("門市狀態"); sx.unshare()
    for r, row in list(sx.rows.items()):
        for c in list(row.cells):
            t = ftext(sx, r, c)
            if not t: continue
            ref = f"{'ABCDEFGHIJKLMNOP'[c - 1]}{r}"
            n = t
            if "行事曆!E:E" in t:       # 整欄陣列運算（100 萬列）→ 限定範圍，結果相同
                n = n.replace("行事曆!E:E", "行事曆!$E$2:$E$5000").replace("行事曆!G:G", "行事曆!$G$2:$G$5000").replace("行事曆!L:L", "行事曆!$L$2:$L$5000")
            if c in (2, 4, 5, 6) and r >= 3 and not t.startswith(f'IF($A{r}=""'):
                if c == 2 and r == 29: continue
                n = f'IF($A{r}="","",{n})'   # 空白預留列不再顯示 #N/A、0、已跨季
            if n != t: setf(sx, "門市狀態", ref, n, "限定行事曆範圍／空白列不顯示錯誤")
    for ref in ("J32", "J33", "J34", "L32"):
        delete(sx, "門市狀態", ref, "刪除殘留測試公式（L32 為 #VALUE!）")

    # 3) 首頁：裝潢中只數 D32:D36（漏掉第 31、37 列以後）→ 整欄
    sx = book.sheet("首頁")
    setf(sx, "首頁", "D6", 'COUNTIF(門市狀態!D:D,"裝潢中")', "裝潢中計數範圍錯誤（原 D32:D36）")

    # 4) 門市主檔：殘留 #REF! 公式、#DIV/0!、範圍不一致
    sx = book.sheet("門市主檔")
    delete(sx, "門市主檔", "S6", "刪除 #REF! 殘留公式"); delete(sx, "門市主檔", "S19", "刪除 #REF! 殘留公式")
    setf(sx, "門市主檔", "B8", 'IF(A7<>"--",IFERROR(B9/B7,0),"")', "#DIV/0!（原本判斷 \"-\"，其他區塊是 \"--\"）")
    t = ftext(sx, 2, 1); setf(sx, "門市主檔", "A2", t.replace("A20:A288", "A20:A600"), "超連結搜尋範圍 288→600 列")
    for c in range(3, 19):
        for r in (19, 20):
            t = ftext(sx, r, c)
            if t and "475" in t: setf(sx, "門市主檔", f"{'ABCDEFGHIJKLMNOPQR'[c - 1]}{r}", t.replace("475", "482"), "範圍與其他列一致（475→482）")

    # 5) IM／IM錯誤紀錄：提取日期 AL 欄，報修時間空白時 #VALUE! → 空白
    for sh in ("IM", "IM錯誤紀錄"):
        sx = book.sheet(sh); sx.unshare()
        for r, row in sx.rows.items():
            t = ftext(sx, r, 38)
            if t and t.startswith("DATEVALUE(TEXT(I"):
                setf(sx, sh, f"AL{r}", f'IF(I{r}="","",{t})', "報修時間空白時不顯示 #VALUE!")

    # 重算（PM 工具同一個引擎），只把有變的值寫回
    vals, todo = recalc(book, datetime.date.today(), baseline)
    n = apply_stamps(book, todo)
    data = book.to_bytes()

    # 6) 移除壞掉的名稱（#REF!／外部連結）與 4 個外部連結（開檔不再跳「更新連結」）
    zin = zipfile.ZipFile(io.BytesIO(data)); out = io.BytesIO()
    wbx = zin.read("xl/workbook.xml").decode("utf-8")
    rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    ext_ids = re.findall(r'<externalReference r:id="([^"]+)"/>', wbx)
    before = len(re.findall(r"<definedName ", wbx))
    wbx = re.sub(r'<definedName (?![^>]*_xlnm\.)[^>]*>[^<]*</definedName>', "", wbx)
    wbx = re.sub(r"<definedNames></definedNames>|<definedNames/>", "", wbx)
    wbx = re.sub(r"<externalReferences>.*?</externalReferences>", "", wbx, flags=re.S)
    wbx = wbx.replace(' fullCalcOnLoad="1"', "")
    for i in ext_ids: rels = re.sub(r'<Relationship [^>]*Id="%s"[^>]*/>' % i, "", rels)
    removed_names = before - len(re.findall(r"<definedName ", wbx))
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for zi in zin.infolist():
            if zi.filename.startswith("xl/externalLinks/"): continue
            d = zin.read(zi.filename)
            if zi.filename == "xl/workbook.xml": d = wbx.encode("utf-8")
            elif zi.filename == "xl/_rels/workbook.xml.rels": d = rels.encode("utf-8")
            elif zi.filename == "[Content_Types].xml": d = re.sub(rb'<Override PartName="/xl/externalLinks/[^"]*"[^>]*/>', b"", d)
            z.writestr(zi, d)
    open(dst, "wb").write(out.getvalue())
    LOG.append(("活頁簿", "名稱", f"移除 {removed_names} 個壞掉的名稱（#REF!／指向舊外部檔案）"))
    LOG.append(("活頁簿", "外部連結", f"移除 {len(ext_ids)} 個外部連結（S:、E:、NAS、內網舊檔）"))
    print(f"完成：改了 {sum(1 for x in LOG if x[0] not in ('活頁簿',))} 格公式，寫回 {n} 個計算結果 → {dst}")
    return LOG


if __name__ == "__main__":
    import collections
    log = main(sys.argv[1], sys.argv[2])
    g = collections.Counter((sh, why) for sh, ref, why in log)
    for (sh, why), k in g.items(): print(f"  {sh}：{why}（{k} 格）" if sh != "活頁簿" else f"  {why}")
