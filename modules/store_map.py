# modules/store_map.py
# ===== 個人頁「門市地圖」資料（Google Sheet「門市地圖」分頁）=====
# 每家門市一列（以店編為 key），所有人共用：
#   座標：第一次顯示時由瀏覽器用 Google 地址轉座標後存回來；地址改變會自動重新定位；手動拖曳修正的位置會保留
#   備註：在地圖圖釘的資訊視窗輸入
#   PM 季別：按「已PM」時寫入本季（例如 2026-Q4）。圖釘只有「PM 季別＝本季」才顯示藍色，
#            所以每季第一天（1/1、4/1、7/1、10/1）起自動全部回到紅色，不需要排程清除。
#            季度：第1季 1–3 月、第2季 4–6 月、第3季 7–9 月、第4季 10–12 月（要改分法只需改 current_period）
import re
import threading
import time
from datetime import datetime, timezone, timedelta

import gspread

from modules.gsheet import client, SHEET_ID

WS_NAME = "門市地圖"
HEADER = ["店編", "店名", "地址", "緯度", "經度", "座標來源", "定位地址", "備註", "備註修改者", "備註時間", "PM季別", "PM標記者", "PM時間"]
COL = {name: i for i, name in enumerate(HEADER)}          # 欄名 → 0 起算的欄號
CACHE_TTL = 30
TW = timezone(timedelta(hours=8))

_lock = threading.Lock()
_cache = {"at": 0.0, "rows": None}


def now_tw():
    return datetime.now(TW)


def current_period():
    """本季，例如 2026-Q4。"""
    n = now_tw()
    return f"{n.year}-Q{(n.month - 1) // 3 + 1}"


def period_label(p):
    """2026-Q4 → 2026 年第 4 季"""
    y, q = p.split("-Q")
    return f"{y} 年第 {q} 季"


def _col_letter(i):
    return chr(ord("A") + i)


def _worksheet():
    sh = client.open_by_key(SHEET_ID)
    try:
        return sh.worksheet(WS_NAME)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=WS_NAME, rows=1000, cols=len(HEADER))
        ws.update(range_name=f"A1:{_col_letter(len(HEADER) - 1)}1", values=[HEADER])
        return ws


def _invalidate():
    with _lock:
        _cache["rows"] = None


def _load(ws=None, fresh=False):
    """{店編: {"row": 列號, 欄名: 值...}}"""
    with _lock:
        if not fresh and _cache["rows"] is not None and time.time() - _cache["at"] < CACHE_TTL:
            return _cache["rows"]
    ws = ws or _worksheet()
    rows = {}
    for i, r in enumerate(ws.get_all_values()[1:], start=2):
        r = [x.strip() for x in r] + [""] * (len(HEADER) - len(r))
        if not r[0]:
            continue
        d = {h: r[COL[h]] for h in HEADER}
        d["row"] = i
        rows[r[0]] = d
    with _lock:
        _cache["rows"] = rows
        _cache["at"] = time.time()
    return rows


def state(ids, fresh=False):
    """回傳指定店編的地圖資料（沒有資料的店編不會出現在結果中）。"""
    rows = _load(fresh=fresh)
    period = current_period()
    out = {}
    for sid in ids:
        d = rows.get(sid)
        if not d:
            continue
        try:
            lat, lng = float(d["緯度"]), float(d["經度"])
        except ValueError:
            lat = lng = None
        out[sid] = {
            "lat": lat, "lng": lng, "source": d["座標來源"], "geo_addr": d["定位地址"],
            "note": d["備註"], "note_by": d["備註修改者"], "note_at": d["備註時間"],
            "pm": d["PM季別"] == period, "pm_by": d["PM標記者"] if d["PM季別"] == period else "",
            "pm_at": d["PM時間"] if d["PM季別"] == period else "",
        }
    return out


def _apply(changes):
    """changes: [(店編, {欄名: 值})]。已存在的列只更新指定欄位，不存在的列新增。"""
    ws = _worksheet()
    rows = _load(ws, fresh=True)
    updates, appends = [], []
    for sid, fields in changes:
        if sid in rows:
            r = rows[sid]["row"]
            for k, v in fields.items():
                updates.append({"range": f"{_col_letter(COL[k])}{r}", "values": [[v]]})
        else:
            new = [""] * len(HEADER)
            new[0] = sid
            for k, v in fields.items():
                new[COL[k]] = v
            appends.append(new)
            rows[sid] = {"row": -1}      # 同一批重複的店編只新增一次
    if updates:
        ws.batch_update(updates, value_input_option="RAW")
    if appends:
        ws.append_rows(appends, value_input_option="RAW")
    _invalidate()


def save_geo(items):
    """items: [{"id","name","addr","lat","lng","source"}]"""
    _apply([(it["id"], {"店名": it["name"], "地址": it["addr"], "定位地址": it["addr"],
                        "緯度": f"{it['lat']:.6f}", "經度": f"{it['lng']:.6f}", "座標來源": it["source"]})
            for it in items])


def save_note(sid, name, addr, note, user):
    _apply([(sid, {"店名": name, "地址": addr, "備註": note, "備註修改者": user,
                   "備註時間": now_tw().strftime("%Y-%m-%d %H:%M")})])


def save_pm(sid, name, addr, done, user):
    if done:
        fields = {"PM季別": current_period(), "PM標記者": user, "PM時間": now_tw().strftime("%Y-%m-%d %H:%M")}
    else:
        fields = {"PM季別": "", "PM標記者": "", "PM時間": ""}
    _apply([(sid, {"店名": name, "地址": addr, **fields})])


# ---------- 地址 → 行政區 ----------
_DISTRICT_RE = re.compile(
    r"^\s*(?:\d{3,6})?\s*(?:臺灣省|台灣省|臺灣|台灣)?\s*"
    r"(?P<city>[一-鿿]{2}[市縣])?\s*"
    r"(?P<dist>[一-鿿]{1,3}?[區鄉鎮市])"
)


def district_of(addr):
    """「新北市五股區成泰路…」→「五股區」；解析不到回傳「其他」。"""
    m = _DISTRICT_RE.match(str(addr or "").replace(" ", ""))
    return m.group("dist") if m else "其他"
