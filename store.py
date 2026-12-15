"""Excel storage layer.
 - item.xlsx  -> current stock (Items sheet)
 - Bills.xlsx -> your past sales history, month by month (Sales sheet, Source = "history")
 - every new sale you record is added to the same Sales sheet and stock is reduced.
Everything lives in ONE master workbook: data/inventory.xlsx (sheets: Items, Sales)."""
import os, re, shutil, threading, datetime as dt
import pandas as pd
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
MASTER = os.path.join(DATA, "inventory.xlsx")
LOCK = threading.RLock()
ITEM_COLS = ["Code", "Description", "Article", "Category", "Qty", "CostRate", "SellPrice", "ReorderLevel"]
SALE_COLS = ["SaleID", "DateTime", "Code", "Description", "Article", "Category", "Qty", "Price", "Total", "Profit", "Source"]
PREFIX = {"handicraft": "HC", "lr": "LR", "throw": "TH", "bedsheets": "BS", "app items": "AV"}
MON = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6, "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
CATS = [
    ("Bedsheets & Quilts", ["b.s", "bedsheet", "bed sheet", "bedcover", "bed cover", "dohar", "quilt", "blanket", "diwan", "mattress", "fitted", "pillow", "bed server"]),
    ("Cushions & Covers", ["cushion", "lumber", "filler", "sofa", "cover", "12*", "16*", "14*"]),
    ("Towels & Bath", ["towel", "bath", "apron", "napkin"]),
    ("Mats, Runners & Rugs", ["durrie", "dari", "mat", "rug", "runner", "throw"]),
    ("Storage & Baskets", ["basket", "storage", "box", "organiser", "organizer", "bag", "hanger", "shelf", "laundry"]),
    ("Decor & Gifts", ["sculpture", "vase", "platter", "plate", "tea table", "lamp", "decor", "bird", "leaf"]),
]
S = {"items": None, "sales": None}
META = {"mtime": 0.0}


# ----------------------------------------------------------------- small helpers
def category_of(desc, fallback):
    d = str(desc).lower()
    for name, keys in CATS:
        if any(k in d for k in keys):
            return name
    return fallback or "Other"


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _txt(v):
    return "" if v is None or (isinstance(v, str) and v.startswith("=")) else str(v).strip()


def _art(v):
    """Article No. exactly as written in Excel (5104 stays 5104, 'Sr.no.22' stays 'Sr.no.22')."""
    if v is None or (isinstance(v, str) and v.startswith("=")):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s).lower()).strip()


def _stamp():
    META["mtime"] = os.path.getmtime(MASTER) if os.path.exists(MASTER) else 0.0


def refresh_if_changed():
    """If the master Excel file was edited by hand, load the new numbers automatically."""
    try:
        if os.path.getmtime(MASTER) == META["mtime"]:
            return False
        load()
        return True
    except Exception:
        return False


# ----------------------------------------------------------------- importers
def parse_items(path):
    """item.xlsx -> clean stock table (one row per product, Article No. kept as written)."""
    wb = load_workbook(path, data_only=False)
    rows = []
    for ws in wb:
        grid = [list(r) for r in ws.iter_rows(values_only=True)]
        hdr = next((i for i, r in enumerate(grid[:6]) if any(isinstance(c, str) and c.strip().lower().startswith("description") for c in r)), None)
        if hdr is None:
            continue
        h = [str(c).strip().lower() if c else "" for c in grid[hdr]]
        find = lambda k: next((j for j, c in enumerate(h) if c.startswith(k)), None)
        d, a, q, rt = find("description"), find("article"), find("quantity"), find("rate")
        am = find("amount") if find("amount") is not None else (rt or 3) + 1
        for r in grid[hdr + 1:]:
            desc = _txt(r[d]) if d < len(r) else ""
            if not desc or desc.lower().startswith("description"):
                continue
            qty = _num(r[q]) if q is not None and q < len(r) else None
            rate = _num(r[rt]) if rt is not None and rt < len(r) else None
            if rate is None:
                continue
            sell = next((x for x in (_num(r[j]) for j in range(am + 1, min(am + 4, len(r)))) if x and x >= rate), None)
            if sell is None:
                sell = round(rate * 1.3 / 10) * 10  # no selling price in file -> 30% markup, editable later
            rows.append(dict(Sheet=ws.title.strip(), Description=desc, Article=_art(r[a]) if a is not None and a < len(r) else "", Qty=int(qty or 0), CostRate=rate, SellPrice=sell))
    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=ITEM_COLS)
    df = df.groupby(["Sheet", "Description", "Article", "CostRate", "SellPrice"], as_index=False, sort=False)["Qty"].sum()
    df["Category"] = [category_of(x, s) for x, s in zip(df.Description, df.Sheet)]
    df["ReorderLevel"] = 2
    return df


def assign_codes(df, old=None):
    """Give every item a permanent code like HC-0001; keep old codes when re-importing."""
    old_map, counters = {}, {}
    if old is not None and len(old):
        old_map = {(norm(r.Description), norm(r.Article)): r.Code for r in old.itertuples()}
        for c in old["Code"]:
            p, _, n = str(c).partition("-")
            counters[p] = max(counters.get(p, 0), int(n) if n.isdigit() else 0)
    codes = []
    for r in df.itertuples():
        k = (norm(r.Description), norm(r.Article))
        if k in old_map:
            codes.append(old_map.pop(k)); continue
        sh = str(getattr(r, "Sheet", "AV"))
        p = PREFIX.get(sh.lower().strip(), sh.strip()[:2].upper() or "AV")
        counters[p] = counters.get(p, 0) + 1
        codes.append(f"{p}-{counters[p]:04d}")
    df = df.copy(); df["Code"] = codes
    return df[ITEM_COLS]


def _month_of(name):
    m = re.match(r"\s*([A-Za-z]+)\s*(\d{2})?\s*$", name)
    return (MON.get(m.group(1)[:3].lower()), int(m.group(2)) + 2000 if m and m.group(2) else None) if m else (None, None)


def _sheet_dates(names):
    """Bills sheets are named like 'June25' or just 'May'. Work out month+year for each sheet in order.
    Sheets whose name is not a month get None (their rows need real dates inside the sheet)."""
    parsed = [_month_of(n) for n in names]
    years = [y for _, y in parsed]
    for i in range(1, len(names)):  # forward: a sheet without a year follows the previous one
        if years[i] is None and years[i - 1] is not None and parsed[i][0]:
            years[i] = years[i - 1] + (1 if parsed[i][0] < (parsed[i - 1][0] or 0) else 0)
    if all(y is None for y in years):  # no sheet shows a year: the LAST monthly sheet is the latest month up to today
        last = max((i for i, (m, _) in enumerate(parsed) if m), default=None)
        if last is not None:
            now = dt.datetime.now(); years[last] = now.year if parsed[last][0] <= now.month else now.year - 1
    for i in range(len(names) - 2, -1, -1):  # backward: early sheets come before the first labelled year
        if years[i] is None and years[i + 1] is not None and parsed[i][0]:
            years[i] = years[i + 1] - (1 if parsed[i][0] > (parsed[i + 1][0] or 0) else 0)
    return [dt.datetime(y, m, 15) if m and y else None for (m, _), y in zip(parsed, years)]


def _is_app_sheet(ws):
    return ws.title.strip().lower().startswith("app sales")


def parse_history(path):
    """Bills.xlsx (many blocks per sheet) -> flat list: Date, Description, Article, Qty, Rate, App.
    Real dates in the sheet are used; otherwise the sheet's month (15th) is used.
    Sheets named 'App sales ...' are the sales this app wrote back earlier (App = True)."""
    wb = load_workbook(path, data_only=False)
    normal = [w for w in wb if not _is_app_sheet(w)]
    dates = dict(zip([w.title for w in normal], _sheet_dates([w.title for w in normal])))
    out, undated = [], 0
    for ws in wb:
        if _is_app_sheet(ws):
            for r in ws.iter_rows(min_row=2, values_only=True):
                d, desc, art, qty, rate = (list(r) + [None] * 5)[:5]
                if isinstance(d, dt.datetime) and _txt(desc) and _num(qty) and _num(rate) is not None:
                    out.append(dict(Date=d, Description=_txt(desc), Article=_art(art), Qty=float(qty), Rate=float(rate), App=True))
            continue
        grid = [list(r) for r in ws.iter_rows(values_only=True)]
        fallback = dates[ws.title]  # None when the sheet name is not a month
        for hr, r in enumerate(grid):
            for c, v in enumerate(r):
                if not (isinstance(v, str) and v.strip().lower().startswith("description")):
                    continue
                cur = fallback
                for rr in grid[hr + 1:]:
                    if c + 3 >= len(rr):
                        continue
                    desc = _txt(rr[c])
                    if desc.lower().startswith("description"):
                        break  # next block in the same column starts here
                    x = rr[c - 1] if c > 0 else None
                    if isinstance(x, dt.datetime) and x.year >= 2020:
                        cur = x
                    qty, rate = _num(rr[c + 2]), _num(rr[c + 3])
                    if desc and qty and qty > 0 and rate is not None:
                        if cur is None:
                            undated += 1; continue
                        out.append(dict(Date=cur, Description=desc, Article=_art(rr[c + 1]), Qty=qty, Rate=rate, App=False))
    df = pd.DataFrame(out, columns=["Date", "Description", "Article", "Qty", "Rate", "App"])
    df.attrs["undated"] = undated
    return df


def history_rows(hist, items):
    """Turn history lines into Sales rows. Products found in your stock list reuse the stock code; others get H-0001..."""
    idx = {(norm(r.Description), norm(r.Article)): (r.Code, r.Category) for r in items.itertuples()}
    hcodes, rows = {}, []
    for i, r in enumerate(hist.sort_values("Date", kind="stable").itertuples(), 1):
        k = (norm(r.Description), norm(r.Article))
        if k in idx:
            code, cat = idx[k]
        else:
            code = hcodes.setdefault(k, f"H-{len(hcodes) + 1:04d}"); cat = category_of(r.Description, "Other")
        q = int(r.Qty) if float(r.Qty).is_integer() else float(r.Qty)
        rows.append(dict(SaleID=i, DateTime=r.Date.strftime("%Y-%m-%d %H:%M:%S"), Code=code, Description=r.Description, Article=r.Article, Category=cat,
                         Qty=q, Price=r.Rate, Total=round(r.Qty * r.Rate, 2), Profit=0.0, Source="shop" if r.App else "history"))
    return pd.DataFrame(rows, columns=SALE_COLS)


def relink():
    """After the stock list changes, point history rows at the right stock codes."""
    s = S["sales"]; h = s.index[s["Source"] == "history"]
    if not len(h):
        return
    idx = {(norm(r.Description), norm(r.Article)): (r.Code, r.Category) for r in S["items"].itertuples()}
    known = {}
    for i in h:
        r = s.loc[i]; k = (norm(r.Description), norm(r.Article))
        if k in idx:
            s.loc[i, ["Code", "Category"]] = idx[k]
        else:
            if not str(r.Code).startswith("H-"):
                known.setdefault(k, None)
            elif k not in known or known[k] is None:
                known[k] = r.Code
    nxt = max([int(c[2:]) for c in s.loc[h, "Code"] if str(c).startswith("H-") and c[2:].isdigit()] or [0])
    for i in h:
        r = s.loc[i]; k = (norm(r.Description), norm(r.Article))
        if k not in idx and not str(r.Code).startswith("H-"):
            if known.get(k) is None:
                nxt += 1; known[k] = f"H-{nxt:04d}"
            s.loc[i, "Code"] = known[k]


# ----------------------------------------------------------------- persistence
def save():
    with LOCK:
        os.makedirs(DATA, exist_ok=True)
        try:
            with pd.ExcelWriter(MASTER, engine="openpyxl") as w:
                for name, key in (("Items", "items"), ("Sales", "sales")):
                    S[key].to_excel(w, sheet_name=name, index=False)
                    ws = w.sheets[name]
                    for col in ws.columns:
                        ws.column_dimensions[col[0].column_letter].width = min(40, max(10, max(len(str(c.value or "")) for c in col[:60]) + 2))
        except PermissionError:
            raise RuntimeError("Could not save: data/inventory.xlsx is open in Excel. Close it and try again.")
        _stamp()
    request_sync()


def load():
    with LOCK:
        fi, fb = os.path.join(DATA, "item.xlsx"), os.path.join(DATA, "Bills.xlsx")
        if os.path.exists(MASTER):
            x = pd.read_excel(MASTER, sheet_name=None, dtype={"Article": str})
            items = x.get("Items", pd.DataFrame(columns=ITEM_COLS)).copy()
            sales = x.get("Sales", pd.DataFrame(columns=SALE_COLS)).copy()
            items["Article"] = items["Article"].fillna("").astype(str)
            for c in SALE_COLS:
                if c not in sales.columns:
                    sales[c] = ""
            sales["Article"] = sales["Article"].fillna("").astype(str)
            sales = sales[sales["Source"] != "demo"].reset_index(drop=True)[SALE_COLS]  # old demo rows are dropped
            S["items"], S["sales"] = items, sales
            if not (sales["Source"] == "history").any() and os.path.exists(fb):  # first run with the new version
                add = history_rows(parse_history(fb), items)
                add = add[add["Source"] == "history"].copy()
                add["SaleID"] += int(sales["SaleID"].max()) if len(sales) else 0
                S["sales"] = pd.concat([sales, add], ignore_index=True)
                save()
            else:
                _stamp()
        else:
            S["items"] = assign_codes(parse_items(fi)) if os.path.exists(fi) else pd.DataFrame(columns=ITEM_COLS)
            S["sales"] = history_rows(parse_history(fb), S["items"]) if os.path.exists(fb) else pd.DataFrame(columns=SALE_COLS)
            save()
    return S


def _backup_file(path, label=None):
    """Timestamped safety copy in data/backup (keeps the newest 5 per file)."""
    if not os.path.exists(path):
        return
    os.makedirs(os.path.join(DATA, "backup"), exist_ok=True)
    stem = label or os.path.splitext(os.path.basename(path))[0]
    shutil.copy2(path, os.path.join(DATA, "backup", f"{stem}_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"))
    for f in sorted(x for x in os.listdir(os.path.join(DATA, "backup")) if x.startswith(stem + "_"))[:-5]:
        os.remove(os.path.join(DATA, "backup", f))


def _sheetnames(path):
    wb = load_workbook(path, read_only=True); names = list(wb.sheetnames); wb.close()
    return names


def import_files(item_path=None, bill_path=None):
    """Checks both files first (nothing changes if a check fails), then backs up and replaces the originals in data/."""
    with LOCK:
        new_items, hist = None, None
        if item_path:
            names = _sheetnames(item_path)
            monthly = sum(_month_of(n)[0] is not None for n in names if not n.strip().lower().startswith("app "))
            if len(names) >= 2 and monthly >= len(names) / 2:
                raise ValueError("The file in the STOCK box looks like a Bills / sales-history file (its sheets are named by month). Put it in the second box instead.")
            new_items = assign_codes(parse_items(item_path), S["items"])
            if new_items.empty:
                raise ValueError("No stock rows were found in the stock file. It needs the columns: Description, Article No., Quantity, Rate.")
        if bill_path:
            hist = parse_history(bill_path)
            if hist.empty:
                raise ValueError("No sales rows with a date were found in the sales-history file. Check you put Bills.xlsx in the SECOND box (sheets named like 'June25').")
            if hist.attrs.get("undated", 0) > len(hist):
                raise ValueError(f"Most rows in the sales-history file have no month or date ({hist.attrs['undated']} skipped). Sheets must be named by month, like 'June25', or contain dates. Did you put the stock file in this box?")
        _backup_file(MASTER, "inventory_before_import")
        for src, name in ((item_path, "item.xlsx"), (bill_path, "Bills.xlsx")):  # the uploaded files become the originals in data/
            if src:
                try:
                    _backup_file(os.path.join(DATA, name)); shutil.copy2(src, os.path.join(DATA, name))
                except PermissionError:
                    raise RuntimeError(f"data/{name} is open in Excel. Close it and import again.")
        if item_path:
            S["items"] = new_items; SYNC["items_sig"] = None
        if bill_path:
            add = history_rows(hist, S["items"]); SYNC["bills_sig"] = None
            has_app = (add["Source"] == "shop").any()  # file already holds the sales the app wrote earlier
            keep = S["sales"][S["sales"]["Source"] == "shop"] if not has_app else S["sales"].iloc[0:0]
            add["SaleID"] += int(keep["SaleID"].max()) if len(keep) else 0
            S["sales"] = pd.concat([add, keep], ignore_index=True)
        relink(); save()
    return len(S["items"]), int((S["sales"]["Source"] == "history").sum())


def history_info():
    s = S["sales"]; h = s.loc[s["Source"] == "history", "DateTime"].astype(str)
    if h.empty:
        return dict(lines=0, months=0, first="", last="")
    d = pd.to_datetime(h, errors="coerce").dropna()
    return dict(lines=int(len(h)), months=int(d.dt.to_period("M").nunique()), first=d.min().strftime("%b %Y"), last=d.max().strftime("%b %Y"))


# ----------------------------------------------------------------- operations
def find(code):
    m = S["items"].index[S["items"]["Code"].str.lower() == str(code).strip().lower()]
    return m[0] if len(m) else None


def sell(code, qty=1, price=None):
    with LOCK:
        i = find(code)
        if i is None:
            raise ValueError(f"No item with code '{code}'.")
        it = S["items"].loc[i]; qty = int(qty)
        if qty < 1:
            raise ValueError("Quantity must be at least 1.")
        if qty > it.Qty:
            raise ValueError(f"Only {int(it.Qty)} left in stock for {it.Description}.")
        price = float(price) if price not in (None, "") else float(it.SellPrice)
        sid = int(S["sales"]["SaleID"].max()) + 1 if len(S["sales"]) else 1
        row = dict(SaleID=sid, DateTime=dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), Code=it.Code, Description=it.Description, Article=it.Article,
                   Category=it.Category, Qty=qty, Price=price, Total=price * qty, Profit=(price - it.CostRate) * qty, Source="shop")
        old_i, old_s = S["items"].copy(), S["sales"].copy()
        S["items"].loc[i, "Qty"] = it.Qty - qty
        S["sales"] = pd.concat([S["sales"], pd.DataFrame([row])], ignore_index=True)
        try:
            save()
        except Exception:
            S["items"], S["sales"] = old_i, old_s; raise
        return row, int(it.Qty - qty)


def undo(sale_id):
    with LOCK:
        m = S["sales"].index[(S["sales"]["SaleID"] == int(sale_id)) & (S["sales"]["Source"] == "shop")]
        if not len(m):
            raise ValueError("Only sales recorded in this app can be undone.")
        s = S["sales"].loc[m[0]]; i = find(s.Code)
        if i is not None:
            S["items"].loc[i, "Qty"] += s.Qty
        S["sales"] = S["sales"].drop(m[0]).reset_index(drop=True)
        save()


def add_item(desc, article, category, qty, cost, price, reorder=2):
    with LOCK:
        if not desc.strip():
            raise ValueError("Description is required.")
        n = max([int(c.split("-")[1]) for c in S["items"]["Code"] if str(c).startswith("AV-") and c.split("-")[1].isdigit()] or [0]) + 1
        row = dict(Code=f"AV-{n:04d}", Description=desc.strip(), Article=_art(article), Category=category or category_of(desc, "Other"),
                   Qty=int(qty or 0), CostRate=float(cost or 0), SellPrice=float(price or 0), ReorderLevel=int(reorder or 2))
        S["items"] = pd.concat([S["items"], pd.DataFrame([row])], ignore_index=True)
        relink(); save()
        return row


def update_item(code, **kw):
    with LOCK:
        i = find(code)
        if i is None:
            raise ValueError("Item not found.")
        for k, v in kw.items():
            if v not in (None, "") and k in ("Qty", "CostRate", "SellPrice", "ReorderLevel", "Description", "Article", "Category"):
                S["items"].loc[i, k] = v
        save()


def restock(code, n):
    with LOCK:
        i = find(code)
        if i is None:
            raise ValueError("Item not found.")
        S["items"].loc[i, "Qty"] += int(n); save()


def delete_item(code):
    with LOCK:
        i = find(code)
        if i is not None:
            S["items"] = S["items"].drop(i).reset_index(drop=True); save()


# ----------------------------------------------------------------- write-back to the ORIGINAL files
# After every change the app also updates data/item.xlsx (stock quantities, in place) and data/Bills.xlsx
# (new sales, one 'App sales <Mon yy>' sheet per month). A backup of each file is made once per session.
SYNC = {"dirty": False, "busy": False, "error": "", "last": "", "backed": set(), "items_sig": None, "bills_sig": None}
_SYNC_LOCK, _SYNC_START = threading.Lock(), threading.Lock()
BACKUPS = os.path.join(DATA, "backup")


def _backup_once(path):
    if path in SYNC["backed"] or not os.path.exists(path):
        return
    os.makedirs(BACKUPS, exist_ok=True)
    stem = os.path.splitext(os.path.basename(path))[0]
    shutil.copy2(path, os.path.join(BACKUPS, f"{stem}_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"))
    for f in sorted(x for x in os.listdir(BACKUPS) if x.startswith(stem + "_"))[:-5]:
        os.remove(os.path.join(BACKUPS, f))
    SYNC["backed"].add(path)


def _save_atomic(wb, path):
    tmp = path + ".tmp"
    wb.save(tmp)
    try:
        os.replace(tmp, path)
    except Exception:
        os.path.exists(tmp) and os.remove(tmp); raise


def _key(desc, art, cost):
    return (norm(desc), norm(art), round(float(cost or 0), 2))


def _write_items(items):
    path = os.path.join(DATA, "item.xlsx")
    if not os.path.exists(path):
        return
    master = {}
    for r in items.itertuples():
        k = _key(r.Description, r.Article, r.CostRate); master[k] = master.get(k, 0) + int(r.Qty)
    sig = tuple(sorted(master.items())) + tuple(sorted(items["Code"]))
    if SYNC["items_sig"] == sig:
        return
    wb = load_workbook(path)
    refs = {}
    for ws in wb:
        if ws.title.strip().lower() == "app items":
            continue
        rows = list(ws.iter_rows())
        hdr = next((i for i, row in enumerate(rows[:6]) if any(isinstance(c.value, str) and c.value.strip().lower().startswith("description") for c in row)), None)
        if hdr is None:
            continue
        h = [str(c.value).strip().lower() if c.value else "" for c in rows[hdr]]
        find = lambda k: next((j for j, c in enumerate(h) if c.startswith(k)), None)
        d, a, q, rt = find("description"), find("article"), find("quantity"), find("rate")
        if None in (d, q, rt):
            continue
        for row in rows[hdr + 1:]:
            desc, rate = _txt(row[d].value), _num(row[rt].value)
            if not desc or desc.lower().startswith("description") or rate is None:
                continue
            refs.setdefault(_key(desc, _art(row[a].value) if a is not None else "", rate), []).append(row[q])
    changed = False
    for k, cells in refs.items():  # put the app's stock numbers into the original quantity cells
        vals = [_num(c.value) or 0 for c in cells]; total, want = sum(vals), master.get(k, 0)
        if want == total:
            continue
        changed = True
        if want > total:
            cells[0].value = int(vals[0] + want - total)
        else:
            rem = want
            for c, v in zip(cells, vals):
                nv = min(v, rem); rem -= nv; c.value = int(nv)
    new = [r for r in items.itertuples() if _key(r.Description, r.Article, r.CostRate) not in refs]
    if "App items" in wb.sheetnames:
        del wb["App items"]; changed = True
    if new:  # items added inside the app go to their own sheet
        ws = wb.create_sheet("App items"); changed = True
        ws.append(["Description of goods", "Article No.", "Quantity", "Rate", "Amount", "Selling price", "Code"])
        for i, r in enumerate(new, 2):
            art = int(r.Article) if str(r.Article).isdigit() else r.Article
            ws.append([r.Description, art, int(r.Qty), float(r.CostRate), f"=C{i}*D{i}", float(r.SellPrice), r.Code])
        for col, w in zip("ABCDEFG", (34, 14, 10, 10, 10, 13, 10)):
            ws.column_dimensions[col].width = w
    if changed:
        _backup_once(path); _save_atomic(wb, path)
    SYNC["items_sig"] = sig


def _write_bills(sales):
    path = os.path.join(DATA, "Bills.xlsx")
    if not os.path.exists(path):
        return
    shop = sales[sales["Source"] == "shop"]
    sig = (len(shop), int(shop["SaleID"].max()) if len(shop) else 0, round(float(shop["Total"].sum()), 2))
    if SYNC["bills_sig"] == sig:
        return
    if not len(shop):  # nothing to write; only open the file if old app sheets must be removed
        ro = load_workbook(path, read_only=True); has = any(n.strip().lower().startswith("app sales") for n in ro.sheetnames); ro.close()
        if not has:
            SYNC["bills_sig"] = sig; return
    wb = load_workbook(path)
    for n in [n for n in wb.sheetnames if n.strip().lower().startswith("app sales")]:
        del wb[n]
    if len(shop):
        sh = shop.copy(); sh["DT"] = pd.to_datetime(sh["DateTime"])
        for per, g in sh.groupby(sh["DT"].dt.to_period("M")):
            ws = wb.create_sheet(f"App sales {per.strftime('%b %y')}")
            ws.append(["Date", "Description of goods", "Article No.", "Quantity", "Rate", "Amount"])
            for i, r in enumerate(g.sort_values("DT").itertuples(), 2):
                art = int(r.Article) if str(r.Article).isdigit() else r.Article
                ws.append([r.DT.to_pydatetime(), r.Description, art, float(r.Qty), float(r.Price), f"=D{i}*E{i}"])
                ws.cell(i, 1).number_format = "dd-mmm-yy"
            for col, w in zip("ABCDEF", (12, 34, 14, 10, 10, 10)):
                ws.column_dimensions[col].width = w
    _backup_once(path); _save_atomic(wb, path)
    SYNC["bills_sig"] = sig


def sync_originals():
    """Write the current numbers into item.xlsx and Bills.xlsx. Returns True if both worked."""
    with _SYNC_LOCK:
        with LOCK:
            items, sales = S["items"].copy(), S["sales"].copy()
        errs = []
        for name, fn, data in (("item.xlsx", _write_items, items), ("Bills.xlsx", _write_bills, sales)):
            try:
                fn(data)
            except PermissionError:
                errs.append(f"{name} is open in Excel. Close it and it will update by itself.")
            except Exception as e:
                errs.append(f"{name}: {e}")
        SYNC["error"] = " ".join(errs)
        if not errs:
            SYNC["last"] = dt.datetime.now().strftime("%H:%M:%S")
        return not errs


def _worker():
    try:
        while SYNC["dirty"]:
            SYNC["dirty"] = False
            if not sync_originals():
                SYNC["dirty"] = True  # try again later (file was busy)
                break
    finally:
        SYNC["busy"] = False


def request_sync():
    SYNC["dirty"] = True
    with _SYNC_START:
        if SYNC["busy"]:
            return
        SYNC["busy"] = True
    threading.Thread(target=_worker, daemon=True).start()
