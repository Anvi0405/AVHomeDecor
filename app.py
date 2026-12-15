"""AV Home Decor - Smart Sales Assistant.
START HERE:  python app.py   ->  then open the address it prints (usually http://127.0.0.1:5000)
(app.py automatically loads store.py and ml.py. You never run those two directly.)"""
import os, time, socket, atexit, threading, webbrowser, datetime as dt
from functools import wraps
from flask import Flask, request, session, redirect, url_for, render_template, jsonify, send_file
from werkzeug.security import generate_password_hash, check_password_hash
import store, ml

# ---- OWNER LOGIN (change these two lines to change the credentials) ----
OWNER_NAME = "Anvi"
PASSWORD_HASH = generate_password_hash("anvi$0405")
# ------------------------------------------------------------------------
app = Flask(__name__)
app.secret_key = os.environ.get("AV_SECRET", "av-home-decor-change-me-2026")
store.load()
store.request_sync()                 # bring item.xlsx and Bills.xlsx up to date with the master file
atexit.register(store.sync_originals)  # and once more when the website is stopped


@app.before_request
def sync_excel():
    """If inventory.xlsx was edited in Excel, pick up the changes automatically."""
    if request.path.startswith("/api/") and request.path != "/api/reload":
        store.refresh_if_changed()


def login_required(f):
    @wraps(f)
    def w(*a, **k):
        if not session.get("owner"):
            return (jsonify(error="Please sign in again."), 401) if request.path.startswith("/api/") else redirect(url_for("login"))
        return f(*a, **k)
    return w


def safe(f):
    @wraps(f)
    def w(*a, **k):
        try:
            return f(*a, **k)
        except (ValueError, RuntimeError) as e:
            return jsonify(error=str(e)), 400
    return w


def row_json(r):
    return dict(code=r.Code, name=r.Description, article=str(r.Article), category=r.Category, qty=int(r.Qty), cost=float(r.CostRate), price=float(r.SellPrice), reorder=int(r.ReorderLevel))


# ------------------------------------------------------------ pages
@app.route("/")
@app.route("/index.html")
@app.route("/login.html")
def home():
    return redirect(url_for("dashboard" if session.get("owner") else "login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    err = None
    if request.method == "POST":
        u, p = request.form.get("owner", "").strip(), request.form.get("password", "")
        if u.lower() == OWNER_NAME.lower() and check_password_hash(PASSWORD_HASH, p):
            session["owner"] = OWNER_NAME
            return redirect(url_for("dashboard"))
        time.sleep(0.8); err = "That owner name or password isn't right. Please try again."
    return render_template("login.html", error=err)


@app.route("/logout")
def logout():
    session.clear(); return redirect(url_for("login"))


@app.route("/app")
@login_required
def dashboard():
    return render_template("app.html", owner=session["owner"])


@app.route("/ping")
def ping():
    return "AV Home Decor server is running OK"


@app.errorhandler(404)
def not_found(e):
    return (jsonify(error="Not found"), 404) if request.path.startswith("/api/") else redirect(url_for("home"))


@app.get("/labels")
@login_required
def labels():
    return render_template("labels.html", items=[row_json(r) for r in store.S["items"].itertuples()])


@app.get("/download/excel")
@login_required
def dl_excel():
    return send_file(store.MASTER, as_attachment=True, download_name="AV_Home_Decor_inventory.xlsx")


# ------------------------------------------------------------ data API
@app.get("/api/status")
def status():
    if not session.get("owner"):
        return jsonify(error="Please sign in again."), 401
    m = store.META["mtime"]; s = store.S["sales"]
    if store.SYNC["dirty"] and not store.SYNC["busy"]:
        store.request_sync()  # retry if a file was busy
    return jsonify(hist=store.history_info(), sync_error=store.SYNC["error"], sync_last=store.SYNC["last"], version=m, saved=dt.datetime.fromtimestamp(m).strftime("%d %b, %H:%M:%S"), items=len(store.S["items"]), sales=int((s["Source"] == "shop").sum()), history=int((s["Source"] == "history").sum()))


@app.get("/api/analytics")
@login_required
def analytics():
    return jsonify(ml.analyse(store.S["items"], store.S["sales"]))


@app.get("/api/items")
@login_required
def items():
    it = store.S["items"]; q = request.args.get("q", "").strip(); cat = request.args.get("cat", "")
    if cat: it = it[it.Category == cat]
    if request.args.get("low") == "1": it = it[it.Qty <= it.ReorderLevel]
    if q:
        hits = ml.recognize(q, it, 60)
        it = it.loc[[i for i, _ in hits]] if hits else it.iloc[0:0]
    return jsonify(items=[row_json(r) for r in it.head(150).itertuples()], total=int(len(it)), categories=sorted(store.S["items"].Category.unique()))


@app.get("/api/recognize")
@login_required
def recognize():
    it = store.S["items"]
    return jsonify(matches=[dict(row_json(next(it.loc[[i]].itertuples())), confidence=round(c, 2)) for i, c in ml.recognize(request.args.get("q", ""), it, 6)])


@app.get("/api/popular")
@login_required
def popular():
    return jsonify(items=ml.popular(store.S["items"], store.S["sales"]))


@app.post("/api/sell")
@login_required
@safe
def sell():
    d = request.get_json()
    row, left = store.sell(d.get("code", ""), d.get("qty", 1), d.get("price"))
    return jsonify(sale=row, left=left, message=f"Sold {row['Qty']} × {row['Description']} for {ml.inr(row['Total'])}. {left} left in stock.")


@app.post("/api/undo")
@login_required
@safe
def undo():
    store.undo(request.get_json()["sale_id"]); return jsonify(ok=True)


@app.get("/api/sales/recent")
@login_required
def recent():
    s = store.S["sales"]; s = s[s["Source"] == "shop"].tail(12).iloc[::-1]
    return jsonify(sales=[dict(id=int(r.SaleID), time=str(r.DateTime)[:16], code=r.Code, name=r.Description, article=str(r.Article), qty=int(r.Qty), total=float(r.Total)) for r in s.itertuples()])


@app.post("/api/items")
@login_required
@safe
def add():
    d = request.get_json()
    return jsonify(item=store.add_item(d.get("description", ""), d.get("article", ""), d.get("category", ""), d.get("qty"), d.get("cost"), d.get("price"), d.get("reorder", 2)))


@app.post("/api/items/<code>/restock")
@login_required
@safe
def restock(code):
    store.restock(code, request.get_json()["qty"]); return jsonify(ok=True)


@app.put("/api/items/<code>")
@login_required
@safe
def edit(code):
    d = request.get_json()
    store.update_item(code, Qty=d.get("qty"), SellPrice=d.get("price"), CostRate=d.get("cost"), ReorderLevel=d.get("reorder"), Description=d.get("name"))
    return jsonify(ok=True)


@app.delete("/api/items/<code>")
@login_required
def remove(code):
    store.delete_item(code); return jsonify(ok=True)


@app.post("/api/chat")
@login_required
def chat():
    return jsonify(answer=ml.chat(request.get_json().get("q", ""), store.S["items"], store.S["sales"]))


@app.post("/api/upload")
@login_required
@safe
def upload():
    paths = {}
    for key in ("items", "bills"):
        f = request.files.get(key)
        if f and f.filename:
            p = os.path.join(store.DATA, f"_upload_{key}.xlsx"); f.save(p); paths[key] = p
    if not paths:
        raise ValueError("Choose at least one Excel file.")
    try:
        n_items, n_hist = store.import_files(paths.get("items"), paths.get("bills"))
    except (ValueError, RuntimeError):
        raise  # a clear message for the owner, shown as it is
    except Exception as e:
        raise ValueError(f"Could not read that file: {e}")
    finally:
        for p in paths.values(): os.path.exists(p) and os.remove(p)
    return jsonify(message=f"Imported. {n_items} items in stock and {n_hist} sales-history lines are now in your master Excel file.")


@app.post("/api/reload")
@login_required
def reload_():
    store.load(); return jsonify(message="Reloaded from data/inventory.xlsx")


if __name__ == "__main__":
    port = next((p for p in range(5000, 5020) if socket.socket().connect_ex(("127.0.0.1", p)) != 0), 5000)
    print(f"\n  AV Home Decor is running ->  http://127.0.0.1:{port}   (Ctrl+C to stop)\n")
    threading.Timer(1.5, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    app.run(host="127.0.0.1", port=port, debug=False)
