"""Machine learning + analytics (no internet or API key needed).
 1. Hero score        - weighted percentile ranking of units, revenue and recent sales
 2. K-Means           - groups products into Best Seller / Average / Slow Mover
 3. Linear regression - month-wise demand forecast for next month
 4. TF-IDF similarity - item recognition from a code, name or article number
 5. Rules + intents   - reorder alerts and the chat assistant"""
import re, math
import numpy as np, pandas as pd
from sklearn.cluster import KMeans
from sklearn.preprocessing import StandardScaler
from sklearn.linear_model import LinearRegression
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def inr(n):
    n = int(round(float(n))); s = str(abs(n))
    if len(s) > 3:
        s = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", s[:-3]) + "," + s[-3:]
    return ("-" if n < 0 else "") + "₹" + s


def prep(sales):
    s = sales.copy()
    if s.empty:
        return s
    s["DateTime"] = pd.to_datetime(s["DateTime"])
    s["Date"] = s["DateTime"].dt.normalize()
    s["Month"] = s["Date"].dt.to_period("M")
    for c in ("Qty", "Price", "Total", "Profit"):
        s[c] = pd.to_numeric(s[c], errors="coerce").fillna(0)
    return s


# ---------------------------------------------------------------- 4. item recognition
def recognize(q, items, n=6):
    q = str(q).strip()
    if not q or items.empty:
        return []
    ex = items[items["Code"].str.lower() == q.lower()]
    if len(ex):
        return [(ex.index[0], 1.0)]
    corpus = (items["Code"] + " " + items["Description"] + " " + items["Article"].astype(str) + " " + items["Category"]).str.lower()
    vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(2, 4)).fit(corpus)
    sim = cosine_similarity(vec.transform([q.lower()]), vec.transform(corpus))[0] + 0.5 * corpus.str.contains(re.escape(q.lower())).values
    top = np.argsort(-sim)[:n]
    return [(items.index[i], float(min(1, sim[i]))) for i in top if sim[i] > 0.15]


# ---------------------------------------------------------------- 3. forecasting
def forecast_month(y):
    """y = units sold per month (oldest -> newest, last 12 months). Weighted linear regression, recent months count more."""
    nz = np.nonzero(y)[0]
    if len(nz) == 0:
        return 0.0, "no recent sales"
    y = y[nz[0]:]; n = len(y)
    if n >= 4 and (y > 0).sum() >= 3:
        lr = LinearRegression().fit(np.arange(n).reshape(-1, 1), y, sample_weight=np.exp(np.linspace(-1, 0, n)))
        return max(0.0, float(lr.predict([[n]])[0])), "trend regression"
    return float(y.sum() / max(n, 3)), "average per month"


def popular(items, sales, n=12):
    """Quick-sell tiles: in-stock items that sold most in the last 2 months of your data."""
    s = prep(sales)
    it = items[items.Qty > 0]
    if s.empty or it.empty:
        return [dict(code=r.Code, name=r.Description, article=r.Article, price=float(r.SellPrice), qty=int(r.Qty), hot=0) for r in it.head(n).itertuples()]
    asof = s.Date.max()
    rec = s[s.Date > asof - pd.Timedelta(days=60)].groupby("Code")["Qty"].sum()
    allt = s.groupby("Code")["Qty"].sum()
    score = (rec * 3).add(allt, fill_value=0).reindex(it.Code).fillna(0).sort_values(ascending=False)
    meta = it.set_index("Code"); out = []
    for c, v in score.head(n).items():
        r = meta.loc[c]
        out.append(dict(code=c, name=r.Description, article=str(r.Article), price=float(r.SellPrice), qty=int(r.Qty), hot=round(float(rec.get(c, 0)), 1)))
    return out


# ---------------------------------------------------------------- main analytics
def analyse(items, sales):
    today = pd.Timestamp.now().normalize()
    s = prep(sales); it = items.copy(); meta = it.set_index("Code")
    A = dict(has_sales=not s.empty, tiers={"Best Seller": [], "Average": [], "Slow Mover": []}, ranking=[], forecast=[], forecast_cat=[], alerts=[], monthly=None, category=None, insights=[])
    A["kpis"] = dict(items=int(len(it)), units=int(it.Qty.sum()), stock_value=float((it.Qty * it.CostRate).sum()), out=int((it.Qty <= 0).sum()), alerts=0,
                     today_rev=0.0, today_units=0, latest_label="", latest_rev=0.0, latest_units=0)
    if s.empty:
        A["insights"] = ["👋 No sales history yet. Import Bills.xlsx in the Excel & data page, or sell an item on the Sell page."]
        return A
    asof = s.Date.max(); am = asof.to_period("M")
    A["range"] = f"{s.Date.min().strftime('%b %Y')} – {asof.strftime('%b %Y')}"
    real = s[s.Source != "history"]; t = real[real.Date == today]; lm = s[s.Month == am]
    A["kpis"].update(today_rev=float(t.Total.sum()), today_units=int(t.Qty.sum()), latest_label=am.strftime("%b %Y"), latest_rev=float(lm.Total.sum()), latest_units=int(lm.Qty.sum()))

    # product x month table
    P = s.groupby(["Code", "Month"])["Qty"].sum().unstack(fill_value=0)
    P = P.reindex(columns=pd.period_range(P.columns.min(), am, freq="M"), fill_value=0)
    g = s.groupby("Code").agg(units=("Qty", "sum"), revenue=("Total", "sum"), profit=("Profit", "sum"), last=("Date", "max"), name=("Description", "first"), article=("Article", "first"), category=("Category", "first"))
    g["recent"] = s[s.Date > asof - pd.Timedelta(days=60)].groupby("Code")["Qty"].sum().reindex(g.index).fillna(0)
    g["months_since"] = (asof - g["last"]).dt.days / 30

    # 1. hero score (percentile ranks); profit is only used when profit data exists
    rk = lambda x: x.rank(pct=True) if len(x) > 1 else pd.Series(1.0, index=x.index)
    if g.profit.abs().sum() > 0:
        g["score"] = 100 * (0.35 * rk(g.units) + 0.25 * rk(g.revenue) + 0.20 * rk(g.profit) + 0.20 * rk(g.recent))
    else:
        g["score"] = 100 * (0.45 * rk(g.units) + 0.30 * rk(g.revenue) + 0.25 * rk(g.recent))

    # 2. K-Means tiers
    tier = None
    if len(g) >= 6:
        X = StandardScaler().fit_transform(np.c_[np.log1p(g.units), np.log1p(g.revenue), g.recent, -g.months_since])
        if len(np.unique(X, axis=0)) >= 3:
            lab = KMeans(3, n_init=10, random_state=42).fit_predict(X)
            order = g.groupby(lab)["score"].mean().sort_values(ascending=False).index.tolist()
            nm = {order[0]: "Best Seller", order[1]: "Average", order[2]: "Slow Mover"}
            tier = [nm[l] for l in lab]
    g["tier"] = tier or ["Best Seller" if x >= 66 else "Average" if x >= 33 else "Slow Mover" for x in g.score]

    # trend: last 3 months vs the 3 before
    l3, p3 = P.iloc[:, -3:].sum(1), P.iloc[:, -6:-3].sum(1)
    def trend(c):
        a, b = l3.get(c, 0), p3.get(c, 0)
        return "–" if a == 0 and b == 0 else "new" if b == 0 else "up" if a > b * 1.2 else "down" if a < b * 0.8 else "steady"

    # 3. forecast next month for every product
    fc = {}
    for c in P.index:
        f, how = forecast_month(P.loc[c].values[-12:].astype(float))
        if f > 0:
            fc[c] = (f, how)
    stock = lambda c: int(meta.loc[c, "Qty"]) if c in meta.index else None
    rows = [dict(code=c, name=r["name"], article=str(r.article or ""), category=r.category, units=round(float(r.units), 1), revenue=float(r.revenue), score=round(float(r.score), 1),
                 tier=r.tier, stock=stock(c), trend=trend(c)) for c, r in g.sort_values("score", ascending=False).iterrows()]
    A["ranking"] = rows
    A["tiers"] = {k: [x for x in rows if x["tier"] == k] for k in A["tiers"]}
    nxt = am + 1
    A["next_label"] = nxt.strftime("%b %Y")
    top = sorted(fc.items(), key=lambda kv: -kv[1][0])[:10]
    A["forecast"] = [dict(code=c, name=g.loc[c, "name"], article=str(g.loc[c, "article"] or ""), next=round(f, 1), method=h, stock=stock(c), trend=trend(c)) for c, (f, h) in top]
    cat = {}
    for c, (f, _) in fc.items():
        cat[g.loc[c, "category"]] = cat.get(g.loc[c, "category"], 0) + f
    stk = it.groupby("Category")["Qty"].sum()
    A["forecast_cat"] = [dict(category=k, next=round(v, 1), stock=int(stk.get(k, 0))) for k, v in sorted(cat.items(), key=lambda kv: -kv[1])[:6]]

    # reorder alerts (only for products that are expected to sell)
    alerts = []
    for c, (f, _) in fc.items():
        if f < 2:
            continue  # only products expected to sell 2+ units next month
        q = stock(c) or 0; cover = q / (f / 30)
        lvl = "Out of stock" if q <= 0 else "Critical" if cover < 7 else "Low" if cover < 14 else None
        if lvl:
            alerts.append(dict(code=c, name=g.loc[c, "name"], article=str(g.loc[c, "article"] or ""), stock=q, in_list=c in meta.index, level=lvl, need=max(1, math.ceil(f * 1.2 - q)), next=round(f, 1)))
    order = {"Out of stock": 0, "Critical": 1, "Low": 2}
    alerts.sort(key=lambda a: (order[a["level"]], -a["next"]))
    A["kpis"]["alerts"] = len(alerts); A["alerts"] = alerts[:40]

    # month-wise chart + next month total
    M = s.groupby("Month").agg(units=("Qty", "sum"), rev=("Total", "sum")).reindex(pd.period_range(s.Month.min(), am, freq="M"), fill_value=0)
    y = M.units.values[-12:].astype(float)
    nu = max(0.0, float(LinearRegression().fit(np.arange(len(y)).reshape(-1, 1), y).predict([[len(y)]])[0])) if len(y) >= 3 else float(y.mean())
    M24 = M.tail(24)
    A["monthly"] = dict(labels=[p.strftime("%b %y") for p in M24.index], units=[float(v) for v in M24.units], revenue=[float(v) for v in M24.rev], next_label=nxt.strftime("%b %y"), next_units=round(nu))
    c2 = s.groupby("Category")["Total"].sum().sort_values(ascending=False)
    A["category"] = dict(labels=list(c2.index), values=[float(v) for v in c2.values])

    # insights
    out = []
    if A["tiers"]["Best Seller"]:
        b = A["tiers"]["Best Seller"][0]
        out.append(f"🏆 Hero product: {b['name']} (Article {b['article'] or '–'}) with {b['units']:g} sold and {inr(b['revenue'])} sales.")
    out.append(f"🔮 Expected next month ({A['next_label']}): about {round(nu)} units overall.")
    if am - 1 in M.index and M.units[am - 1] > 0:
        a, b2 = M.units[am], M.units[am - 1]
        out.append(f"📅 {am.strftime('%b %Y')}: {a:.0f} units vs {b2:.0f} in {(am - 1).strftime('%b %Y')} ({'↑' if a >= b2 else '↓'}{abs(a - b2) / b2 * 100:.0f}%).")
    if len(c2): out.append(f"📈 {c2.index[0]} brings in the most sales ({inr(c2.iloc[0])}).")
    nostock = [a for a in alerts if a["stock"] <= 0]
    if nostock: out.append(f"⚠️ {len(nostock)} products that sell regularly have no stock left. See the reorder list.")
    unsold = it[(it.Qty > 0) & (~it.Code.isin(g.index))]
    if len(unsold): out.append(f"💤 {len(unsold)} items in stock have no sales in your history ({inr((unsold.Qty * unsold.CostRate).sum())} at cost).")
    A["insights"] = out
    return A


# ---------------------------------------------------------------- 5. chat assistant
def chat(q, items, sales):
    A = analyse(items, sales); ql = q.lower(); s = prep(sales)
    has = lambda *w: any(x in ql for x in w)
    if has("hello", "help", "what can you") or ql.strip() in ("hi", "hey"):
        return "Hi! Ask me: best sellers, slow items, what to reorder, forecast, sales in october 2026, profit, stock of cushion, or an article number like 5104."
    mon = next((m for m in MONTHS if re.search(rf"\b{m}[a-z]*\b", ql)), None)
    if mon and not s.empty:
        yr = re.search(r"\b(20\d\d)\b", ql); sub = s[s.Date.dt.month == MONTHS[mon]]
        if yr: sub = sub[sub.Date.dt.year == int(yr.group(1))]
        elif len(sub): sub = sub[sub.Date.dt.year == sub.Date.dt.year.max()]
        if sub.empty: return "I have no sales for that month."
        t3 = sub.groupby(["Description", "Article"])["Qty"].sum().sort_values(ascending=False).head(3)
        return f"{sub.Date.iloc[0].strftime('%B %Y')}: {sub.Qty.sum():g} units, {inr(sub.Total.sum())}. Top items: " + "; ".join(f"{d} {a} ({q:g})" for (d, a), q in t3.items())
    if has("reorder", "low stock", "running out", "restock", "out of stock", "alert", "buy more"):
        a = A["alerts"][:6]
        return "Nothing needs restocking right now. 🎉" if not a else "Restock soon:\n" + "\n".join(f"• {x['name']} {x['article']}: {x['stock']} left, order ~{x['need']} ({x['level']})" for x in a)
    if has("best", "top", "hero", "popular", "most sold"):
        r = A["ranking"][:5]
        return "No sales yet." if not r else "Hero products:\n" + "\n".join(f"{i+1}. {x['name']} (Article {x['article'] or '–'}): {x['units']:g} sold, {inr(x['revenue'])}" for i, x in enumerate(r))
    if has("slow", "worst", "not selling", "dead", "least"):
        t = A["tiers"]["Slow Mover"]
        return "No slow movers found." if not t else "Slowest sellers:\n" + "\n".join(f"• {x['name']} {x['article']}: {x['units']:g} sold" for x in t[-5:])
    if has("forecast", "predict", "next month", "demand", "expect"):
        f = A["forecast"][:5]
        return "Not enough history yet." if not f else f"Expected next month ({A['next_label']}):\n" + "\n".join(f"• {x['name']} {x['article']}: ~{round(x['next'])} units" for x in f)
    if has("profit", "revenue", "sales", "earn", "income", "sold", "turnover"):
        if s.empty: return "No sales yet."
        d = s[s.Date == pd.Timestamp.now().normalize()] if has("today") else s
        return f"{'Today' if has('today') else 'All time'}: {d.Qty.sum():g} units, sales {inr(d.Total.sum())}."
    if has("category", "categories"):
        c = A["category"]
        return "No sales yet." if not c else "Sales by category:\n" + "\n".join(f"• {l}: {inr(v)}" for l, v in zip(c["labels"], c["values"]))
    words = re.sub(r"\b(stock|of|how|many|do|i|have|price|cost|rate|available|is|the|what|in|for|a|an|much|left|article|no|number)\b", " ", ql).strip()
    m = recognize(words, items, 3)
    if m:
        return "\n".join(f"• {items.loc[i,'Description']} (Article {items.loc[i,'Article'] or '–'}, code {items.loc[i,'Code']}): {int(items.loc[i,'Qty'])} in stock, price {inr(items.loc[i,'SellPrice'])}" for i, _ in m)
    return "I'm not sure yet. Try: 'best sellers', 'what should I reorder', 'sales in october', 'forecast', or 'stock of cushion'."
