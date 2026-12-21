# -*- coding: utf-8 -*-
"""noon_paycheck.py — ربط تقرير المبيعات (Noon_SalesReport_API) بكشوف نون ودفعاتها.
  1) apply_sales_status(): بيشيل من «اتسلّمت ولسه ماظهرتش» الأوردرات اللي حالتها في تقرير المبيعات مرتجع/ملغي (زي CIR).
  2) render_pay_months(): كل كشف/دفعة غطّت أوردرات أنهي شهور.
  3) render_sold_unpaid(): اللي اتباع (حسب تقرير المبيعات) وموقفه من الدفع، بالشهر.
كل الدوال بتاخد q = _pg_q بتاعة التطبيق (بترجّع (أعمدة، صفوف)). مفيش كتابة في القاعدة."""
import re

try:
    import acct_sql as _A
    _nt = _A._nt
except Exception:                                        # احتياطي لو الملف مش جنبنا
    def _nt(c):
        return "COALESCE(NULLIF(regexp_replace(COALESCE(%s,''),'[^0-9.-]','','g'),'')::double precision,0)" % c

# حالات تقرير المبيعات اللي مش «بيع» — تتعدّل من الشاشة. CIR = Customer Initiated Return (مرتجع من العميل).
DEFAULT_NOT_SALE_RE = re.compile(r"(^|[^a-z])(cir|ret|rto|rtv|return|cancel|reject|lost|undeliver)", re.I)
BEFORE_STMT_DAYS = 14          # أوردر اتسلّم قبل أقدم كشف محمّل بأكتر من كده = كشفه مش عندنا أصلاً


def _cols(q, title):
    c, r = q("SELECT table_name, headers, col_names FROM sheet_copy._meta WHERE tab_title = %s", (title,))
    if not r:
        return None, {}
    t, h, cn = r[0]
    import json
    if isinstance(h, str):
        h = json.loads(h)
    if isinstance(cn, str):
        cn = json.loads(cn)
    return t, {str(a).strip(): b for a, b in zip(h, cn)}


def _sr_ctx(q):
    t, c = _cols(q, "Noon_SalesReport_API")
    need = ("store", "item_nr", "status", "gmv_lcy", "order_timestamp", "delivered_timestamp")
    if not t or any(n not in c for n in need):
        return None
    return t, c


def sales_status_counts(q, stores):
    """عدد الأصناف لكل حالة في تقرير المبيعات (للمتاجر المختارة)."""
    ctx = _sr_ctx(q)
    if not ctx:
        return {}
    t, c = ctx
    cc, rr = q('SELECT upper(btrim(COALESCE("%s",\'\'))) AS s, count(*) FROM sheet_copy."%s" WHERE (%%(st)s::text[] IS NULL OR "%s" = ANY(%%(st)s)) GROUP BY 1 ORDER BY 2 DESC'
               % (c["status"], t, c["store"]), {"st": list(stores) if stores else None})
    return {a: int(b) for a, b in rr}


def default_not_sale(statuses):
    return [s for s in statuses if s and DEFAULT_NOT_SALE_RE.search(s)]


# ══ 1) استبعاد المرتجع من «اتسلّمت ولسه ماظهرتش» ══════════════════════════════════════════════
def apply_sales_status(q, pd, df, stores, not_sale):
    """df = ناتج المتأخرين (فيه item_nr). بيضيف عمود «حالة تقرير المبيعات» وبيشيل الأصناف اللي حالتها في not_sale.
    بيرجّع (df جديد، عدد المستبعد). لو التقرير مش موجود بيرجّع df زي ما هو."""
    if df is None or df.empty or "item_nr" not in df.columns:
        return df, 0
    ctx = _sr_ctx(q)
    if not ctx:
        return df, 0
    t, c = ctx
    items = [str(x).strip() for x in df["item_nr"].tolist() if str(x).strip()]
    cc, rr = q('SELECT btrim("%s"), upper(btrim(COALESCE("%s",\'\'))) FROM sheet_copy."%s" WHERE btrim("%s") = ANY(%%s)' % (c["item_nr"], c["status"], t, c["item_nr"]), (items,))
    st_of = {a: b for a, b in rr}
    out = df.copy()
    out["حالة تقرير المبيعات"] = out["item_nr"].astype(str).str.strip().map(st_of).fillna("—")
    drop = out["حالة تقرير المبيعات"].isin(set(not_sale))
    n = int(drop.sum())
    out = out[~drop].copy()
    if "الحالة" in out.columns:
        out.attrs.update(df.attrs)
    else:
        out.attrs.update(df.attrs)
    return out, n


# ══ 2) كل كشف: أوردرات أنهي شهور ══════════════════════════════════════════════════════════════
def _fin_ctx(q):
    t, c = _cols(q, "Noon_Finance_API")
    need = ("Store", "Reference Nr", "Transaction Type", "Transaction Date", "Total")
    if not t or any(n not in c for n in need):
        return None
    return t, c


def statement_months(q, stores):
    """صفوف (متجر، كشف، شهر الأوردر، إجمالي شامل الضريبة، عدد صفوف) لكل كشف PS-. شهر فاضي = رسوم كشف من غير أوردر."""
    ctx = _fin_ctx(q)
    if not ctx:
        return []
    t, c = ctx
    od = c.get("Order Date")
    omx = ("CASE WHEN btrim(COALESCE(\"%s\",'')) ~ '^[0-9]{4}-[0-9]{2}' THEN left(btrim(\"%s\"),7) ELSE '' END" % (od, od)) if od else "''"
    sql = ('SELECT "%s" AS store, btrim(COALESCE("%s",\'\')) AS ref, %s AS om, SUM(%s) AS total, COUNT(*) AS n '
           'FROM sheet_copy."%s" WHERE "%s" IN (\'order\',\'order_update\',\'statement_fee\') AND btrim(COALESCE("%s",\'\')) LIKE \'PS-%%%%\' '
           'AND (%%(st)s::text[] IS NULL OR "%s" = ANY(%%(st)s)) GROUP BY 1,2,3'
           % (c["Store"], c["Reference Nr"], omx, _nt('"%s"' % c["Total"]), t, c["Transaction Type"], c["Reference Nr"], c["Store"]))
    cc, rr = q(sql, {"st": list(stores) if stores else None})
    return [(a, b, d, float(e or 0), int(f)) for a, b, d, e, f in rr]


def pay_months_tables(pd, rows, rc):
    """rc = جدول التسوية (calc.acct_noon_recon). بيرجّع (جدول الشهور، جدول الدفعات).
    المدفوع من كل كشف = قيمة الكشف − المتبقي، وبيتوزّع على شهور الأوردر بنسبة صفوفه (تقريب لو الكشف اتدفع جزء)."""
    if not rows:
        return pd.DataFrame(), pd.DataFrame()
    sm = pd.DataFrame(rows, columns=["المتجر", "الكشف", "شهر الأوردر", "إجمالي", "صفوف"])
    if rc is None or rc.empty:
        return pd.DataFrame(), pd.DataFrame()
    r = rc[["المتجر", "الكشف", "تاريخ الكشف", "قيمة الكشف", "المتبقي", "تاريخ الدفع", "الحالة"]].copy()
    def _ratio(x):
        v, rem = float(x["قيمة الكشف"]), float(x["المتبقي"])
        if v > 0.005:
            return max(0.0, min(1.0, 1.0 - rem / v))
        return 1.0 if abs(rem) <= 0.005 else 0.0
    r["نسبة المدفوع"] = r.apply(_ratio, axis=1)
    m = sm.merge(r, on=["المتجر", "الكشف"], how="inner")
    m["مدفوع"] = m["إجمالي"] * m["نسبة المدفوع"]
    m["لسه"] = m["إجمالي"] - m["مدفوع"]
    m["شهر الأوردر"] = m["شهر الأوردر"].replace("", "رسوم كشف (بدون أوردر)")
    by_m = m.groupby("شهر الأوردر").agg(**{"في كام كشف": ("الكشف", "nunique"), "إجمالي الكشوف": ("إجمالي", "sum"), "اتدفع": ("مدفوع", "sum"), "لسه ماتدفعش": ("لسه", "sum")}).reset_index()
    by_m = by_m.sort_values("شهر الأوردر")
    m["_pd"] = m["تاريخ الدفع"].astype(str).replace({"None": "", "NaT": ""})
    pm = m[m["_pd"] != ""]
    rows2 = []
    for pdte, g in pm.groupby("_pd"):
        mon = g.groupby("شهر الأوردر")["مدفوع"].sum()
        mon = mon[mon.abs() > 0.5]
        rows2.append({"تاريخ الدفع": pdte, "عدد الكشوف": int(g["الكشف"].nunique()), "إجمالي المدفوع": float(g["مدفوع"].sum()),
                      "شهور الأوردرات اللي غطّتها": " · ".join(f"{k}: {v:,.0f}" for k, v in mon.items()),
                      "الكشوف": " ، ".join(sorted(g["الكشف"].unique())[:6]) + (" …" if g["الكشف"].nunique() > 6 else "")})
    pays = pd.DataFrame(rows2).sort_values("تاريخ الدفع", ascending=False) if rows2 else pd.DataFrame()
    return by_m, pays


def render_pay_months(st, pd, q, stores, rc):
    try:
        rows = statement_months(q, stores)
        by_m, pays = pay_months_tables(pd, rows, rc)
    except Exception as e:
        st.warning(f"تعذّر حساب الدفعات حسب شهر الأوردر: {e}")
        return
    if by_m.empty:
        st.info("مفيش كشوف كفاية لحساب الدفعات حسب شهر الأوردر.")
        return
    st.markdown("**💳 الدفعات اللي جات غطّت أوردرات أنهي شهور؟**")
    st.caption("لكل كشف: قيمته مقسومة على شهر الأوردر اللي جابه، ومعاه اللي اتدفع منه واللي لسه (من «تسوية الكشوف والدفعات»). الأرقام شاملة الضريبة زي كشف نون. "
               "التوزيع على الشهور تقريبي لو الكشف اتدفع على أكتر من دفعة. شهر قديم كبير هنا = دفعات الفترة جت على أوردرات قبل بداية الفلتر، وده سبب الرصيد السالب فوق.")
    fm = {c: "{:,.0f}" for c in ("إجمالي الكشوف", "اتدفع", "لسه ماتدفعش")}
    st.dataframe(by_m.style.format(fm), use_container_width=True, hide_index=True)
    if not pays.empty:
        st.markdown("**كل دفعة وشهور الأوردرات اللي غطّتها**")
        st.dataframe(pays.style.format({"إجمالي المدفوع": "{:,.0f}"}), use_container_width=True, hide_index=True)


# ══ 3) المباع (تقرير المبيعات) وموقفه من الدفع ═══════════════════════════════════════════════
def sold_items(q, stores, m_from, m_to):
    """أصناف تقرير المبيعات في شهور الأوردر المختارة + أول كشف PS- ظهرت فيه + هل ظهرت في الدفتر أصلاً."""
    ctx = _sr_ctx(q)
    fin = _fin_ctx(q)
    if not ctx or not fin:
        return None
    t, c = ctx
    ft, fc = fin
    if "Item Nr" not in fc:
        return None
    sql = ("""
WITH sr AS (
  SELECT "{st}" AS store, btrim("{it}") AS item_nr, btrim(COALESCE("{sku}",'')) AS sku, upper(btrim(COALESCE("{ss}",''))) AS status,
         {gmv} AS gmv, left(btrim(COALESCE("{ot}",'')),7) AS om, btrim(COALESCE("{dt}",'')) AS dlv
  FROM sheet_copy."{t}"
  WHERE (%(st)s::text[] IS NULL OR "{st}" = ANY(%(st)s)) AND left(btrim(COALESCE("{ot}",'')),7) BETWEEN %(m1)s AND %(m2)s
),
fi AS (
  SELECT btrim("{fit}") AS item,
         (array_agg(btrim(COALESCE("{fref}",'')) ORDER BY ("{fty}" <> 'order'), btrim(COALESCE("{fd}",''))) FILTER (WHERE btrim(COALESCE("{fref}",'')) LIKE 'PS-%%'))[1] AS ref
  FROM sheet_copy."{ft}" WHERE btrim(COALESCE("{fit}",'')) <> '' AND "{fty}" IN ('order','order_update') GROUP BY 1
)
SELECT sr.*, (fi.item IS NOT NULL) AS seen, fi.ref FROM sr LEFT JOIN fi ON fi.item = sr.item_nr
""").format(st=c["store"], it=c["item_nr"], sku=c.get("sku", c["item_nr"]), ss=c["status"], gmv=_nt('"%s"' % c["gmv_lcy"]), ot=c["order_timestamp"],
            dt=c["delivered_timestamp"], t=t, ft=ft, fit=fc["Item Nr"], fref=fc["Reference Nr"], fty=fc["Transaction Type"], fd=fc["Transaction Date"])
    cc, rr = q(sql, {"st": list(stores) if stores else None, "m1": m_from, "m2": m_to})
    return cc, rr


def first_statement_date(q, stores):
    fin = _fin_ctx(q)
    if not fin:
        return None
    ft, fc = fin
    cc, rr = q('SELECT MIN(left(btrim("%s"),10)) FROM sheet_copy."%s" WHERE btrim(COALESCE("%s",\'\')) LIKE \'PS-%%%%\' AND btrim("%s") ~ \'^[0-9]{4}-\' AND (%%(st)s::text[] IS NULL OR "%s" = ANY(%%(st)s))'
               % (fc["Transaction Date"], ft, fc["Reference Nr"], fc["Transaction Date"], fc["Store"]), {"st": list(stores) if stores else None})
    return rr[0][0] if rr and rr[0][0] else None


CLASSES = ["✅ اتدفع", "🟡 في كشف ولسه ماتحوّلش", "🔴 لسه ماظهرش في كشف", "⚪ كشفه قبل أقدم كشف محمّل", "📦 لسه ماتسلّمش", "↩️ مرتجع/ملغي (مش بيع)"]


def classify(pd, cc, rr, rc, not_sale, first_stmt):
    from datetime import datetime, timedelta
    df = pd.DataFrame(rr, columns=cc)
    if df.empty:
        return df
    df["gmv"] = pd.to_numeric(df["gmv"], errors="coerce").fillna(0.0)
    df["ref"] = df["ref"].where(df["ref"].notna(), "").astype(str).replace({"None": "", "nan": ""})
    df["seen"] = df["seen"].fillna(False).astype(bool)
    paid = {}
    if rc is not None and not rc.empty:
        for _, x in rc.iterrows():
            paid[(x["المتجر"], x["الكشف"])] = (str(x["الحالة"]), float(x["المتبقي"]), float(x["قيمة الكشف"]))
    cut = None
    if first_stmt:
        try:
            cut = datetime.fromisoformat(str(first_stmt)[:10]) - timedelta(days=BEFORE_STMT_DAYS)
        except Exception:
            cut = None
    ns = set(not_sale)

    def one(r):
        if r["status"] in ns:
            return CLASSES[5]
        if not r["dlv"]:
            return CLASSES[4]
        if r["ref"]:
            p = paid.get((r["store"], r["ref"]))
            if p and p[0].startswith("✅"):
                return CLASSES[0]
            return CLASSES[1]
        if r["seen"]:
            return CLASSES[1]
        if cut is not None:
            try:
                if datetime.fromisoformat(str(r["dlv"]).replace(" UTC", "")[:19].replace("T", " ")) < cut:
                    return CLASSES[3]
            except Exception:
                pass
        return CLASSES[2]
    df["الموقف"] = df.apply(one, axis=1)
    return df


def month_summary(pd, df):
    if df.empty:
        return pd.DataFrame()
    n = df.pivot_table(index="om", columns="الموقف", values="item_nr", aggfunc="count", fill_value=0)
    v = df.pivot_table(index="om", columns="الموقف", values="gmv", aggfunc="sum", fill_value=0.0)
    cols = [c for c in CLASSES if c in n.columns]
    out = pd.DataFrame({"شهر الأوردر": n.index})
    for c in cols:
        out[c + " (عدد)"] = n[c].values
        out[c + " (قيمة)"] = v[c].values
    return out


def render_sold_unpaid(st, pd, q, stores, rc, ver=0):
    st.markdown("**💰 اللي اتباع (حسب تقرير المبيعات) وموقفه من الدفع**")
    ctx = _sr_ctx(q)
    if not ctx:
        st.warning("تاب Noon_SalesReport_API مش موجود في PostgreSQL أو أعمدته مختلفة.")
        return
    counts = sales_status_counts(q, stores)
    if not counts:
        st.info("تقرير المبيعات فاضي للمتاجر دي.")
        return
    dflt = default_not_sale(list(counts.keys()))
    c1, c2, c3 = st.columns([2, 1, 1])
    not_sale = c1.multiselect("حالات تقرير المبيعات اللي مش بيع (مرتجع/ملغي)", list(counts.keys()), default=dflt, key="sup_notsale",
                              format_func=lambda s: f"{s} ({counts[s]:,})",
                              help="CIR = مرتجع من العميل. غيّر الاختيار لو في حالة تانية تعتبرها مرتجع. الحالات الموجودة عندك مع عددها ظاهرة.")
    import datetime as _dt
    today = _dt.date.today()
    mlist = []
    y, m = today.year, today.month
    for _ in range(14):
        mlist.append(f"{y:04d}-{m:02d}")
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    mlist = sorted(mlist)
    m1 = c2.selectbox("من شهر الأوردر", mlist, index=0, key="sup_m1")
    m2 = c3.selectbox("لحد شهر", mlist, index=len(mlist) - 1, key="sup_m2")
    if m1 > m2:
        m1, m2 = m2, m1
    if not st.button("📥 احسب", key="sup_go"):
        st.caption("اضغط «احسب» (بيقرا تقرير المبيعات ويقارنه بكشوف نون).")
        return
    with st.spinner("بقارن تقرير المبيعات بالكشوف..."):
        try:
            res = sold_items(q, stores, m1, m2)
            if res is None:
                st.warning("أعمدة الدفتر (Item Nr / Reference Nr) مش لاقيها.")
                return
            df = classify(pd, res[0], res[1], rc, not_sale, first_statement_date(q, stores))
        except Exception as e:
            st.error(f"تعذّر الحساب: {e}")
            return
    if df.empty:
        st.info("مفيش أصناف في الشهور دي.")
        return
    summ = month_summary(pd, df)
    tot = df.groupby("الموقف").agg(عدد=("item_nr", "count"), قيمة=("gmv", "sum")).reindex(CLASSES).fillna(0)
    st.markdown("**الإجمالي**")
    st.dataframe(tot.reset_index().rename(columns={"الموقف": "الموقف"}).style.format({"عدد": "{:,.0f}", "قيمة": "{:,.0f}"}), use_container_width=True, hide_index=True)
    st.markdown("**بالشهر**")
    st.dataframe(summ.style.format({c: "{:,.0f}" for c in summ.columns if c != "شهر الأوردر"}), use_container_width=True, hide_index=True)
    st.caption("«القيمة» = سعر البيع في تقرير المبيعات (gmv_lcy) شامل الضريبة، مش اللي نون هتدفعه بعد العمولة. "
               "🔴 = اتسلّم ومالوش أي صف في الدفتر (ده اللي يتفتح له تذكرة لو عدّى أسبوعين). ⚪ = اتسلّم قبل أقدم كشف عندنا بأكتر من 14 يوم، يعني كشفه ما اتحمّلش، مش بالضرورة ما اتدفعش. "
               "🟡 = ظهر في كشف بس الكشف لسه ماتحوّلش (من «تسوية الكشوف والدفعات»).")
    show = st.multiselect("اعرض الأصناف اللي موقفها", CLASSES[1:4], default=[CLASSES[2]], key="sup_show")
    d2 = df[df["الموقف"].isin(show)].copy()
    if not d2.empty:
        d2 = d2[["store", "item_nr", "sku", "status", "om", "dlv", "gmv", "ref", "الموقف"]].rename(columns={"store": "المتجر", "om": "شهر الأوردر", "dlv": "اتسلّم", "gmv": "السعر", "ref": "الكشف"})
        st.dataframe(d2.sort_values(["شهر الأوردر", "اتسلّم"]), use_container_width=True, hide_index=True)
        try:
            import io
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as w:
                summ.to_excel(w, sheet_name="بالشهر", index=False)
                d2.to_excel(w, sheet_name="الأصناف", index=False)
            st.download_button("⬇️ تحميل (Excel)", data=buf.getvalue(), file_name=f"noon_sold_unpaid_{m1}_{m2}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="sup_dl")
        except Exception:
            pass
