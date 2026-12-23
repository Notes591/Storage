# -*- coding: utf-8 -*-
"""
finance_tb.py — تاب 📒 المالية: يقرأ مباشرة من قاعدة Neon (سكيما alameen_finance) القادمة من برنامج الأمين.
للقراءة فقط: لا يكتب شيئاً في القاعدة ولا يستخدم جوجل شيت.

الجداول المستخدمة:
  fin_101_tbl_trial_balance_monthly  ← ميزان المراجعة      fin_201_tbl_inventory_closing ← جرد المخزون
  fin_001_tbl_fiscal_years           ← بداية السنة المالية   fin_102/103/307/308 (views)  ← القوائم والنقدية
  fin_301 + noon_finance_api         ← مطابقة دفعات نون مع قيود الأمين
  fin_704/906/901                    ← المتابعة والتنبيهات

ملف واحد فقط: لوحة القيادة (كانت finance_dash.py) موجودة في آخر هذا الملف — يمكن حذف finance_dash.py.
"""
import io
import re
import datetime as dt

SCHEMA = "alameen_finance"
OPENING = "Opening"

# ربط متاجر نون بحساباتها في الأمين (غيّره من هنا لو أضفت متجر): "كود المتجر في دفتر نون": ("كود حساب الأمين", "اسم للعرض")
NOON_PAY = {"noon14163": ("12201401", "فايف ستار"), "noon21164": ("12202202", "عالم الرشاقة"), "noon40627": ("122035", "هوم لمسات")}
PAY_TOL = 0.10        # فرق مقبول بالمبلغ (تقريب هللات)
DAYS_TOL = 7          # فرق مقبول بالأيام بين تحويل نون وقيد الأمين (المحاسب أحياناً يقيّد بعد التحويل بأيام)

try:
    import streamlit as _st
    _cache = _st.cache_data(ttl=600, show_spinner=False)
except Exception:                      # للاختبار من غير streamlit
    def _cache(f):
        return f


# ═══════════════════════ قراءة من Neon ═══════════════════════
@_cache
def _run(_q, sql, params=()):
    """_q = دالة الاستعلام في stock_requests (_pg_q). بيرجع (أعمدة، صفوف). اللي بيتكرر بيتخزّن 10 دقايق."""
    p = [list(x) if isinstance(x, tuple) else x for x in params] if params else None
    cols, rows = _q(sql, p)
    return list(cols), [list(r) for r in rows]


def _df(pd, q, sql, params=()):
    cols, rows = _run(q, sql, tuple(params))
    df = pd.DataFrame(rows, columns=cols)
    for c in df.columns:                       # Decimal → float عشان العرض والجمع
        if df[c].dtype == object and len(df) and type(next((v for v in df[c] if v is not None), None)).__name__ == "Decimal":
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def _t(name):
    return f'{SCHEMA}.{name}'


# ═══════════════════════ تجهيز الجداول بنفس شكل الملف القديم ═══════════════════════
def _fy_start(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    m = re.match(r"(\d{4})-(\d{1,2})", str(v or ""))
    return dt.date(int(m.group(1)), int(m.group(2)), 1) if m else None


def _period(pm, pn, start):
    """يحوّل شهر الفترة في الجدول الجديد إلى 'YYYY-MM' (شهر ميلادي) — بيقبل نص YYYY-MM أو تاريخ أو رقم شهر مالي 1..12."""
    s = str(pm).strip() if pm is not None else ""
    m = re.match(r"(\d{4})[-/]?(\d{2})", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{m.group(1)}-{m.group(2)}"
    n = None
    try:
        n = int(float(s))
    except ValueError:
        try:
            n = int(pn)
        except (TypeError, ValueError):
            return None
    if start is None or n < 1:
        return None
    idx = start.month - 1 + (n - 1)
    return f"{start.year + idx // 12}-{idx % 12 + 1:02d}"


def load_tb(pd, q):
    """ميزان المراجعة بصيغة طويلة: Year, AccountCode, AccountName, Main01, Main02, Closing, Period, Amount.
    الرصيد الافتتاحي بيظهر كفترة «Opening»، وبعده حركة كل شهر (مدين − دائن)."""
    d = _df(pd, q, f"""SELECT fiscal_year, period_month, period_number, account_code, account_name, main_account_01, main_account_02,
                              final_account, year_opening_balance, month_net_movement
                       FROM {_t('fin_101_tbl_trial_balance_monthly')}""")
    fy = _df(pd, q, f"SELECT fiscal_year, start_date FROM {_t('fin_001_tbl_fiscal_years')}")
    starts = {str(r.fiscal_year): _fy_start(r.start_date) for r in fy.itertuples()}
    if d.empty:
        return pd.DataFrame(columns=["Year", "AccountCode", "AccountName", "Main01", "Main02", "Closing", "Period", "Amount"]), pd.DataFrame()
    d["Year"] = d["fiscal_year"].astype(str).str.replace(r"\.0$", "", regex=True)
    key = d[["Year", "period_month", "period_number"]].drop_duplicates()
    mp = {(r.Year, r.period_month, r.period_number): _period(r.period_month, r.period_number, starts.get(r.Year)) for r in key.itertuples()}
    d["Period"] = [mp[(a, b, c)] for a, b, c in zip(d["Year"], d["period_month"], d["period_number"])]
    for c in ("year_opening_balance", "month_net_movement"):
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
    d["AccountCode"] = d["account_code"].astype(str)
    meta = {"account_name": "AccountName", "main_account_01": "Main01", "main_account_02": "Main02", "final_account": "Closing"}
    for a, b in meta.items():
        d[b] = d[a].fillna("").astype(str)
    # الافتتاحي: مرة واحدة لكل حساب وسنة (من أول فترة)
    d = d.sort_values(["Year", "AccountCode", "period_number"])
    op = d.groupby(["Year", "AccountCode"], as_index=False).first()[["Year", "AccountCode", "AccountName", "Main01", "Main02", "Closing", "year_opening_balance"]]
    op = op[op["year_opening_balance"].abs() > 0.004].rename(columns={"year_opening_balance": "Amount"})
    op["Period"] = OPENING
    mv = d[(d["month_net_movement"].abs() > 0.004) & d["Period"].notna()][["Year", "AccountCode", "AccountName", "Main01", "Main02", "Closing", "Period", "month_net_movement"]]
    mv = mv.rename(columns={"month_net_movement": "Amount"})
    tb = pd.concat([op, mv], ignore_index=True)[["Year", "AccountCode", "AccountName", "Main01", "Main02", "Closing", "Period", "Amount"]]
    tb["Amount"] = tb["Amount"].round(2)
    chk = d.groupby("Year").agg(rows=("AccountCode", "size"), unmapped=("Period", lambda s: int(s.isna().sum())))
    return tb, chk


def load_inv(pd, q):
    """جرد المخزون عند آخر تاريخ إقفال لكل سنة، بنفس أعمدة الشكل القديم (الفرع غير متوفر في الأمين)."""
    d = _df(pd, q, f"""SELECT c.fiscal_year, c.barcode, c.item_code, c.item_name, c.unit, c.quantity, c.average_cost,
                              c.value_at_average_cost, c.warehouse_name
                       FROM {_t('fin_201_tbl_inventory_closing')} c
                       JOIN (SELECT fiscal_year, max(as_of_date) AS d FROM {_t('fin_201_tbl_inventory_closing')} GROUP BY 1) m
                         ON m.fiscal_year = c.fiscal_year AND m.d = c.as_of_date""")
    out = pd.DataFrame({
        "Year": d["fiscal_year"].astype(str).str.replace(r"\.0$", "", regex=True),
        "Barcode": d["barcode"].fillna("").astype(str), "ItemCode": d["item_code"].fillna("").astype(str),
        "ItemName": d["item_name"].fillna("").astype(str), "Unit": d["unit"].fillna("").astype(str),
        "Qty": pd.to_numeric(d["quantity"], errors="coerce").fillna(0.0),
        "Price": pd.to_numeric(d["average_cost"], errors="coerce").fillna(0.0),
        "Value": pd.to_numeric(d["value_at_average_cost"], errors="coerce").fillna(0.0),
        "Warehouse": d["warehouse_name"].fillna("").astype(str), "Branch": ""})
    return out


# ═══════════════════════ الواجهة ═══════════════════════
def _xlsx(pd, df, sheet="data"):
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        df.to_excel(w, sheet_name=sheet[:30], index=False)
    return b.getvalue()


def render(st, client, pd, q=None):
    st.subheader("📒 المالية | Finance")
    if q is None:
        st.error("دالة الاتصال بقاعدة البيانات غير مُمرَّرة — الاستدعاء الصحيح: finance_tb.render(st, client, pd, _pg_q)")
        return
    top = st.columns([4, 1])
    top[0].caption("البيانات من قاعدة Neon (سكيما alameen_finance) القادمة من برنامج الأمين — للقراءة فقط. تُحدَّث تلقائياً كل 10 دقائق أو بزر التحديث.")
    if top[1].button("🔄 تحديث", key="fin_refresh"):
        _run.clear()
        st.rerun()
    try:
        fy = _df(pd, q, f"SELECT * FROM {_t('fin_001_tbl_fiscal_years')} ORDER BY fiscal_year DESC")
        sy = _df(pd, q, f"SELECT started_at, finished_at, status FROM {_t('fin_901_tbl_sync_runs')} ORDER BY started_at DESC LIMIT 1")
    except Exception as e:
        st.error(f"تعذّر الاتصال بجداول الأمين: {str(e)[:250]}")
        return
    if not sy.empty:
        r = sy.iloc[0]
        st.caption(f"آخر مزامنة من الأمين: {str(r['finished_at'] or r['started_at'])[:16]} · الحالة: {r['status']}")
    try:
        tb_df, chk = load_tb(pd, q)
        inv_df = load_inv(pd, q)
    except Exception as e:
        st.error(f"مقدرتش أقرا بيانات المالية: {type(e).__name__}: {str(e)[:250]}")
        return
    if tb_df.empty:
        st.info("لا توجد بيانات ميزان مراجعة في القاعدة بعد.")
        return

    t_dash, t_tb, t_inv, t_st, t_pay, t_chk = st.tabs(["🧭 لوحة القيادة", "📒 ميزان المراجعة", "📦 جرد المخزون", "📊 القوائم المالية", "🤝 مطابقة الدفعات", "🔎 المتابعة"])
    with t_dash:
        try:
            _render_dash(st, pd, tb_df, inv_df)
        except Exception as e:
            st.error(f"تعذر عرض لوحة القيادة: {type(e).__name__}: {str(e)[:250]}")
    with t_tb:
        _render_tb(st, pd, tb_df)
    with t_inv:
        _render_inv(st, pd, inv_df)
    with t_st:
        _render_statements(st, pd, q, fy)
    with t_pay:
        _render_pay(st, pd, q)
    with t_chk:
        _render_checks(st, pd, q, tb_df, chk)


def _render_tb(st, pd, df):
    df = df.copy()
    years = sorted(df["Year"].unique(), reverse=True)
    c1, c2, c3 = st.columns([1, 2, 2])
    yr = c1.selectbox("السنة المالية", years, key="fin_tb_year")
    d = df[df["Year"] == yr]
    cats = sorted([x for x in d["Main01"].unique() if x])
    sel = c2.multiselect("التصنيف الرئيسي", cats, key="fin_tb_cat")
    qq = c3.text_input("بحث (رمز أو اسم حساب)", key="fin_tb_q").strip()
    if sel:
        d = d[d["Main01"].isin(sel)]
    if qq:
        d = d[d["AccountCode"].astype(str).str.contains(qq, case=False, regex=False) | d["AccountName"].str.contains(qq, case=False, regex=False)]
    if d.empty:
        st.info("لا توجد نتائج بهذه الفلاتر.")
        return
    per = sorted(d["Period"].unique(), key=lambda p: ("0" if p == OPENING else "1") + p)
    pv = d.pivot_table(index=["AccountCode", "AccountName", "Main01", "Main02", "Closing"], columns="Period", values="Amount", aggfunc="sum", fill_value=0.0)
    pv = pv.reindex(columns=per).reset_index()
    pv["الإجمالي"] = pv[per].sum(axis=1)
    pv = pv.rename(columns={"AccountCode": "رمز الحساب", "AccountName": "اسم الحساب", "Main01": "الرئيسي 01", "Main02": "الرئيسي 02", "Closing": "الختامي", OPENING: "الرصيد الافتتاحي"})
    k = d.groupby("Main01")["Amount"].sum().sort_values(ascending=False)
    cols = st.columns(min(4, max(1, len(k))))
    for i, (name, v) in enumerate(k.items()):
        if i < len(cols):
            cols[i].metric(name or "—", f"{v:,.0f}")
    st.caption("الأرقام كما في الأمين: رصيد افتتاحي + حركة كل شهر (مدين − دائن). الإجمالي = مجموع الأعمدة = رصيد آخر الفترة.")
    num = [c for c in pv.columns if c not in ("رمز الحساب", "اسم الحساب", "الرئيسي 01", "الرئيسي 02", "الختامي")]
    st.dataframe(pv, use_container_width=True, hide_index=True, column_config={c: st.column_config.NumberColumn(c, format="%.2f") for c in num})
    st.download_button("⬇️ تحميل (Excel)", data=_xlsx(pd, pv, "TrialBalance"), key="fin_tb_dl", file_name=f"trial_balance_{yr}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _render_inv(st, pd, df):
    if df.empty:
        st.info("لا توجد بيانات جرد.")
        return
    years = sorted(df["Year"].unique(), reverse=True)
    c1, c2, c3 = st.columns([1, 3, 2])
    yr = c1.selectbox("السنة", years, key="fin_inv_year")
    d = df[df["Year"] == yr]
    sw = c2.multiselect("المستودع", sorted([x for x in d["Warehouse"].unique() if x]), key="fin_inv_wh")
    qq = c3.text_input("بحث (اسم/باركود/رمز)", key="fin_inv_q").strip()
    if sw:
        d = d[d["Warehouse"].isin(sw)]
    if qq:
        d = d[d["ItemName"].str.contains(qq, case=False, regex=False) | d["Barcode"].str.contains(qq, regex=False) | d["ItemCode"].str.contains(qq, regex=False)]
    d = d[(d["Qty"] != 0) | (d["Value"] != 0)]
    if d.empty:
        st.info("لا توجد نتائج بهذه الفلاتر.")
        return
    m = st.columns(3)
    m[0].metric("💰 إجمالي قيمة المخزون", f"{d['Value'].sum():,.0f}")
    m[1].metric("📦 إجمالي الكمية", f"{d['Qty'].sum():,.0f}")
    m[2].metric("🏷️ عدد الأصناف", f"{d['ItemCode'].nunique():,}")
    g = d.groupby("Warehouse", as_index=False).agg(الكمية=("Qty", "sum"), القيمة=("Value", "sum")).sort_values("القيمة", ascending=False).rename(columns={"Warehouse": "المستودع"})
    st.markdown("**حسب المستودع**")
    st.dataframe(g, use_container_width=True, hide_index=True, column_config={"القيمة": st.column_config.NumberColumn("القيمة", format="%.2f"), "الكمية": st.column_config.NumberColumn("الكمية", format="%.0f")})
    t = d.rename(columns={"Barcode": "الباركود", "ItemCode": "رمز المادة", "ItemName": "المادة", "Unit": "الوحدة", "Qty": "الكمية", "Price": "متوسط التكلفة", "Value": "القيمة", "Warehouse": "المستودع"})
    t = t[["الباركود", "رمز المادة", "المادة", "الوحدة", "الكمية", "متوسط التكلفة", "القيمة", "المستودع"]].sort_values("القيمة", ascending=False)
    st.markdown(f"**الأصناف** ({len(t):,})")
    st.dataframe(t.head(2000), use_container_width=True, hide_index=True,
                 column_config={"متوسط التكلفة": st.column_config.NumberColumn(format="%.2f"), "القيمة": st.column_config.NumberColumn(format="%.2f")})
    if len(t) > 2000:
        st.caption("معروض أعلى 2000 صنف بالقيمة — حمّل الإكسيل للكل.")
    st.download_button("⬇️ تحميل (Excel)", data=_xlsx(pd, t, "Inventory"), key="fin_inv_dl", file_name=f"inventory_{yr}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _view(st, pd, q, view, year, drop=(), order=None, label=""):
    sql = f'SELECT * FROM {_t(view)} WHERE "السنة المالية"::text = %s' + (f" ORDER BY {order}" if order else "")
    d = _df(pd, q, sql, (str(year),))
    if d.empty:
        st.info(f"لا توجد بيانات: {label}")
        return d
    d = d.drop(columns=[c for c in drop if c in d.columns])
    st.dataframe(d, use_container_width=True, hide_index=True)
    return d


def _render_statements(st, pd, q, fy):
    years = [str(y) for y in fy["fiscal_year"].tolist()]
    if not years:
        st.info("لا توجد سنوات مالية.")
        return
    yr = st.selectbox("السنة المالية", years, key="fin_st_year")
    r = fy[fy["fiscal_year"].astype(str) == yr].iloc[0]
    st.caption(f"من {str(r['start_date'])[:10]} إلى {str(r['end_date'])[:10]} · آخر قيد: {str(r['last_ledger_date'])[:10]} · أقلام غير مرحّلة: {r['unposted_lines']}")
    a, b, c, d_ = st.tabs(["📈 قائمة الدخل", "🏛️ الميزانية", "💵 النقدية", "📐 النسب المالية"])
    try:
        with a:
            _view(st, pd, q, "fin_102_vw_income_statement_comparison", yr, drop=("السنة المالية",), order='"حتى شهر" DESC, "الترتيب"', label="قائمة الدخل")
        with b:
            _view(st, pd, q, "fin_103_vw_balance_sheet_comparison", yr, drop=("السنة المالية",), order='"في نهاية شهر" DESC, "الترتيب"', label="الميزانية")
        with c:
            _view(st, pd, q, "fin_307_vw_cash_movement_monthly", yr, drop=("السنة المالية",), order="2", label="حركة النقدية")
            with st.expander("النقدية حسب التصنيف"):
                _view(st, pd, q, "fin_308_vw_cash_by_category_monthly", yr, drop=("السنة المالية",), order="2, 3, 5 DESC", label="النقدية بالتصنيف")
        with d_:
            _view(st, pd, q, "fin_703_vw_financial_ratios", yr, drop=("السنة المالية",), order='"حتى شهر" DESC', label="النسب")
    except Exception as e:
        st.error(f"تعذّر عرض القوائم: {type(e).__name__}: {str(e)[:250]}")


def _render_checks(st, pd, q, tb, chk):
    try:
        st.markdown("**⚠️ تنبيهات المخاطر**")
        st.dataframe(_df(pd, q, f"SELECT * FROM {_t('fin_704_vw_risk_alerts')} ORDER BY 1"), use_container_width=True, hide_index=True)
        st.markdown("**✅ فحوصات جودة البيانات**")
        st.dataframe(_df(pd, q, f"SELECT * FROM {_t('fin_906_vw_data_quality_checks')} ORDER BY 2 DESC, 1"), use_container_width=True, hide_index=True)
        st.markdown("**🔄 آخر عمليات المزامنة**")
        st.dataframe(_df(pd, q, f"SELECT started_at, finished_at, machine, status, left(message, 200) AS message FROM {_t('fin_901_tbl_sync_runs')} ORDER BY started_at DESC LIMIT 10"),
                     use_container_width=True, hide_index=True)
    except Exception as e:
        st.error(f"تعذّر عرض المتابعة: {type(e).__name__}: {str(e)[:250]}")
    with st.expander("🔧 تشخيص تحويل الشهور (للمراجعة)"):
        st.caption("يتأكد أن كل شهر في الجدول الجديد اتحوّل لشهر ميلادي صحيح. «غير محوّل» لازم يكون 0.")
        st.dataframe(chk.rename(columns={"rows": "عدد الصفوف", "unmapped": "غير محوّل"}), use_container_width=True)
        sm = tb[tb["Period"] != OPENING].groupby("Year")["Period"].agg(["min", "max", "nunique"]).rename(columns={"min": "أول شهر", "max": "آخر شهر", "nunique": "عدد الشهور"})
        st.dataframe(sm, use_container_width=True)


# ═══════════════════════ 🤝 مطابقة دفعات نون مع الأمين ═══════════════════════
def load_pay(pd, q, start):
    """تحويلات نون الفعلية (صفوف «Bank Transfer» في دفتر نون) + استلامات الأمين لحسابات المتاجر، من تاريخ start."""
    stores, accts = list(NOON_PAY), [a for a, _ in NOON_PAY.values()]
    n = _df(pd, q, """SELECT store, btrim(transaction_date) AS d, reference_nr,
                             -sum(NULLIF(btrim(total), '')::numeric) AS amt
                      FROM sheet_copy.noon_finance_api
                      WHERE store = ANY(%s) AND reference_nr ILIKE %s AND btrim(transaction_date) >= %s
                      GROUP BY 1, 2, 3""", (tuple(stores), "%Bank Transfer%", start.isoformat()))
    a = _df(pd, q, f"""SELECT source_account_code::text AS acct, entry_date::date AS d, amount, left(notes, 90) AS notes
                       FROM {_t('fin_301_tbl_cash_receipts')}
                       WHERE source_account_code::text = ANY(%s) AND entry_date::date >= %s::date""", (tuple(accts), start.isoformat()))
    n["d"] = pd.to_datetime(n["d"], errors="coerce").dt.date
    n["acct"] = n["store"].map(lambda s: NOON_PAY[s][0])
    a["d"] = pd.to_datetime(a["d"], errors="coerce").dt.date
    n["amt"] = pd.to_numeric(n["amt"], errors="coerce").fillna(0.0)
    a["amount"] = pd.to_numeric(a["amount"], errors="coerce").fillna(0.0)
    return n.dropna(subset=["d"]), a.dropna(subset=["d"])


def _match_core(nl, gl):
    """نواة المطابقة. nl = تحويلات نون [{acct,d,amt}]، gl = قيود الأمين مجمّعة باليوم [{acct,d,amt}]. بترجّع (فهارس نون المطابقة، فهارس الأمين المطابقة).
    1) واحد بواحد: نفس الحساب والمبلغ (± PAY_TOL) وفارق الأيام ≤ DAYS_TOL.  2) تحويلان من نون = قيد واحد.  3) تحويل واحد = قيدان."""
    un, ug = set(), set()
    close = lambda x, y: abs(x - y) <= PAY_TOL
    days = lambda a, b: abs((a - b).days)
    for i in sorted(range(len(nl)), key=lambda k: (nl[k]["acct"], nl[k]["d"])):
        c = [j for j in range(len(gl)) if j not in ug and gl[j]["acct"] == nl[i]["acct"] and days(gl[j]["d"], nl[i]["d"]) <= DAYS_TOL and close(gl[j]["amt"], nl[i]["amt"])]
        if c:
            j = min(c, key=lambda k: days(gl[k]["d"], nl[i]["d"]))
            un.add(i)
            ug.add(j)
    rn = [i for i in range(len(nl)) if i not in un]
    for j in [j for j in range(len(gl)) if j not in ug]:
        done = False
        for x in range(len(rn)):
            for y in range(x + 1, len(rn)):
                a, b = nl[rn[x]], nl[rn[y]]
                if a["acct"] == b["acct"] == gl[j]["acct"] and rn[x] not in un and rn[y] not in un and close(a["amt"] + b["amt"], gl[j]["amt"]) \
                        and days(a["d"], gl[j]["d"]) <= DAYS_TOL and days(b["d"], gl[j]["d"]) <= DAYS_TOL:
                    un.update((rn[x], rn[y]))
                    ug.add(j)
                    done = True
                    break
            if done:
                break
    for i in [i for i in range(len(nl)) if i not in un]:
        rg = [j for j in range(len(gl)) if j not in ug]
        done = False
        for x in range(len(rg)):
            for y in range(x + 1, len(rg)):
                a, b = gl[rg[x]], gl[rg[y]]
                if a["acct"] == b["acct"] == nl[i]["acct"] and close(a["amt"] + b["amt"], nl[i]["amt"]) \
                        and days(a["d"], nl[i]["d"]) <= DAYS_TOL and days(b["d"], nl[i]["d"]) <= DAYS_TOL:
                    un.add(i)
                    ug.update((rg[x], rg[y]))
                    done = True
                    break
            if done:
                break
    return un, ug


def _match_flags(pd, n, a):
    """نفس المطابقة لكن بترجّع التفاصيل: (تحويلات نون مرتّبة، فهارس المطابق منها، قيود الأمين مجمّعة باليوم، فهارس المطابق منها)."""
    g = (a.groupby(["acct", "d"], as_index=False).agg(amount=("amount", "sum"), notes=("notes", lambda s: " | ".join(dict.fromkeys(str(x) for x in s if x)))))
    nn = n.sort_values(["acct", "d"]).reset_index(drop=True)
    nl = [{"acct": r.acct, "d": r.d, "amt": float(r.amt)} for r in nn.itertuples()]
    gl = [{"acct": r.acct, "d": r.d, "amt": float(r.amount)} for r in g.itertuples()]
    un, ug = _match_core(nl, gl)
    return nn, un, g, ug


def match_pay(pd, n, a):
    """يطابق تحويلات نون بقيود الأمين (واحد بواحد، أو تحويلين بقيد، أو تحويل بقيدين). بيرجع (تحويلات بلا قيد، قيود بلا تحويل)."""
    shop = {acct: nm for acct, nm in NOON_PAY.values()}
    nn, un, g, ug = _match_flags(pd, n, a)
    miss_n = [{"المتجر": shop[r.acct], "تاريخ تحويل نون": r.d, "المبلغ": round(float(r.amt), 2), "المرجع في دفتر نون": r.reference_nr} for i, r in enumerate(nn.itertuples()) if i not in un]
    miss_a = [{"المتجر": shop[r.acct], "تاريخ القيد": r.d, "المبلغ": round(float(r.amount), 2), "البيان": r.notes} for j, r in enumerate(g.itertuples()) if j not in ug]
    cols_n, cols_a = ["المتجر", "تاريخ تحويل نون", "المبلغ", "المرجع في دفتر نون"], ["المتجر", "تاريخ القيد", "المبلغ", "البيان"]
    return pd.DataFrame(miss_n, columns=cols_n), pd.DataFrame(miss_a, columns=cols_a)


def _render_pay(st, pd, q):
    st.caption("يقارن تحويلات نون الفعلية (صفوف Bank Transfer في دفتر نون) باستلامات الأمين في حسابات المتاجر. التحويل يُعتبر مطابقاً إذا وُجد قيد بنفس المبلغ "
               f"(فرق حتى {PAY_TOL:g} ريال) خلال {DAYS_TOL} أيام. ويُقبل أيضاً تحويلان من نون مقابل قيد واحد، أو تحويل واحد مقابل قيدين.")
    back = st.selectbox("الفترة", [3, 6, 12, 24], index=1, format_func=lambda x: f"آخر {x} شهر", key="fin_pay_back")
    today = dt.date.today()
    idx = today.year * 12 + today.month - 1 - back
    start = dt.date(idx // 12, idx % 12 + 1, 1)
    try:
        n, a = load_pay(pd, q, start)
    except Exception as e:
        st.error(f"تعذّر تحميل بيانات المطابقة: {type(e).__name__}: {str(e)[:250]}")
        return
    if n.empty and a.empty:
        st.info("لا توجد بيانات في هذه الفترة.")
        return
    shop = {acct: nm for acct, nm in NOON_PAY.values()}
    n["mon"], a["mon"] = n["d"].map(lambda x: str(x)[:7]), a["d"].map(lambda x: str(x)[:7])
    mn = n.groupby(["acct", "mon"]).agg(noon=("amt", "sum"), n_noon=("amt", "size"))
    ma = a.groupby(["acct", "mon"]).agg(amin=("amount", "sum"), n_amin=("amount", "size"))
    m = mn.join(ma, how="outer").fillna(0.0).reset_index()
    m["diff"] = (m["noon"] - m["amin"]).round(2)
    m["الحالة"] = m["diff"].map(lambda x: "✅ متطابق" if abs(x) <= 0.5 else ("⚠️ نون دفعت أكثر (ناقص قيد)" if x > 0 else "⚠️ الأمين أكثر (قيد زائد)"))
    m["المتجر"] = m["acct"].map(shop)
    miss_n, miss_a = match_pay(pd, n, a)
    k = st.columns(4)
    k[0].metric("تحويلات نون في الفترة", f"{n['amt'].sum():,.0f}")
    k[1].metric("استلامات الأمين", f"{a['amount'].sum():,.0f}")
    k[2].metric("تحويلات بلا قيد", f"{len(miss_n)}", f"{miss_n['المبلغ'].sum():,.2f}" if len(miss_n) else None, delta_color="off")
    k[3].metric("قيود بلا تحويل", f"{len(miss_a)}", f"{miss_a['المبلغ'].sum():,.2f}" if len(miss_a) else None, delta_color="off")
    if miss_n.empty and miss_a.empty:
        st.success("✅ كل تحويلات نون مقيّدة في الأمين، ولا يوجد قيد بلا تحويل.")
    if not miss_n.empty:
        st.markdown("**🔴 تحويلات نون لم تُقيَّد في الأمين** (تُرسل للمحاسب)")
        st.dataframe(miss_n.sort_values("تاريخ تحويل نون", ascending=False), use_container_width=True, hide_index=True,
                     column_config={"المبلغ": st.column_config.NumberColumn(format="%.2f")})
    if not miss_a.empty:
        st.markdown("**🟠 قيود في الأمين بلا تحويل مقابل في دفتر نون** (تُراجع على كشف البنك)")
        st.dataframe(miss_a.sort_values("تاريخ القيد", ascending=False), use_container_width=True, hide_index=True,
                     column_config={"المبلغ": st.column_config.NumberColumn(format="%.2f")})
    if len(miss_n) or len(miss_a):
        b = io.BytesIO()
        with pd.ExcelWriter(b, engine="openpyxl") as w:
            miss_n.to_excel(w, sheet_name="تحويلات نون بلا قيد", index=False)
            miss_a.to_excel(w, sheet_name="قيود بلا تحويل", index=False)
        st.download_button("⬇️ تحميل الفروق للمحاسب (Excel)", data=b.getvalue(), key="fin_pay_dl", file_name="noon_payments_gaps.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.markdown("**المقارنة الشهرية**")
    show = m.sort_values(["المتجر", "mon"], ascending=[True, False])[["المتجر", "mon", "noon", "amin", "diff", "n_noon", "n_amin", "الحالة"]]
    show = show.rename(columns={"mon": "الشهر", "noon": "تحويلات نون", "amin": "استلامات الأمين", "diff": "الفرق", "n_noon": "عدد تحويلات نون", "n_amin": "عدد قيود الأمين"})
    st.dataframe(show, use_container_width=True, hide_index=True,
                 column_config={c: st.column_config.NumberColumn(c, format="%.2f") for c in ("تحويلات نون", "استلامات الأمين", "الفرق")})


def payment_marks(pd, q, pm):
    """للاستخدام من صفحة «حسابات المتاجر»: بياخد جدول الدفعات والتحويلات (أعمدة «Reference Nr» و«التاريخ» و«Total») ويرجّع Series بنفس ترتيبه:
    «✔ مقيَّد في الأمين» أو «✖ غير مقيَّد» للتحويلات البنكية (Bank Transfer)، و«—» لو متجرها مش مربوط بحساب في الأمين، وفاضي لباقي الصفوف.
    المتجر بيتجاب من دفتر نون نفسه (جدول الدفعات مفيهوش عمود متجر). بيرجّع None لو مفيش تحويلات بنكية أو حصل خطأ."""
    try:
        if pm is None or pm.empty or not {"Reference Nr", "التاريخ", "Total"} <= set(pm.columns):
            return None
        is_bt = pm["Reference Nr"].astype(str).str.contains("Bank Transfer", case=False, na=False)
        if not is_bt.any():
            return None
        d = pd.to_datetime(pm["التاريخ"], errors="coerce").dt.date
        amt = pd.to_numeric(pm["Total"], errors="coerce").abs().round(2)
        ok = is_bt & d.notna() & amt.notna()
        start = min(d[ok]) - dt.timedelta(days=DAYS_TOL + 3)
        # المتجر لكل صف: من دفتر نون بنفس (المرجع، المبلغ)
        lk = _df(pd, q, """SELECT store, reference_nr, round(abs(NULLIF(btrim(total), '')::numeric), 2) AS t
                           FROM sheet_copy.noon_finance_api
                           WHERE reference_nr ILIKE %s AND btrim(transaction_date) >= %s""", ("%Bank Transfer%", start.isoformat()))
        store_of = {}
        for r in lk.itertuples():
            store_of.setdefault((str(r.reference_nr), float(r.t)), r.store)
        n, a = load_pay(pd, q, start)
        nn, un, _g, _ug = _match_flags(pd, n, a)
        matched = {(r.store, r.reference_nr) for i, r in enumerate(nn.itertuples()) if i in un}
        res = pd.Series("", index=pm.index, dtype=object)
        for idx in pm.index[ok]:
            ref = str(pm.at[idx, "Reference Nr"])
            store = store_of.get((ref, float(amt[idx])))
            if store is None:
                res[idx] = "؟"
            elif store not in NOON_PAY:
                res[idx] = "— غير مربوط بحساب"
            else:
                res[idx] = "✔ مقيَّد في الأمين" if (store, ref) in matched else "✖ غير مقيَّد"
        return res
    except Exception:
        return None


# ═══════════════════════ 🧭 لوحة القيادة (كانت في finance_dash.py — اندمجت هنا) ═══════════════════════
# ربط الحسابات (غيّره من هنا لو أكواد المحاسب اختلفت):
MAP = {
    "sales_prefix": ("401",),                 # حسابات المبيعات (أكواد تبدأ بـ)
    "revenue_prefix": ("4",),                 # كل الإيرادات (عشان نلاقي المرتجعات والخصومات بالاسم)
    "returns_words": ("مرتجع", "مردود"),      # اسم الحساب فيه كلمة من دول = مرتجعات
    "discount_words": ("خصم",),               # = خصومات
    "commission_prefix": ("50132",),          # عمولات المنصات
    "expense_prefix": ("5",),                 # كل المصاريف
    "purchases_main01": ("صافي المشتريات",),  # المشتريات (التصنيف الرئيسي في الميزان) — مش جوه المصروفات
    "cash_main02": ("الاموال الجاهزة",),      # بنوك وصناديق وبطاقات
    "supplier_prefix": ("221", "222"),        # موردين (الرصيد الدائن) ودفعات مقدمة (الرصيد المدين) — نفس الحسابات
    "platform_prefix": ("122",),              # أرصدة المنصات (نون/أمازون/تريندول...)
}
# تجميع المصاريف (الأول اللي يطابق): (اسم، أكواد تبدأ بـ)
EXPENSE_GROUPS = [
    ("عمولات منصات البيع", ("50132",)),
    ("الرواتب والأجور والحوافز", ("501010", "50125")),
    ("الصيانة والإصلاح", ("50122", "50109")),
    ("شؤون الموظفين والتأمينات", ("50116", "50114")),
    ("الإعلانات والتسويق والدعاية", ("50117", "50102")),
    ("عمولة وكلاء بيع", ("50124",)),
    ("شحن وتغليف وتحميل البضاعة", ("50110", "50115", "50118")),
    ("نقل وسيارات وبنوك", ("50107", "50112", "50111")),
]
PRIVATE_PREFIX = ("123", "124", "126", "213")     # C13: حسابات الشركاء والسلف والعهد — بتتشال من أي تفصيل

MONTHS_AR = {"01": "يناير", "02": "فبراير", "03": "مارس", "04": "أبريل", "05": "مايو", "06": "يونيو",
             "07": "يوليو", "08": "أغسطس", "09": "سبتمبر", "10": "أكتوبر", "11": "نوفمبر", "12": "ديسمبر"}

CSS = """
<style>
.fd-card{background:#fff;border:1px solid #e2e8f0;border-radius:16px;padding:16px 18px;box-shadow:0 2px 8px rgba(15,23,42,.05);direction:rtl;color:#0f172a;height:100%}
.fd-lbl{font-size:12.5px;font-weight:700;color:#334155}
.fd-val{font-size:24px;font-weight:800;margin:6px 0;direction:ltr;text-align:right}
.fd-sub{font-size:11.5px;color:#64748b;border-top:1px solid #f1f5f9;padding-top:7px;margin-top:4px}
.fd-banner{background:linear-gradient(135deg,#fff,#f0f9ff);border:1px solid #bfdbfe;border-radius:18px;padding:18px 22px;direction:rtl;color:#0f172a}
.fd-banner h3{margin:4px 0 6px;font-size:17px;color:#0f172a}
.fd-banner p{font-size:13px;color:#334155;line-height:1.8;margin:0}
.fd-warn{background:#fff1f2;border:1px solid #fecdd3;color:#881337;border-radius:12px;padding:10px 14px;font-size:12.5px;direction:rtl;margin:6px 0}
.fd-ok{background:#ecfdf5;border:1px solid #a7f3d0;color:#065f46;border-radius:12px;padding:10px 14px;font-size:12.5px;direction:rtl;margin:6px 0}
.fd-box{border-radius:14px;padding:14px;direction:rtl;font-size:12px;line-height:1.8;height:100%}
.fd-box b.big{display:block;font-size:20px;margin:4px 0;direction:ltr;text-align:right}
.pos{color:#059669}.neg{color:#e11d48}
</style>
"""


def _sar(v):
    return f"{'-' if v < 0 else ''}{abs(round(v)):,.0f}"


def _mname(p):
    y, m = p.split("-")
    return f"{MONTHS_AR.get(m, m)} {y}"


def _card(lbl, val, sub="", cls=""):
    return (f"<div class='fd-card'><div class='fd-lbl'>{lbl}</div><div class='fd-val {cls}'>{val}</div>"
            f"<div class='fd-sub'>{sub}</div></div>")


def _starts(code, prefixes):
    return str(code).startswith(tuple(prefixes))


def _has(name, words):
    n = str(name)
    return any(w in n for w in words)


def build_monthly(pd, tb, year):
    """جدول شهري: مبيعات إجمالية، مرتجعات، خصومات، صافي، عمولات، مصاريف أخرى، فائض، مشتريات."""
    d = tb[(tb["Year"] == year) & (tb["Period"] != "Opening")].copy()
    if d.empty:
        return pd.DataFrame()
    d["AccountCode"] = d["AccountCode"].astype(str)
    d = d[~d["AccountCode"].map(lambda c: _starts(c, PRIVATE_PREFIX))]
    rev = d[d["AccountCode"].map(lambda c: _starts(c, MAP["revenue_prefix"]))]
    ret_m = rev["AccountName"].map(lambda n: _has(n, MAP["returns_words"]))
    dis_m = rev["AccountName"].map(lambda n: _has(n, MAP["discount_words"])) & ~ret_m
    sal_m = rev["AccountCode"].map(lambda c: _starts(c, MAP["sales_prefix"])) & ~ret_m & ~dis_m
    if not sal_m.any():
        sal_m = ~ret_m & ~dis_m
    exp = d[d["AccountCode"].map(lambda c: _starts(c, MAP["expense_prefix"]))]
    com_m = exp["AccountCode"].map(lambda c: _starts(c, MAP["commission_prefix"]))
    pur = d[d["Main01"].isin(MAP["purchases_main01"])].groupby("Period")["Amount"].sum()
    g = lambda df, m: df[m].groupby("Period")["Amount"].sum().abs()
    out = pd.DataFrame({
        "gross": g(rev, sal_m), "returns": g(rev, ret_m), "discounts": g(rev, dis_m),
        "commissions": g(exp, com_m), "purchases": pur,
        "opex_all": exp.groupby("Period")["Amount"].sum().abs(),
    }).fillna(0.0).sort_index()
    out["net"] = out["gross"] - out["returns"] - out["discounts"]
    out["opex"] = (out["opex_all"] - out["commissions"]).clip(lower=0)
    out["surplus"] = out["net"] - out["commissions"] - out["opex"]
    out["name"] = [_mname(p) for p in out.index]
    return out


def balances(pd, tb, year, prefixes=(), main02=()):
    """رصيد كل حساب (افتتاحي + حركة الشهور) للأكواد اللي تبدأ بـ prefixes أو التصنيف الرئيسي 02 = main02."""
    d = tb[(tb["Year"] == year)].copy()
    d["AccountCode"] = d["AccountCode"].astype(str)
    sel = d["AccountCode"].map(lambda c: _starts(c, prefixes)) if prefixes else d["Main02"].isin(main02)
    d = d[sel & ~d["AccountCode"].map(lambda c: _starts(c, PRIVATE_PREFIX))]
    if d.empty:
        return pd.DataFrame(columns=["AccountCode", "AccountName", "Balance"])
    return (d.groupby(["AccountCode", "AccountName"], as_index=False)["Amount"].sum().rename(columns={"Amount": "Balance"}))


def _render_dash(st, pd, tb, inv):
    st.markdown(CSS, unsafe_allow_html=True)
    if tb is None or tb.empty:
        st.info("مفيش بيانات ميزان مراجعة لسه.")
        return
    tb = tb.copy()
    tb["Amount"] = pd.to_numeric(tb["Amount"], errors="coerce").fillna(0.0)
    tb["Year"] = tb["Year"].astype(str).str.replace(r"\.0$", "", regex=True)
    years = sorted(tb["Year"].unique(), reverse=True)
    yr = st.selectbox("السنة المالية", years, key="fd_year") if len(years) > 1 else years[0]
    mon = build_monthly(pd, tb, yr)
    if mon.empty or mon["net"].sum() == 0:
        st.warning("مش قادر أحسب المبيعات من الميزان — ربط الحسابات محتاج تعديل (شوف «تشخيص ربط الحسابات» تحت).")
    # الشهور الناقصة: مبيعاتها أقل من 25% من الوسيط
    med = mon["net"].median() if not mon.empty else 0
    mon["partial"] = mon["net"] < 0.25 * med if med else False
    full = mon[~mon["partial"]]

    # ── الأرصدة ──
    cash = balances(pd, tb, yr, main02=MAP["cash_main02"])
    sup = balances(pd, tb, yr, MAP["supplier_prefix"])
    adv = sup[sup["Balance"] > 0]
    plat = balances(pd, tb, yr, MAP["platform_prefix"])
    cash_total = float(cash["Balance"].sum())
    sup_liab = float(-sup.loc[sup["Balance"] < 0, "Balance"].sum())
    adv_total = float(adv["Balance"].sum())
    plat_total = float(plat["Balance"].sum())
    inv_val, inv_qty = 0.0, 0.0
    if inv is not None and not inv.empty:
        iv = inv.copy()
        iv["Year"] = iv["Year"].astype(str).str.replace(r"\.0$", "", regex=True)
        iv = iv[iv["Year"] == yr] if (iv["Year"] == yr).any() else iv
        for c in ("Qty", "Value"):
            iv[c] = pd.to_numeric(iv[c], errors="coerce").fillna(0.0)
        inv_val, inv_qty = float(iv["Value"].sum()), float(iv["Qty"].sum())
    else:
        iv = None

    # ── 1) البانر ──
    if not full.empty:
        peak = full["net"].idxmax()
        last = full.index[-1]
        comm_pct = full["commissions"].sum() / full["net"].sum() * 100 if full["net"].sum() else 0
        head = f"صافي المبيعات {full['net'].sum() / 1e6:,.2f} مليون ر.س في {len(full)} شهر مكتمل، والفائض التشغيلي {full['surplus'].sum() / 1e6:,.2f} مليون"
        desc = (f"ذروة المبيعات كانت في <b>{mon.loc[peak, 'name']}</b> ({mon.loc[peak, 'net'] / 1e6:,.2f}M)، وآخر شهر مكتمل <b>{mon.loc[last, 'name']}</b> "
                f"({mon.loc[last, 'net'] / 1e6:,.2f}M). عمولات المنصات = <b>{comm_pct:.1f}%</b> من صافي المبيعات. السيولة بالبنوك <b>{cash_total / 1e6:,.2f}M</b> "
                f"والمخزون <b>{inv_val / 1e6:,.2f}M</b>.")
    else:
        head, desc = "لسه مفيش شهور مكتملة", ""
    st.markdown(f"<div class='fd-banner'><span style='font-size:11.5px;font-weight:800;color:#1d4ed8'>🧭 نبض الشركة واتجاهها</span><h3>{head}</h3><p>{desc}</p></div>",
                unsafe_allow_html=True)
    for p in mon.index[mon["partial"]]:
        st.markdown(f"<div class='fd-warn'>⚠️ <b>{mon.loc[p, 'name']}</b> غير مكتمل في الميزان (مبيعاته {_sar(mon.loc[p, 'net'])} فقط) — غالبًا فواتير المبيعات لسه متقيّدتش. "
                    f"مش داخل في الإجماليات.</div>", unsafe_allow_html=True)
    st.write("")

    # ── 2) كروت المؤشرات ──
    mg = (full["surplus"].sum() / full["net"].sum() * 100) if (not full.empty and full["net"].sum()) else 0
    cards = [
        ("صافي المبيعات (الشهور المكتملة)", _sar(full["net"].sum()) if not full.empty else "—", f"{len(full)} شهر • الذروة: {mon.loc[full['net'].idxmax(), 'name'] if not full.empty else '—'}", ""),
        ("الفائض التشغيلي (قبل تكلفة البضاعة)", _sar(full["surplus"].sum()) if not full.empty else "—", f"هامش {mg:.1f}% بعد العمولات والمصاريف", "pos"),
        ("السيولة بالبنوك والصندوق", _sar(cash_total), f"{len(cash)} حساب", ""),
        ("المخزون (جرد INV)", _sar(inv_val), f"{inv_qty:,.0f} وحدة", ""),
        ("دفعات مقدمة وأصول قيد التوريد", _sar(adv_total), "حسابات مدينة عند الموردين", ""),
        ("التزامات الموردين", _sar(sup_liab), f"{int((sup['Balance'] < 0).sum())} مورد دائن", "neg"),
    ]
    for row in (cards[:3], cards[3:]):
        cols = st.columns(3)
        for c, (l, v, s, cl) in zip(cols, row):
            c.markdown(_card(l, v + " ر.س" if v != "—" else v, s, cl), unsafe_allow_html=True)
        st.write("")

    # ── 3) المسار + تشخيص الشهر ──
    st.markdown("#### 📈 مسار المبيعات والفائض والعمولات")
    if not mon.empty:
        ch = mon[["net", "surplus", "commissions"]].rename(columns={"net": "صافي المبيعات", "surplus": "الفائض", "commissions": "العمولات"})
        ch.index = mon["name"]
        st.line_chart(ch, height=260)
        names = list(mon["name"])
        sel = st.radio("اختر الشهر للتشخيص", names, index=len(names) - 1, horizontal=True, key="fd_month")
        p = mon.index[names.index(sel)]
        i = list(mon.index).index(p)
        cur = mon.loc[p]
        prev = mon.iloc[i - 1] if i > 0 else None
        c1, c2 = st.columns([1, 1])
        def chg(a, b):
            return (a - b) / b * 100 if b else 0.0
        with c1:
            sc = chg(cur["net"], prev["net"]) if prev is not None else None
            uc = chg(cur["surplus"], prev["surplus"]) if prev is not None else None
            st.markdown(_card(f"صافي المبيعات — {sel}", _sar(cur["net"]) + " ر.س",
                              "شهر الأساس" if sc is None else f"{'↗' if sc >= 0 else '↘'} {sc:+.1f}% عن الشهر السابق", "pos" if (sc or 0) >= 0 else "neg"), unsafe_allow_html=True)
        with c2:
            st.markdown(_card(f"الفائض التشغيلي — {sel}", _sar(cur["surplus"]) + " ر.س",
                              "" if uc is None else f"{'↗' if uc >= 0 else '↘'} {uc:+.1f}% عن الشهر السابق", "pos" if cur["surplus"] >= 0 else "neg"), unsafe_allow_html=True)
        notes = []
        if cur["net"]:
            notes.append(f"المرتجعات {_sar(cur['returns'])} ر.س ({cur['returns'] / cur['gross'] * 100 if cur['gross'] else 0:.1f}% من الإجمالي)")
            notes.append(f"عمولات المنصات {_sar(cur['commissions'])} ر.س ({cur['commissions'] / cur['net'] * 100:.1f}% من صافي المبيعات)")
        if cur["purchases"]:
            notes.append(f"مشتريات البضاعة {_sar(cur['purchases'])} ر.س")
        notes.append(f"مصاريف تشغيل أخرى {_sar(cur['opex'])} ر.س")
        if prev is not None:
            for k, lbl in (("returns", "المرتجعات"), ("commissions", "العمولات"), ("opex", "المصاريف الأخرى")):
                if prev[k] and abs(cur[k] - prev[k]) / prev[k] > 0.3:
                    notes.append(f"⚠️ {lbl} {'زادت' if cur[k] > prev[k] else 'قلّت'} {abs(chg(cur[k], prev[k])):.0f}% عن الشهر السابق")
        st.markdown("<div class='fd-ok' style='background:#eff6ff;border-color:#bfdbfe;color:#1e3a8a'>" + "<br>".join("• " + n for n in notes) + "</div>", unsafe_allow_html=True)

    # ── 4) أين فلوس وبضاعة الشركة ──
    st.markdown("#### 🗺️ أين توجد أموال وبضائع الشركة اليوم؟")
    b = st.columns(4)
    def box(col, title, total, lines, bg, bd, fg):
        col.markdown(f"<div class='fd-box' style='background:{bg};border:1px solid {bd};color:{fg}'><b>{title}</b><b class='big'>{_sar(total)} ر.س</b>{lines}</div>", unsafe_allow_html=True)
    top = lambda df, n=3: "<br>".join(f"• {r.AccountName[:34]}: <b>{_sar(r.Balance)}</b>" for r in df.reindex(df["Balance"].abs().sort_values(ascending=False).index).head(n).itertuples())
    box(b[0], "1. سيولة نقدية جاهزة", cash_total, top(cash), "#ecfdf5", "#a7f3d0", "#065f46")
    inv_lines = ""
    if iv is not None and not iv.empty:
        w = iv.groupby("Warehouse")["Value"].sum().sort_values(ascending=False).head(3)
        inv_lines = "<br>".join(f"• {k[:30]}: <b>{_sar(v)}</b>" for k, v in w.items()) + f"<br>• الكمية: <b>{inv_qty:,.0f}</b> وحدة"
    box(b[1], "2. بضاعة بالمستودعات", inv_val, inv_lines, "#eff6ff", "#bfdbfe", "#1e3a8a")
    box(b[2], "3. دفعات مقدمة / قيد التوريد", adv_total, top(adv), "#fffbeb", "#fde68a", "#78350f")
    def _pg(n):
        n = str(n)
        return "نون" if "نون" in n else ("أمازون" if ("امازون" in n or "أمازون" in n) else ("تريندول" if ("تريندول" in n or "ترندول" in n) else "أخرى"))
    pl = plat.assign(g=plat["AccountName"].map(_pg)).groupby("g")["Balance"].sum().sort_values()
    pl_lines = "<br>".join(f"• {k}: <b>{_sar(v)}</b>" for k, v in pl.items()) + ("<br><em>(سالب = لسه ماتقيّدتش الفواتير)</em>" if plat_total < 0 else "")
    box(b[3], "4. أرصدة المنصات", plat_total, pl_lines, "#fff1f2", "#fecdd3", "#881337")
    st.write("")

    # ── 5) مقارنة شهرين + المصاريف ──
    st.markdown("#### ⚖️ مقارنة شهر بشهر وأين زاد الصرف؟")
    if len(mon) >= 2:
        names = list(mon["name"])
        ca, cb = st.columns(2)
        a = ca.selectbox("الشهر الحالي", names, index=len(names) - 1, key="fd_ma")
        bm = cb.selectbox("مقابل الشهر", names, index=max(0, len(names) - 2), key="fd_mb")
        A, B = mon.iloc[names.index(a)], mon.iloc[names.index(bm)]
        rows = []
        for k, lbl in (("net", "صافي المبيعات"), ("returns", "المرتجعات"), ("commissions", "عمولات المنصات"), ("opex", "مصاريف أخرى"), ("surplus", "الفائض التشغيلي")):
            d = A[k] - B[k]
            rows.append({"البند": lbl, a: A[k], bm: B[k], "الفرق": d, "التغيّر %": (d / B[k] * 100) if B[k] else 0.0})
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True,
                     column_config={c: st.column_config.NumberColumn(c, format="%.0f") for c in (a, bm, "الفرق")} | {"التغيّر %": st.column_config.NumberColumn("التغيّر %", format="%.1f")})
    d = tb[(tb["Year"] == yr) & (tb["Period"] != "Opening")].copy()
    d["AccountCode"] = d["AccountCode"].astype(str)
    d = d[d["AccountCode"].map(lambda c: _starts(c, MAP["expense_prefix"])) & ~d["AccountCode"].map(lambda c: _starts(c, PRIVATE_PREFIX))]
    if not d.empty:
        def grp(c):
            for nm, pf in EXPENSE_GROUPS:
                if _starts(c, pf):
                    return nm
            return "مصاريف أخرى"
        d["g"] = d["AccountCode"].map(grp)
        pv = d.pivot_table(index="g", columns="Period", values="Amount", aggfunc="sum", fill_value=0.0).abs()
        tot = pv.sum(axis=1)
        peak = pv.idxmax(axis=1).map(_mname)
        ex = pd.DataFrame({"بند المصروف": pv.index, "الإجمالي": tot.values, "الحصة %": (tot / tot.sum() * 100).values, "شهر الذروة": peak.values,
                           "قيمة الذروة": pv.max(axis=1).values}).sort_values("الإجمالي", ascending=False)
        st.dataframe(ex, use_container_width=True, hide_index=True,
                     column_config={"الإجمالي": st.column_config.NumberColumn(format="%.0f"), "قيمة الذروة": st.column_config.NumberColumn(format="%.0f"),
                                    "الحصة %": st.column_config.NumberColumn(format="%.1f")})

    # ── 6) الموردين والبنوك ──
    st.markdown("#### 🏦 البنوك والموردين")
    t1, t2, t3 = st.tabs(["💵 البنوك والصناديق", "🚢 الموردين والدفعات", "📦 شواذ الجرد"])
    with t1:
        if cash.empty:
            st.info("مفيش حسابات نقدية مطابقة لأكواد الربط.")
        else:
            c = cash.sort_values("Balance", ascending=False).rename(columns={"AccountCode": "الكود", "AccountName": "الحساب", "Balance": "الرصيد"})
            c["الحصة %"] = c["الرصيد"] / c["الرصيد"].sum() * 100 if c["الرصيد"].sum() else 0.0
            st.dataframe(c, use_container_width=True, hide_index=True, column_config={"الرصيد": st.column_config.NumberColumn(format="%.0f"), "الحصة %": st.column_config.NumberColumn(format="%.1f")})
    with t2:
        s1, s2 = st.columns(2)
        sd = sup[sup["Balance"] < 0].sort_values("Balance").head(15).rename(columns={"AccountCode": "الكود", "AccountName": "المورد", "Balance": "المستحق"})
        ad = adv.sort_values("Balance", ascending=False).head(15).rename(columns={"AccountCode": "الكود", "AccountName": "الجهة", "Balance": "الدفعة المقدمة"})
        s1.markdown("**التزامات الموردين (أكبر 15)**")
        s1.dataframe(sd, use_container_width=True, hide_index=True, column_config={"المستحق": st.column_config.NumberColumn(format="%.0f")})
        s2.markdown("**دفعات مقدمة / قيد التوريد (أكبر 15)**")
        s2.dataframe(ad, use_container_width=True, hide_index=True, column_config={"الدفعة المقدمة": st.column_config.NumberColumn(format="%.0f")})
    with t3:
        if iv is None or iv.empty:
            st.info("مفيش جرد.")
        else:
            neg = iv[iv["Qty"] < 0]
            zc = iv[(iv["Qty"] > 0) & (iv["Value"] == 0)]
            m = st.columns(3)
            m[0].metric("أصناف بكمية سالبة", f"{len(neg):,}", f"{neg['Qty'].sum():,.0f} وحدة")
            m[1].metric("أصناف بتكلفة صفر", f"{len(zc):,}", f"{zc['Qty'].sum():,.0f} وحدة")
            m[2].metric("إجمالي أصناف معيبة", f"{len(neg) + len(zc):,}")
            f = st.radio("عرض", ["سالبة", "تكلفة صفر"], horizontal=True, key="fd_inv_f")
            x = (neg if f == "سالبة" else zc).rename(columns={"ItemCode": "الكود", "ItemName": "الصنف", "Warehouse": "المستودع", "Qty": "الكمية", "Price": "التكلفة", "Value": "القيمة"})
            st.dataframe(x[["الكود", "الصنف", "المستودع", "الكمية", "التكلفة", "القيمة"]].sort_values("الكمية", ascending=(f == "سالبة")).head(300),
                         use_container_width=True, hide_index=True)

    # ── 7) تشخيص الربط ──
    with st.expander("🔧 تشخيص ربط الحسابات (لو رقم مش مظبوط)", expanded=False):
        st.caption("الأرقام فوق بتتحسب من أكواد حسابات مربوطة في أول قسم «لوحة القيادة» في ملف finance_tb.py (MAP). لو أرقام المبيعات أو العمولات مش مطابقة لملف المحاسب، ابعتلي الجدول ده.")
        dd = tb[(tb["Year"] == yr) & (tb["Period"] != "Opening")].copy()
        dd["AccountCode"] = dd["AccountCode"].astype(str)
        top20 = dd.groupby(["AccountCode", "AccountName", "Main01"], as_index=False)["Amount"].sum()
        top20 = top20.reindex(top20["Amount"].abs().sort_values(ascending=False).index).head(40)
        st.dataframe(top20.rename(columns={"AccountCode": "الكود", "AccountName": "الحساب", "Main01": "الرئيسي", "Amount": "مجموع الحركة"}),
                     use_container_width=True, hide_index=True)
        if not mon.empty:
            st.dataframe(mon.drop(columns=["name"]).round(0), use_container_width=True)
