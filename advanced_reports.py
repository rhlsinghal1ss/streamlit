import pandas as pd
import numpy as np
from datetime import date, datetime
from io import BytesIO


def _num(df, cols):
    df = df.copy()
    for c in cols:
        if c not in df.columns:
            df[c] = 0
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    return df


def _money(v, decimals=0):
    try:
        return f"₹ {float(v):,.{decimals}f}"
    except Exception:
        return "₹ 0"

def _category_color_style(view, colors):
    if not colors or "Category" not in view.columns:
        return view.style
    def row_style(row):
        c = str(row.get("Category", "")).strip()
        color = str(colors.get(c, "")).strip()
        if not color:
            return [""] * len(row)
        # Keep the user-selected color visible without overwhelming numeric heatmaps.
        styles = [""] * len(row)
        try:
            idx = list(view.columns).index("Category")
            styles[idx] = f"background-color:{color};font-weight:700;"
        except Exception:
            pass
        return styles
    return view.style.apply(row_style, axis=1)


def _prepare(sales, load_products):
    s = sales.copy()
    if s.empty:
        return s
    if "Date" not in s.columns:
        s["Date"] = pd.NaT
    s["Date"] = pd.to_datetime(s["Date"], errors="coerce")
    s = s.dropna(subset=["Date"])
    s = _num(s, ["Qty", "PTR", "Master PTR", "PTD", "Amount", "Expected Profit", "Actual Profit", "Profit Leakage", "Discount"])
    for c in ["Bill No", "CSO", "Product"]:
        if c not in s.columns:
            s[c] = ""
        s[c] = s[c].fillna("").astype(str).str.strip()

    # Category comes from Product Master so old sales records do not need rewriting.
    try:
        pm = load_products(active_only=False).copy()
        if not pm.empty and "Product" in pm.columns:
            pm["Product"] = pm["Product"].fillna("").astype(str).str.strip()
            if "Category" not in pm.columns:
                pm["Category"] = ""
            pm["Category"] = pm["Category"].fillna("").astype(str).str.strip()
            pm = pm[["Product", "Category"]].drop_duplicates("Product")
            s = s.merge(pm, on="Product", how="left")
        else:
            s["Category"] = ""
    except Exception:
        s["Category"] = ""
    s["Category"] = s["Category"].fillna("").replace("", "Uncategorized")
    return s


def _xlsx_bytes(df, sheet="Report"):
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet[:31])
    return bio.getvalue()


def _download(st, df, filename):
    st.download_button(
        "⬇ Download Excel",
        _xlsx_bytes(df),
        filename,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )


def _filter_block(st, s):
    st.markdown("### 🔎 Report Filters")
    c1, c2, c3, c4, c5 = st.columns(5)
    min_d = s["Date"].min().date()
    max_d = s["Date"].max().date()
    default_d = date.today() if min_d <= date.today() <= max_d else max_d
    with c1:
        start = st.date_input("From Date", default_d, min_value=min_d, max_value=max_d, key="reports_from")
    with c2:
        end = st.date_input("To Date", default_d, min_value=min_d, max_value=max_d, key="reports_to")
    with c3:
        csos = ["All"] + sorted(x for x in s["CSO"].unique().tolist() if x)
        cso = st.selectbox("Select CSO", csos, key="reports_cso")
    with c4:
        products = ["All"] + sorted(x for x in s["Product"].unique().tolist() if x)
        product = st.selectbox("Select Product", products, key="reports_product")
    with c5:
        cats = ["All"] + sorted(x for x in s["Category"].unique().tolist() if x)
        category = st.selectbox("Select Category", cats, key="reports_category")

    if start > end:
        st.error("From Date cannot be after To Date.")
        return None

    q = s[(s["Date"].dt.date >= start) & (s["Date"].dt.date <= end)].copy()
    if cso != "All":
        q = q[q["CSO"] == cso]
    if product != "All":
        q = q[q["Product"] == product]
    if category != "All":
        q = q[q["Category"] == category]
    return q


def _styled_table(st, df, money_cols=None, percent_cols=None, quantity_cols=None, heat_cols=None, leakage_cols=None, height=None):
    """Consistent old-style visual tables: readable numbers + green/blue/red heat."""
    if df is None:
        return
    view = df.copy()
    money_cols = money_cols or []
    percent_cols = percent_cols or []
    quantity_cols = quantity_cols or []
    heat_cols = heat_cols or []
    leakage_cols = leakage_cols or []

    fmt = {}
    for c in money_cols:
        if c in view.columns:
            fmt[c] = lambda x: f"₹ {float(x):,.0f}"
    for c in percent_cols:
        if c in view.columns:
            fmt[c] = lambda x: f"{float(x):,.2f}%"
    for c in quantity_cols:
        if c in view.columns:
            fmt[c] = lambda x: f"{float(x):,.0f}"
    for c in ["Avg Bill"]:
        if c in view.columns:
            fmt[c] = lambda x: f"₹ {float(x):,.0f}"

    sty = view.style.format(fmt, na_rep="—")
    if heat_cols:
        valid = [c for c in heat_cols if c in view.columns]
        if valid:
            sty = sty.background_gradient(cmap="Greens", subset=valid)
    leak = [c for c in leakage_cols if c in view.columns]
    if leak:
        sty = sty.background_gradient(cmap="Reds", subset=leak)
    # Make the key financial columns visually distinct without changing the data.
    for c in ["Actual Profit", "Actual_Profit", "Profit"]:
        if c in view.columns:
            sty = sty.background_gradient(cmap="Greens", subset=[c])
    for c in ["Profit Margin %", "Margin %"]:
        if c in view.columns:
            sty = sty.background_gradient(cmap="Blues", subset=[c])
    try:
        sty = sty.set_properties(**{"text-align": "right"})
        sty = sty.set_table_styles([
            {"selector": "th", "props": [("font-weight", "700"), ("background-color", "#f3f6fa")]},
            {"selector": "td", "props": [("padding", "6px 9px")]},
        ])
    except Exception:
        pass
    # Streamlit no longer accepts height=None. Omit height unless explicitly supplied.
    kwargs = {"use_container_width": True, "hide_index": True}
    if isinstance(height, int) and height > 0:
        kwargs["height"] = height
    st.dataframe(sty, **kwargs)


def _kpi_card(st, icon, label, value, tone, accent):
    """Rich KPI card using Streamlit HTML rendering; never pass card markup through st.write."""
    html = f"""
    <div style="
        min-height:142px; width:100%; box-sizing:border-box; padding:18px 18px 16px;
        border-radius:18px; color:#fff; overflow:hidden; position:relative;
        background:linear-gradient(145deg,{accent} 0%,#172554 52%,#0b1638 100%);
        border:1px solid rgba(255,255,255,.16);
        box-shadow:0 10px 22px rgba(15,23,42,.22), inset 0 1px 0 rgba(255,255,255,.18), inset 0 -8px 18px rgba(0,0,0,.13);
    ">
      <div style="position:absolute;right:-25px;top:-35px;width:105px;height:105px;border-radius:50%;background:rgba(255,255,255,.09);box-shadow:0 0 35px rgba(255,255,255,.08)"></div>
      <div style="font-size:14px;font-weight:700;letter-spacing:.2px;opacity:.92;position:relative">{icon}&nbsp; {label}</div>
      <div style="font-size:27px;line-height:1.18;font-weight:850;margin-top:18px;word-break:break-word;position:relative">{value}</div>
      <div style="font-size:11px;margin-top:10px;opacity:.72;position:relative">{tone}</div>
    </div>
    """
    # st.html is preferred when available; fallback to markdown for older Streamlit.
    try:
        st.html(html)
    except Exception:
        st.markdown(html, unsafe_allow_html=True)


def _kpis(st, q):
    sales = q["Amount"].sum(); qty = q["Qty"].sum(); bills = q["Bill No"].nunique()
    profit = q["Actual Profit"].sum(); leakage = q["Profit Leakage"].sum()
    avg = sales / bills if bills else 0; margin = profit / sales * 100 if sales else 0
    cards = [
        ("💰", "Total Sales", _money(sales), "Gross billed sales", "#2563eb"),
        ("📦", "Total Qty", f"{qty:,.0f}", "Units sold", "#0891b2"),
        ("🧾", "Bills", f"{bills:,}", "Unique bills", "#7c3aed"),
        ("📈", "Actual Profit", _money(profit), "Profit after PTD / discounts", "#15803d"),
        ("⚠️", "Profit Leakage", _money(leakage), "Potential profit lost", "#dc2626"),
        ("💳", "Average Bill", _money(avg), "Sales ÷ bills", "#0369a1"),
        ("📊", "Profit Margin", f"{margin:.2f}%", "Actual profit ÷ sales", "#9333ea"),
    ]
    # 4 + 3 layout: enough width for large ₹ values and no ellipsis.
    row1 = st.columns(4, gap="medium")
    for col, card in zip(row1, cards[:4]):
        with col: _kpi_card(st, *card)
    st.write("")
    row2 = st.columns(4, gap="medium")
    for col, card in zip(row2[:3], cards[4:]):
        with col: _kpi_card(st, *card)


def _overview(st, q):
    st.subheader("📊 Sales Overview")
    d = q.groupby(q["Date"].dt.date).agg(Sales=("Amount", "sum"), Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum"))
    m = q.groupby(q["Date"].dt.to_period("M"))["Amount"].sum().rename("Sales").to_frame()
    a, b = st.columns(2)
    with a:
        st.markdown("**📈 Daily Sales Trend**")
        st.line_chart(d, height=300)
    with b:
        st.markdown("**📊 Monthly Sales Overview**")
        m.index = m.index.astype(str)
        st.bar_chart(m, height=300)

    st.divider()
    st.markdown("**🔥 Daily Performance**")
    daily = q.groupby(q["Date"].dt.date).agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum")
    ).reset_index().rename(columns={"Date": "Day"}).sort_values("Day", ascending=False)
    _styled_table(st, daily, money_cols=["Sales", "Profit", "Leakage"], quantity_cols=["Qty"], heat_cols=["Sales", "Profit"], leakage_cols=["Leakage"])
    if not daily.empty:
        best = daily.loc[daily["Sales"].idxmax()]
        st.success(f"🔥 Highest Sales Day: {best['Day']} ({_money(best['Sales'])})")
    _download(st, daily, "Daily_Report.xlsx")


def _cso(st, q):
    st.subheader("👨‍💼 CSO Analytics")
    df = q.groupby("CSO").agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum")
    ).reset_index().sort_values("Sales", ascending=False)
    df["Avg Bill"] = np.where(df["Bills"] > 0, df["Sales"] / df["Bills"], 0).round(2)
    df["Margin %"] = np.where(df["Sales"] != 0, df["Profit"] / df["Sales"] * 100, 0).round(2)
    _styled_table(st, df, money_cols=["Sales", "Profit", "Leakage", "Avg Bill"], quantity_cols=["Qty"], percent_cols=["Margin %"], heat_cols=["Sales", "Profit"], leakage_cols=["Leakage"])
    a, b = st.columns(2)
    with a:
        st.markdown("**Sales by CSO**")
        st.bar_chart(df.set_index("CSO")["Sales"])
    with b:
        st.markdown("**Profit Leakage by CSO**")
        st.bar_chart(df.set_index("CSO")["Leakage"])
    st.divider()
    st.markdown("**📦 CSO-wise Product Matrix (Quantity)**")
    matrix = pd.pivot_table(q, index="CSO", columns="Product", values="Qty", aggfunc="sum", fill_value=0)
    _styled_table(st, matrix.reset_index(), quantity_cols=[c for c in matrix.columns if c != "CSO"], heat_cols=[c for c in matrix.columns if c != "CSO"])
    _download(st, df, "CSO_Report.xlsx")


def _products(st, q, load_products=None):
    st.subheader("📦 Product Analytics")
    df = q.groupby("Product").agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Expected_Profit=("Expected Profit", "sum"), Actual_Profit=("Actual Profit", "sum"),
        Leakage=("Profit Leakage", "sum")
    ).reset_index().sort_values("Sales", ascending=False)
    df["Margin %"] = np.where(df["Sales"] != 0, df["Actual_Profit"] / df["Sales"] * 100, 0).round(2)
    df["Contribution %"] = np.where(df["Sales"].sum() != 0, df["Sales"] / df["Sales"].sum() * 100, 0).round(2)
    _styled_table(st, df, money_cols=["Sales", "Expected_Profit", "Actual_Profit", "Leakage"], quantity_cols=["Qty"], percent_cols=["Margin %", "Contribution %"], heat_cols=["Sales", "Actual_Profit"], leakage_cols=["Leakage"])
    a, b = st.columns(2)
    with a:
        st.markdown("**🏆 Top Selling Products**")
        st.bar_chart(df.head(10).set_index("Product")["Sales"])
    with b:
        st.markdown("**📦 Quantity Movement**")
        st.bar_chart(df.sort_values("Qty", ascending=False).head(10).set_index("Product")["Qty"])
    st.divider()
    st.markdown("**🚫 Zero Sale Products in Selected Period**")
    if load_products is not None:
        try:
            master = load_products(active_only=False).copy()
            if "Product" in master.columns:
                master_names = master["Product"].fillna("").astype(str).str.strip()
                sold_names = set(q["Product"].fillna("").astype(str).str.strip())
                zero = master_names[(master_names != "") & (~master_names.isin(sold_names))].drop_duplicates().sort_values().to_frame(name="Product")
                if zero.empty:
                    st.success("No zero-sale products in the selected period.")
                else:
                    st.caption(f"{len(zero):,} products from the master have no sales in the selected period.")
                    st.dataframe(zero, use_container_width=True, hide_index=True)
                    _download(st, zero, "Zero_Sale_Products.xlsx")
            else:
                st.info("Product master does not contain a Product column.")
        except Exception as e:
            st.warning(f"Could not build the zero-sale product list: {e}")
    else:
        st.info("Product master loader is unavailable for this report view.")
    _download(st, df, "Product_Report.xlsx")


def _category(st, q, category_colors=None):
    st.subheader("🏷️ Category Analysis")
    df = q.groupby("Category").agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Expected_Profit=("Expected Profit", "sum"), Actual_Profit=("Actual Profit", "sum"),
        Profit_Leakage=("Profit Leakage", "sum")
    ).reset_index().sort_values("Sales", ascending=False)
    df["Profit Margin %"] = np.where(df["Sales"] != 0, df["Actual_Profit"] / df["Sales"] * 100, 0).round(2)
    df["Sales Share %"] = np.where(df["Sales"].sum() != 0, df["Sales"] / df["Sales"].sum() * 100, 0).round(2)
    # Category colors saved in Master Control are applied directly to the Category cells.
    styled = _category_color_style(df, category_colors or {})
    styled = styled.format({c: (lambda x: f"₹ {float(x):,.0f}") for c in ["Sales", "Expected_Profit", "Actual_Profit", "Profit_Leakage"]})
    styled = styled.format({c: (lambda x: f"{float(x):,.0f}") for c in ["Qty"]})
    styled = styled.format({c: (lambda x: f"{float(x):,.2f}%") for c in ["Profit Margin %", "Sales Share %"]})
    styled = styled.background_gradient(cmap="Greens", subset=[c for c in ["Sales", "Actual_Profit"] if c in df.columns])
    styled = styled.background_gradient(cmap="Reds", subset=["Profit_Leakage"])
    st.dataframe(styled, use_container_width=True, hide_index=True)
    a, b, c = st.columns(3)
    with a: st.bar_chart(df.set_index("Category")["Sales"])
    with b: st.bar_chart(df.set_index("Category")["Actual_Profit"])
    with c: st.bar_chart(df.set_index("Category")["Profit_Leakage"])
    st.divider()
    st.markdown("**Category → Product Breakdown**")
    bd = q.groupby(["Category", "Product"]).agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Actual_Profit=("Actual Profit", "sum"), Profit_Leakage=("Profit Leakage", "sum")
    ).reset_index().sort_values(["Category", "Sales"], ascending=[True, False])
    bd_styled = _category_color_style(bd, category_colors or {})
    bd_styled = bd_styled.format({c: (lambda x: f"₹ {float(x):,.0f}") for c in ["Sales", "Actual_Profit", "Profit_Leakage"]})
    bd_styled = bd_styled.format({"Qty": lambda x: f"{float(x):,.0f}"})
    bd_styled = bd_styled.background_gradient(cmap="Greens", subset=[c for c in ["Sales", "Actual_Profit"] if c in bd.columns])
    bd_styled = bd_styled.background_gradient(cmap="Reds", subset=["Profit_Leakage"])
    st.dataframe(bd_styled, use_container_width=True, hide_index=True)
    _download(st, df, "Category_Report.xlsx")


def _trends(st, q):
    st.subheader("📈 Trends & Growth")
    period = st.radio("Trend period", ["Daily", "Weekly", "Monthly"], horizontal=True, key="reports_trend_type")
    if period == "Daily":
        key = q["Date"].dt.date
        window = 7
    elif period == "Weekly":
        key = q["Date"].dt.to_period("W").astype(str)
        window = 4
    else:
        key = q["Date"].dt.to_period("M").astype(str)
        window = 3

    g = q.groupby(key).agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum")
    )
    g["Margin %"] = np.where(g["Sales"] != 0, g["Profit"] / g["Sales"] * 100, 0).round(2)
    g["Sales Growth %"] = g["Sales"].pct_change().mul(100).round(2)
    g["Profit Growth %"] = g["Profit"].pct_change().mul(100).round(2)
    g["Sales Moving Avg"] = g["Sales"].rolling(window, min_periods=1).mean().round(2)

    st.markdown("**Sales / Profit / Leakage Trend**")
    st.line_chart(g[["Sales", "Profit", "Leakage"]], height=360)
    st.markdown(f"**Moving Average — Sales ({window} {period.lower()} periods)**")
    st.line_chart(g[["Sales", "Sales Moving Avg"]], height=260)
    _styled_table(st, g.reset_index().rename(columns={g.index.name or "index": "Period"}), money_cols=["Sales", "Profit", "Leakage", "Sales Moving Avg"], quantity_cols=["Qty"], percent_cols=["Margin %", "Sales Growth %", "Profit Growth %"], heat_cols=["Sales", "Profit"], leakage_cols=["Leakage"])

    st.divider()
    st.markdown("### Month-over-Month")
    monthly = q.groupby(q["Date"].dt.to_period("M")).agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
        Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum")
    )
    for col, label in [("Sales", "Sales MoM %"), ("Profit", "Profit MoM %"), ("Leakage", "Leakage MoM %")]:
        monthly[label] = monthly[col].pct_change().mul(100).round(2)
    monthly.index = monthly.index.astype(str)
    _styled_table(st, monthly.reset_index().rename(columns={"index": "Month"}), money_cols=["Sales", "Profit", "Leakage"], quantity_cols=["Qty"], percent_cols=["Sales MoM %", "Profit MoM %", "Leakage MoM %"], heat_cols=["Sales", "Profit"], leakage_cols=["Leakage"])



def _profit(st, q):
    st.subheader("💰 Profit Analytics")
    df = q.groupby("Product").agg(
        Expected_Profit=("Expected Profit", "sum"), Actual_Profit=("Actual Profit", "sum"),
        Leakage=("Profit Leakage", "sum"), Sales=("Amount", "sum"), Qty=("Qty", "sum")
    ).reset_index().sort_values("Actual_Profit", ascending=False)
    df["Margin %"] = np.where(df["Sales"] != 0, df["Actual_Profit"] / df["Sales"] * 100, 0).round(2)
    _styled_table(st, df, money_cols=["Expected_Profit", "Actual_Profit", "Leakage", "Sales"], quantity_cols=["Qty"], percent_cols=["Margin %"], heat_cols=["Actual_Profit"], leakage_cols=["Leakage"])
    a, b = st.columns(2)
    with a: st.bar_chart(df.head(10).set_index("Product")["Actual_Profit"])
    with b: st.bar_chart(df.sort_values("Leakage", ascending=False).head(10).set_index("Product")["Leakage"])
    st.divider()
    st.markdown("**🚨 Leakage Bills**")
    lb_cols = [c for c in ["Bill No", "Date", "CSO", "Product", "Qty", "PTR", "Master PTR", "PTD", "Profit Leakage"] if c in q.columns]
    lb = q[q["Profit Leakage"] > 0][lb_cols].sort_values("Profit Leakage", ascending=False)
    if lb.empty:
        st.success("No leakage bills found")
    else:
        _styled_table(st, lb, money_cols=["PTR", "Master PTR", "PTD", "Profit Leakage"], quantity_cols=["Qty"], leakage_cols=["Profit Leakage"])
        _download(st, lb, "Leakage_Bills.xlsx")


def _top_bottom(st, q):
    st.subheader("🏆 Top / Bottom 10")
    metric = st.selectbox("Rank by", ["Sales", "Qty", "Actual Profit", "Profit Leakage"], key="reports_rank_metric")
    df = q.groupby("Product").agg(
        Sales=("Amount", "sum"), Qty=("Qty", "sum"), Actual_Profit=("Actual Profit", "sum"),
        Profit_Leakage=("Profit Leakage", "sum")
    ).reset_index()
    top = df.sort_values(metric, ascending=False).head(10)
    bottom = df.sort_values(metric, ascending=True).head(10)
    a, b = st.columns(2)
    with a:
        st.markdown("**🏆 Top 10**")
        _styled_table(st, top, money_cols=["Sales", "Actual_Profit", "Profit_Leakage"], quantity_cols=["Qty"], heat_cols=[metric] if metric in ["Sales", "Actual_Profit"] else [], leakage_cols=["Profit_Leakage"] if metric == "Profit_Leakage" else [])
        if not top.empty: st.bar_chart(top.set_index("Product")[metric])
    with b:
        st.markdown("**⬇ Bottom 10**")
        _styled_table(st, bottom, money_cols=["Sales", "Actual_Profit", "Profit_Leakage"], quantity_cols=["Qty"], heat_cols=[metric] if metric in ["Sales", "Actual_Profit"] else [], leakage_cols=["Profit_Leakage"] if metric == "Profit_Leakage" else [])
        if not bottom.empty: st.bar_chart(bottom.set_index("Product")[metric])


def _detailed(st, q):
    st.subheader("📋 Detailed Sales Explorer")
    cols = [c for c in ["Bill No", "Date", "CSO", "Product", "Category", "Qty", "PTR", "Master PTR", "PTD", "Amount", "Expected Profit", "Actual Profit", "Profit Leakage", "Discount"] if c in q.columns]
    d = q[cols].sort_values("Date", ascending=False).reset_index(drop=True)
    _styled_table(st, d, money_cols=["PTR", "Master PTR", "PTD", "Amount", "Expected Profit", "Actual Profit", "Profit Leakage", "Discount"], quantity_cols=["Qty"], heat_cols=["Amount", "Actual Profit"], leakage_cols=["Profit Leakage"])
    _download(st, d, f"Reports_{datetime.now().strftime('%d%m%Y_%H%M')}.xlsx")


def render_advanced_reports(st, sales, load_products, load_category_colors=None):
    st.title("📊 Reports")
    st.caption("Simple filters first: dates + CSO + Product + Category. Detailed analysis stays inside the report tabs.")
    if sales is None or sales.empty:
        st.warning("No sales data available")
        return

    s = _prepare(sales, load_products)
    if s.empty:
        st.warning("No valid dated sales data available")
        return

    q = _filter_block(st, s)
    if q is None:
        return
    if q.empty:
        st.warning("No data after the selected filters.")
        return

    _kpis(st, q)
    st.divider()
    tabs = st.tabs([
        "📊 Overview", "👨‍💼 CSO Analytics", "📦 Product Analytics",
        "🏷 Category Analysis", "📈 Trends", "💰 Profit Analytics",
        "🏆 Top / Bottom", "📋 Detailed Data"
    ])
    with tabs[0]: _overview(st, q)
    with tabs[1]: _cso(st, q)
    with tabs[2]: _products(st, q, load_products)
    with tabs[3]: _category(st, q, load_category_colors() if load_category_colors else {})
    with tabs[4]: _trends(st, q)
    with tabs[5]: _profit(st, q)
    with tabs[6]: _top_bottom(st, q)
    with tabs[7]: _detailed(st, q)
