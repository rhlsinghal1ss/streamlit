import pandas as pd
import numpy as np


def _money(v, decimals=2):
    try:
        return f"₹ {float(v):,.{decimals}f}"
    except Exception:
        return "₹ 0.00"


def _prepare(sales, load_products, get_ptd):
    s = sales.copy()
    if s.empty:
        return s
    s["Date"] = pd.to_datetime(s.get("Date"), errors="coerce")
    s = s.dropna(subset=["Date"]).copy()
    for c in ["Qty", "PTR", "Master PTR", "PTD", "Amount", "Expected Profit", "Actual Profit", "Profit Leakage"]:
        if c not in s.columns:
            s[c] = 0
        s[c] = pd.to_numeric(s[c], errors="coerce").fillna(0)
    for c in ["Product", "CSO"]:
        if c not in s.columns:
            s[c] = ""
        s[c] = s[c].fillna("").astype(str).str.strip()

    # Product master may or may not contain Category. Avoid merge collisions with
    # historical sales files that already have Category.
    try:
        pm = load_products(active_only=False).copy()
        if not pm.empty and "Product" in pm.columns:
            pm["Product"] = pm["Product"].fillna("").astype(str).str.strip()
            pm = pm.drop_duplicates("Product")
            if "PTR" in pm.columns:
                pm["Current Master PTR"] = pd.to_numeric(pm["PTR"], errors="coerce").fillna(0)
            else:
                pm["Current Master PTR"] = 0
            master_cols = ["Product", "Current Master PTR"] + (["Category"] if "Category" in pm.columns else [])
            master = pm[master_cols].copy()
            if "Category" in s.columns:
                # Preserve the sales-side category if it exists; only fill blanks from master.
                s = s.merge(master, on="Product", how="left", suffixes=("", "_Master"))
                if "Category_Master" in s.columns:
                    s["Category"] = s["Category"].fillna(s["Category_Master"]).replace("", np.nan)
                    s["Category"] = s["Category"].fillna("Uncategorized")
                    s.drop(columns=["Category_Master"], inplace=True)
            else:
                s = s.merge(master, on="Product", how="left")
                s["Category"] = s.get("Category", "Uncategorized").fillna("Uncategorized")
        else:
            s["Current Master PTR"] = 0
            if "Category" not in s.columns:
                s["Category"] = "Uncategorized"
    except Exception:
        if "Current Master PTR" not in s.columns:
            s["Current Master PTR"] = 0
        if "Category" not in s.columns:
            s["Category"] = "Uncategorized"

    s["Current Master PTR"] = pd.to_numeric(s["Current Master PTR"], errors="coerce").fillna(0)
    # Stored PTD is authoritative. Only call the historical PTD engine when a row has no usable PTD.
    for idx in s.index:
        if float(s.at[idx, "PTD"]) == 0:
            try:
                ptd = get_ptd(s.at[idx, "Product"], s.at[idx, "Date"])
                if ptd is not None:
                    s.at[idx, "PTD"] = float(ptd)
            except Exception:
                pass
    s["PTR - PTD"] = s["PTR"] - s["PTD"]
    s["Master PTR - Sold PTR"] = s["Current Master PTR"] - s["PTR"]
    s["Master PTR - PTD"] = s["Current Master PTR"] - s["PTD"]
    s["Actual Margin %"] = np.where(s["Amount"] != 0, s["Actual Profit"] / s["Amount"] * 100, 0)
    return s


def _product_price_table(s):
    g = s.groupby("Product").agg(
        Qty=("Qty", "sum"), Sales=("Amount", "sum"),
        Avg_Sold_PTR=("PTR", "mean"), Current_Master_PTR=("Current Master PTR", "last"),
        Avg_PTD=("PTD", "mean"), Actual_Profit=("Actual Profit", "sum"),
        Leakage=("Profit Leakage", "sum")
    ).reset_index()
    g["PTR Change vs Master"] = g["Avg_Sold_PTR"] - g["Current_Master_PTR"]
    g["PTR Change %"] = np.where(g["Current_Master_PTR"] != 0, g["PTR Change vs Master"] / g["Current_Master_PTR"] * 100, 0)
    g["PTR over PTD"] = g["Avg_Sold_PTR"] - g["Avg_PTD"]
    g["PTD Change vs Master PTR"] = g["Current_Master_PTR"] - g["Avg_PTD"]
    g["Margin %"] = np.where(g["Sales"] != 0, g["Actual_Profit"] / g["Sales"] * 100, 0)
    return g.sort_values("Sales", ascending=False)


def _price_table(st, df):
    view = df.copy()
    money = [c for c in ["Sales", "Avg_Sold_PTR", "Current_Master_PTR", "Avg_PTD", "PTR Change vs Master", "PTR over PTD", "PTD Change vs Master PTR", "Actual_Profit", "Leakage"] if c in view]
    for c in money:
        view[c] = view[c].map(lambda x: f"₹ {float(x):,.2f}")
    for c in ["PTR Change %", "Margin %"]:
        if c in view: view[c] = view[c].map(lambda x: f"{float(x):,.2f}%")
    if "Qty" in view: view["Qty"] = view["Qty"].map(lambda x: f"{float(x):,.0f}")
    st.dataframe(view, use_container_width=True, hide_index=True)


def render_profit_intelligence(st, sales, load_products, get_ptd):
    st.title("💰 Profit Intelligence")
    st.caption("Profit, pricing, PTR/PTD movement and what-if simulation. Simulations never change billing data or master data.")
    if sales is None or sales.empty:
        st.info("No sales data available.")
        return
    s = _prepare(sales, load_products, get_ptd)
    if s.empty:
        st.info("No valid dated sales data available.")
        return

    tabs = st.tabs(["💰 Overview", "💵 PTR / PTD", "🎯 PTR + PTD What-If", "📈 Product Trends"])

    with tabs[0]:
        total_sales=s["Amount"].sum(); expected=s["Expected Profit"].sum(); actual=s["Actual Profit"].sum(); leakage=s["Profit Leakage"].sum()
        c=st.columns(4)
        c[0].metric("Sales",_money(total_sales,0)); c[1].metric("Expected Profit",_money(expected)); c[2].metric("Actual Profit",_money(actual)); c[3].metric("Leakage",_money(leakage))
        daily=s.groupby(s["Date"].dt.date).agg(Sales=("Amount","sum"),Expected_Profit=("Expected Profit","sum"),Actual_Profit=("Actual Profit","sum"),Leakage=("Profit Leakage","sum"))
        st.line_chart(daily[["Expected_Profit","Actual_Profit","Leakage"]],height=330)
        st.dataframe(daily.reset_index(),use_container_width=True,hide_index=True)

    with tabs[1]:
        st.subheader("PTR / PTD Intelligence")
        st.info("PTR is the selling rate on the bill. PTD is the applicable cost/deduction used for profit. Compare sold PTR, current master PTR and PTD to identify margin movement.")
        table=_product_price_table(s)
        if table.empty: st.info("No pricing data available.")
        else: _price_table(st, table)
        st.markdown("### 📉 Historical Price & Cost Movement")
        p=st.selectbox("Product",sorted(s["Product"].unique()),key="pit_price_product")
        x=s[s["Product"]==p].sort_values("Date")
        monthly=x.groupby(x["Date"].dt.to_period("M").astype(str)).agg(Avg_PTR=("PTR","mean"),Avg_PTD=("PTD","mean"),Master_PTR=("Current Master PTR","last"),Profit=("Actual Profit","sum"),Leakage=("Profit Leakage","sum"))
        st.line_chart(monthly[["Avg_PTR","Avg_PTD","Master_PTR"]],height=300)
        st.dataframe(monthly.round(2).reset_index(),use_container_width=True,hide_index=True)

    with tabs[2]:
        st.subheader("🎯 PTR + PTD What-If Simulator")
        st.caption("Change BOTH selling price (PTR) and cost/deduction (PTD) to see the effect on unit margin, total profit, leakage and margin %. No data is saved.")
        p=st.selectbox("Product",sorted(s["Product"].unique()),key="pit_whatif_product")
        x=s[s["Product"]==p].copy()
        base_ptr=float(np.average(x["PTR"],weights=x["Qty"])) if x["Qty"].sum()>0 else float(x["PTR"].mean())
        base_ptd=float(np.average(x["PTD"],weights=x["Qty"])) if x["Qty"].sum()>0 else float(x["PTD"].mean())
        master_ptr=float(x["Current Master PTR"].iloc[-1]) if not x.empty else base_ptr
        qty=float(x["Qty"].sum()); base_sales=float(x["Amount"].sum()); base_profit=float(x["Actual Profit"].sum())
        c1,c2,c3,c4=st.columns(4)
        c1.metric("Current Sold PTR",_money(base_ptr)); c2.metric("Current PTD",_money(base_ptd)); c3.metric("Master PTR",_money(master_ptr)); c4.metric("Qty",f"{qty:,.0f}")
        st.markdown("#### Set simulation values")
        a,b,c=st.columns(3)
        with a: new_ptr=st.number_input("Simulated PTR",min_value=0.0,value=round(base_ptr,2),step=0.01,key="pit_sim_ptr")
        with b: new_ptd=st.number_input("Simulated PTD",min_value=0.0,value=round(base_ptd,2),step=0.01,key="pit_sim_ptd")
        with c: qty_change=st.slider("Quantity change %",-50,100,0,5,key="pit_qty_change")
        sim_qty=qty*(1+qty_change/100); unit_margin=new_ptr-new_ptd; sim_sales=new_ptr*sim_qty; sim_profit=unit_margin*sim_qty; sim_margin=(sim_profit/sim_sales*100) if sim_sales else 0
        base_unit_margin=base_ptr-base_ptd; base_margin=(base_profit/base_sales*100) if base_sales else 0
        st.markdown("#### Impact")
        m=st.columns(6)
        m[0].metric("Unit Margin",_money(unit_margin),_money(unit_margin-base_unit_margin))
        m[1].metric("Simulated Sales",_money(sim_sales,0),_money(sim_sales-base_sales,0))
        m[2].metric("Simulated Profit",_money(sim_profit),_money(sim_profit-base_profit))
        m[3].metric("Margin",f"{sim_margin:.2f}%",f"{sim_margin-base_margin:+.2f} pp")
        m[4].metric("PTR vs Current",_money(new_ptr-base_ptr),f"{(new_ptr/base_ptr-1)*100:+.2f}%" if base_ptr else None)
        m[5].metric("PTD vs Current",_money(new_ptd-base_ptd),f"{(new_ptd/base_ptd-1)*100:+.2f}%" if base_ptd else None)
        st.info("Simulation only. It does not alter product master PTR, PTD records, bills, or reports.")
        st.success("This simulator changes only the three inputs above. No master data or bill data is saved.")

    with tabs[3]:
        p=st.selectbox("Product",sorted(s["Product"].unique()),key="pit_product")
        x=s[s["Product"]==p].groupby(s["Date"].dt.to_period("M").astype(str)).agg(Sales=("Amount","sum"),Qty=("Qty","sum"),Profit=("Actual Profit","sum"),Leakage=("Profit Leakage","sum"),Avg_PTR=("PTR","mean"),Avg_PTD=("PTD","mean"))
        st.line_chart(x[["Sales","Profit","Leakage"]],height=320); st.line_chart(x[["Avg_PTR","Avg_PTD"]],height=280); st.dataframe(x.round(2).reset_index(),use_container_width=True,hide_index=True)

