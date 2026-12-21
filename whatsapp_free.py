"""Free WhatsApp sharing and reusable message templates for G.R. Traders.

Uses WhatsApp click-to-chat links only. The user reviews and sends each message.
"""
from datetime import date
import json
from pathlib import Path
from io import BytesIO
from urllib.parse import quote
import re
import pandas as pd

BUSINESS_NAME = "G.R. Traders"


def _clean_phone(value):
    digits = re.sub(r"\D", "", str(value or ""))
    if digits.startswith("00"):
        digits = digits[2:]
    if len(digits) == 10:
        digits = "91" + digits
    if not (10 <= len(digits) <= 15):
        return ""
    return digits


def _wa_url(phone, message):
    phone = _clean_phone(phone)
    return f"https://wa.me/{phone}?text={quote(message)}" if phone else ""


def _money(value):
    try:
        return f"₹{float(value):,.2f}"
    except (TypeError, ValueError):
        return "Not available"


def _safe_sum(df, column):
    if df is None or df.empty or column not in df.columns:
        return None
    return float(pd.to_numeric(df[column], errors="coerce").fillna(0).sum())


def _date_range_frame(load_sales_range, start_date, end_date):
    df = load_sales_range(start_date, end_date)
    if df is None or df.empty:
        return pd.DataFrame()
    df = df.copy()
    df["Date"] = pd.to_datetime(df.get("Date"), errors="coerce")
    for col in ["Qty", "Amount", "Actual Profit", "Profit Leakage", "Discount"]:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def _report_workbook(df, start_date, end_date):
    if not df.empty:
        bills = df.groupby(["Bill No", "Date", "CSO"], dropna=False).agg(
            Bill_Amount=("Amount", "sum"), Total_Qty=("Qty", "sum"),
            Actual_Profit=("Actual Profit", "sum"), Profit_Leakage=("Profit Leakage", "sum"),
        ).reset_index()
        cso = df.groupby("CSO", dropna=False).agg(
            Sales=("Amount", "sum"), Qty=("Qty", "sum"), Bills=("Bill No", "nunique"),
            Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum"),
        ).reset_index().sort_values("Sales", ascending=False)
        product = df.groupby("Product", dropna=False).agg(
            Sales=("Amount", "sum"), Qty=("Qty", "sum"),
            Profit=("Actual Profit", "sum"), Leakage=("Profit Leakage", "sum"),
        ).reset_index().sort_values("Sales", ascending=False)
    else:
        bills = pd.DataFrame(columns=["Bill No", "Date", "CSO", "Bill_Amount", "Total_Qty", "Actual_Profit", "Profit_Leakage"])
        cso = pd.DataFrame(columns=["CSO", "Sales", "Qty", "Bills", "Profit", "Leakage"])
        product = pd.DataFrame(columns=["Product", "Sales", "Qty", "Profit", "Leakage"])
    summary = pd.DataFrame([{
        "From": str(start_date), "To": str(end_date),
        "Sales": _safe_sum(df, "Amount") or 0, "Quantity": _safe_sum(df, "Qty") or 0,
        "Bills": int(df["Bill No"].nunique()) if not df.empty and "Bill No" in df else 0,
        "Actual Profit": _safe_sum(df, "Actual Profit") or 0,
        "Profit Leakage": _safe_sum(df, "Profit Leakage") or 0,
    }])
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        cso.to_excel(writer, sheet_name="CSO Summary", index=False)
        product.to_excel(writer, sheet_name="Product Summary", index=False)
        bills.to_excel(writer, sheet_name="Bill Details", index=False)
        if not df.empty:
            df.to_excel(writer, sheet_name="Sale Lines", index=False)
    out.seek(0)
    return out.getvalue()


def _default_templates():
    return [
        {"name": "CSO Balance Reminder", "body": (
            "Namaste {name},\n\nYour account balance with G.R. Traders is {balance}.\n\n"
            "Kindly review and clear the outstanding amount.\n\nThank you,\nG.R. Traders")},
        {"name": "Daily CSO Performance", "body": (
            "Namaste {name},\n\nYour performance for {date}:\n"
            "Today's Sales: {today_sale}\nToday's Actual Profit: {today_profit} ({today_profit_margin})\n"
            "Quantity: {today_quantity}\nBills: {today_bills}\nCollections: {today_collection}\n"
            "Outstanding: {balance}\n\nRegards,\n{business_name}")},
        {"name": "Business Daily Summary", "body": (
            "{business_name} — Daily Summary\nDate: {date}\n\n"
            "Sales: {business_today_sale}\nActual Profit: {business_today_profit}\n"
            "Quantity: {business_today_quantity}\nBills: {business_today_bills}\n"
            "Collections: {business_today_collection}\n\nRegards")},
    ]


def _load_templates(data_dir):
    path = Path(data_dir) / "WhatsAppTemplates.json"
    try:
        if path.exists():
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return [{"name": str(x["name"]).strip(), "body": x["body"]}
                        for x in data if isinstance(x, dict) and str(x.get("name", "")).strip() and isinstance(x.get("body"), str)]
    except Exception:
        pass
    return _default_templates()


def _save_templates(data_dir, templates):
    path = Path(data_dir) / "WhatsAppTemplates.json"
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(templates, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def _placeholder_definitions():
    defs = [
        ("Contact", "{name}", "Selected CSO's name", "Amit"),
        ("Contact", "{mobile}", "WhatsApp number used for this message", "9876543210"),
        ("Contact", "{date}", "Today's date", date.today().strftime("%d-%b-%Y")),
        ("Contact", "{business_name}", "Business name", BUSINESS_NAME),
        ("CSO — Daily", "{balance}", "Selected CSO's latest recorded ledger balance", "₹25,000.00"),
        ("CSO — Daily", "{today_outstanding}", "Alias for the selected CSO's latest recorded outstanding balance", "₹25,000.00"),
        ("CSO — Daily", "{today_sale}", "Selected CSO's sales for today", "₹45,000.00"),
        ("CSO — Daily", "{today_profit}", "Selected CSO's actual profit for today (saved Actual Profit column)", "₹3,500.00"),
        ("CSO — Daily", "{today_profit_margin}", "Selected CSO's actual profit divided by sales, as a percentage", "7.78%"),
        ("CSO — Daily", "{today_quantity}", "Selected CSO's total quantity sold today", "120"),
        ("CSO — Daily", "{today_bills}", "Selected CSO's distinct bills today", "28"),
        ("CSO — Daily", "{today_discount}", "Selected CSO's discount total today", "₹1,250.00"),
        ("CSO — Daily", "{today_profit_leakage}", "Selected CSO's profit leakage today", "₹500.00"),
        ("CSO — Daily", "{today_collection}", "Selected CSO's ledger collections recorded today", "₹20,000.00"),
        ("CSO — Monthly", "{month_sale}", "Selected CSO's sales from the first of this month through today", "₹8,50,000.00"),
        ("CSO — Monthly", "{month_profit}", "Selected CSO's actual profit this month", "₹62,000.00"),
        ("CSO — Monthly", "{month_profit_margin}", "Selected CSO's actual profit divided by sales this month", "7.29%"),
        ("CSO — Monthly", "{month_quantity}", "Selected CSO's quantity sold this month", "2,450"),
        ("CSO — Monthly", "{month_bills}", "Selected CSO's distinct bills this month", "510"),
        ("CSO — Monthly", "{month_discount}", "Selected CSO's discount total this month", "₹18,000.00"),
        ("CSO — Monthly", "{month_profit_leakage}", "Selected CSO's profit leakage this month", "₹4,500.00"),
        ("CSO — Monthly", "{month_collection}", "Selected CSO's ledger collections this month", "₹4,20,000.00"),
        ("Business — Daily", "{business_balance}", "Sum of latest recorded balances for all CSOs", "₹4,75,000.00"),
        ("Business — Daily", "{business_today_sale}", "Entire G.R. Traders' sales today", "₹2,10,000.00"),
        ("Business — Daily", "{business_today_profit}", "Entire business' actual profit today", "₹16,500.00"),
        ("Business — Daily", "{business_today_profit_margin}", "Entire business' actual profit divided by sales today", "7.86%"),
        ("Business — Daily", "{business_today_quantity}", "Entire business' quantity sold today", "620"),
        ("Business — Daily", "{business_today_bills}", "Entire business' distinct bills today", "132"),
        ("Business — Daily", "{business_today_discount}", "Entire business' discount total today", "₹5,500.00"),
        ("Business — Daily", "{business_today_profit_leakage}", "Entire business' profit leakage today", "₹2,100.00"),
        ("Business — Daily", "{business_today_collection}", "Entire business' ledger collections recorded today", "₹1,40,000.00"),
        ("Business — Monthly", "{business_month_sale}", "Entire business' sales this month", "₹42,00,000.00"),
        ("Business — Monthly", "{business_month_profit}", "Entire business' actual profit this month", "₹3,15,000.00"),
        ("Business — Monthly", "{business_month_profit_margin}", "Entire business' actual profit divided by sales this month", "7.50%"),
        ("Business — Monthly", "{business_month_quantity}", "Entire business' quantity sold this month", "12,400"),
        ("Business — Monthly", "{business_month_bills}", "Entire business' distinct bills this month", "2,750"),
        ("Business — Monthly", "{business_month_discount}", "Entire business' discount total this month", "₹55,000.00"),
        ("Business — Monthly", "{business_month_profit_leakage}", "Entire business' profit leakage this month", "₹21,000.00"),
        ("Business — Monthly", "{business_month_collection}", "Entire business' ledger collections this month", "₹28,00,000.00"),
    ]
    return [{"category": c, "token": t, "description": d, "example": e} for c, t, d, e in defs]


def _insert_placeholder_controls(st, key_prefix, target_key):
    """Render category/token selector before its target text area, so insertion is safe."""
    defs = _placeholder_definitions()
    categories = list(dict.fromkeys(x["category"] for x in defs))
    with st.expander("📚 Placeholder Library — meanings, examples and insert", expanded=False):
        category = st.selectbox("Category", categories, key=f"{key_prefix}_category")
        subset = [x for x in defs if x["category"] == category]
        options = [x["token"] for x in subset]
        token = st.selectbox("Choose placeholder", options, key=f"{key_prefix}_token")
        item = next(x for x in subset if x["token"] == token)
        st.caption(item["description"])
        st.code(item["token"], language=None)
        st.caption(f"Example value: {item['example']}")
        st.caption("Use the copy icon on the code snippet, or click Insert to add it to the message editor.")
        if st.button("Insert placeholder into message", key=f"{key_prefix}_insert", use_container_width=True):
            current = str(st.session_state.get(target_key, ""))
            if item["token"] not in current:
                st.session_state[target_key] = current + ("" if not current or current.endswith((" ", "\n")) else " ") + item["token"]
            st.session_state[f"{key_prefix}_insert_notice"] = f"Inserted {item['token']}"
        notice = st.session_state.pop(f"{key_prefix}_insert_notice", None)
        if notice:
            st.success(notice)
        st.dataframe(pd.DataFrame([{"Placeholder": x["token"], "Meaning": x["description"], "Example": x["example"]} for x in subset]),
                     hide_index=True, use_container_width=True)


def _render_template(body, values):
    class SafeValues(dict):
        def __missing__(self, key):
            return "Not available"
    try:
        return body.format_map(SafeValues(values))
    except Exception:
        # Malformed braces should never crash the WhatsApp page.
        return re.sub(r"\{([^{}]+)\}", lambda m: str(values.get(m.group(1), "Not available")), body)


def _count_bills(df):
    return int(df["Bill No"].nunique()) if not df.empty and "Bill No" in df.columns else 0


def _sales_metrics(df):
    return {
        "sale": _safe_sum(df, "Amount"), "profit": _safe_sum(df, "Actual Profit"),
        "quantity": _safe_sum(df, "Qty"), "bills": _count_bills(df),
        "discount": _safe_sum(df, "Discount"), "leakage": _safe_sum(df, "Profit Leakage"),
    }


def _build_placeholder_values(selected, mobile, balance, today_sales, month_sales, ledger, today):
    values = {"name": selected or "", "mobile": mobile or "", "balance": _money(balance),
              "date": today.strftime("%d-%b-%Y"), "business_name": BUSINESS_NAME}
    today_all = _sales_metrics(today_sales)
    month_all = _sales_metrics(month_sales)
    today_cso = today_sales[today_sales["CSO"].astype(str).str.strip() == str(selected).strip()].copy() if not today_sales.empty and "CSO" in today_sales else pd.DataFrame()
    month_cso = month_sales[month_sales["CSO"].astype(str).str.strip() == str(selected).strip()].copy() if not month_sales.empty and "CSO" in month_sales else pd.DataFrame()
    cso_today = _sales_metrics(today_cso)
    cso_month = _sales_metrics(month_cso)

    def metric_money(v): return _money(v) if v is not None else "Not available"
    def metric_num(v): return f"{v:,.0f}" if v is not None else "Not available"

    values.update({
        "today_sale": metric_money(cso_today["sale"]), "today_profit": metric_money(cso_today["profit"]),
        "today_quantity": metric_num(cso_today["quantity"]), "today_bills": str(cso_today["bills"]),
        "month_sale": metric_money(cso_month["sale"]), "month_profit": metric_money(cso_month["profit"]),
        "month_quantity": metric_num(cso_month["quantity"]), "month_bills": str(cso_month["bills"]),
        "business_today_sale": metric_money(today_all["sale"]), "business_today_profit": metric_money(today_all["profit"]),
        "business_today_quantity": metric_num(today_all["quantity"]), "business_today_bills": str(today_all["bills"]),
        "business_month_sale": metric_money(month_all["sale"]), "business_month_profit": metric_money(month_all["profit"]),
        "business_month_quantity": metric_num(month_all["quantity"]), "business_month_bills": str(month_all["bills"]),
    })

    def margin(profit, sale):
        if profit is None or sale is None:
            return "Not available"
        return f"{(profit / sale * 100):.2f}%" if sale else "0.00%"

    for prefix, metric in [("today", cso_today), ("month", cso_month),
                           ("business_today", today_all), ("business_month", month_all)]:
        values[f"{prefix}_discount"] = metric_money(metric["discount"])
        values[f"{prefix}_profit_leakage"] = metric_money(metric["leakage"])
        values[f"{prefix}_profit_margin"] = margin(metric["profit"], metric["sale"])
    values["today_outstanding"] = values["balance"]

    def collection_for(frame, cso_name=None):
        if ledger is None or ledger.empty or "Date" not in ledger.columns or "Total Received" not in ledger.columns:
            return None
        work = ledger.copy()
        work["Date"] = pd.to_datetime(work["Date"], errors="coerce").dt.date
        work = work[work["Date"] == today]
        if cso_name is not None and "CSO" in work.columns:
            work = work[work["CSO"].astype(str).str.strip() == str(cso_name).strip()]
        return 0.0 if work.empty else _safe_sum(work, "Total Received")

    def month_collection(cso_name=None):
        if ledger is None or ledger.empty or "Date" not in ledger.columns or "Total Received" not in ledger.columns:
            return None
        work = ledger.copy()
        work["Date"] = pd.to_datetime(work["Date"], errors="coerce").dt.date
        work = work[(work["Date"] >= today.replace(day=1)) & (work["Date"] <= today)]
        if cso_name is not None and "CSO" in work.columns:
            work = work[work["CSO"].astype(str).str.strip() == str(cso_name).strip()]
        return 0.0 if work.empty else _safe_sum(work, "Total Received")

    if ledger is not None and not ledger.empty and {"CSO", "New Balance"}.issubset(ledger.columns):
        bal_frame = ledger.copy()
        sort_col = "Created At" if "Created At" in bal_frame.columns else "Date"
        bal_frame[sort_col] = pd.to_datetime(bal_frame[sort_col], errors="coerce")
        bal_frame["New Balance"] = pd.to_numeric(bal_frame["New Balance"], errors="coerce")
        bal_frame = bal_frame.sort_values(sort_col, na_position="first").dropna(subset=["New Balance"])
        latest_balances = bal_frame.groupby("CSO", dropna=False).tail(1)
        values["business_balance"] = _money(latest_balances["New Balance"].sum()) if not latest_balances.empty else "Not available"
    else:
        values["business_balance"] = "Not available"
    values["today_collection"] = metric_money(collection_for(today_sales, selected))
    values["month_collection"] = metric_money(month_collection(selected))
    values["business_today_collection"] = metric_money(collection_for(today_sales))
    values["business_month_collection"] = metric_money(month_collection())
    return values


def render_whatsapp_sharing(st, load_sales_range, load_ledger, load_cso, data_dir):
    st.title("🟢 WhatsApp Sharing — Free")
    st.caption("Uses WhatsApp click-to-chat. No API, no Business account and no message charge. Review and press Send in WhatsApp.")
    templates = _load_templates(data_dir)
    tab_balance, tab_report, tab_group, tab_manager = st.tabs(["💬 CSO / Business Message", "📊 Share Complete Report", "👥 Share in a Group", "📝 Template Manager"])

    with tab_balance:
        st.subheader("Prepare a personalized CSO or business message")
        cso_df = load_cso(active_only=False)
        if cso_df is None or cso_df.empty:
            st.warning("No CSO master records found. Add CSO names and mobile numbers in Master Control first.")
        else:
            cso_df = cso_df.copy()
            cso_df["CSO Name"] = cso_df["CSO Name"].fillna("").astype(str)
            cso_df = cso_df[cso_df["CSO Name"].str.strip() != ""]
            names = cso_df["CSO Name"].drop_duplicates().tolist()
            if names:
                def sync_cso_mobile():
                    chosen = st.session_state.get("wa_cso_select", "")
                    match = cso_df[cso_df["CSO Name"] == str(chosen)]
                    st.session_state["wa_cso_mobile"] = str(match.iloc[0].get("Mobile", "") or "") if not match.empty else ""
                    st.session_state["wa_cso_synced_name"] = chosen

                if st.session_state.get("wa_cso_select") not in names:
                    st.session_state["wa_cso_select"] = names[0]
                    first = cso_df[cso_df["CSO Name"] == names[0]].iloc[0]
                    st.session_state["wa_cso_mobile"] = str(first.get("Mobile", "") or "")
                    st.session_state["wa_cso_synced_name"] = names[0]
                selected = st.selectbox("Select CSO (for CSO placeholders)", names, key="wa_cso_select", on_change=sync_cso_mobile)
                rec = cso_df[cso_df["CSO Name"] == selected].iloc[0]
                if st.session_state.get("wa_cso_synced_name") != selected:
                    st.session_state["wa_cso_mobile"] = str(rec.get("Mobile", "") or "")
                    st.session_state["wa_cso_synced_name"] = selected
                mobile = st.text_input("WhatsApp mobile number (editable for this message)", key="wa_cso_mobile")
                today = date.today()
                today_sales = _date_range_frame(load_sales_range, today, today)
                month_sales = _date_range_frame(load_sales_range, today.replace(day=1), today)
                ledger = load_ledger()
                balance = None
                if ledger is not None and not ledger.empty and "CSO" in ledger.columns:
                    own = ledger[ledger["CSO"].astype(str).str.strip() == selected].copy()
                    if not own.empty and "New Balance" in own.columns:
                        sort_col = "Created At" if "Created At" in own.columns else "Date"
                        own[sort_col] = pd.to_datetime(own[sort_col], errors="coerce")
                        own = own.sort_values(sort_col, na_position="first")
                        last_balance = pd.to_numeric(own.iloc[-1]["New Balance"], errors="coerce")
                        balance = None if pd.isna(last_balance) else float(last_balance)
                st.metric("Current recorded CSO outstanding", _money(balance))
                values = _build_placeholder_values(selected, mobile, balance, today_sales, month_sales, ledger, today)

                template_names = [t["name"] for t in templates]
                if template_names:
                    chosen_template = st.selectbox("Load saved template", template_names, key="wa_template_choice")
                    if st.button("Apply selected template", key="wa_apply_template"):
                        match = next((t for t in templates if t["name"] == chosen_template), None)
                        if match:
                            st.session_state["wa_balance_template"] = match["body"]
                            st.rerun()
                if "wa_balance_template" not in st.session_state:
                    st.session_state["wa_balance_template"] = templates[0]["body"] if templates else _default_templates()[0]["body"]
                _insert_placeholder_controls(st, "wa_compose_lib", "wa_balance_template")
                template_body = st.text_area("Message template (edit before sending)", key="wa_balance_template", height=190)
                message = _render_template(template_body, values)
                with st.expander("👁️ Live message preview", expanded=True):
                    st.text(message)
                url = _wa_url(mobile, message)
                if url:
                    st.link_button("Open WhatsApp with message", url, type="primary", use_container_width=True)
                else:
                    st.warning("Enter a valid mobile number including country code.")
                st.caption("CSO placeholders use the selected CSO. Business placeholders aggregate all CSOs. Actual Profit is read from the saved Actual Profit field in monthly sales files (PTR minus PTD, after the app's existing profit/leakage calculation). Missing source data is shown as 'Not available'.")

    with tab_report:
        st.subheader("Generate and share a complete sales report")
        today = date.today()
        c1, c2 = st.columns(2)
        start = c1.date_input("From date", today.replace(day=1), key="wa_report_from")
        end = c2.date_input("To date", today, key="wa_report_to")
        if start > end:
            st.error("From date cannot be after To date.")
        else:
            df = _date_range_frame(load_sales_range, start, end)
            sales = _safe_sum(df, "Amount") or 0
            qty = _safe_sum(df, "Qty") or 0
            bills = _count_bills(df)
            profit = _safe_sum(df, "Actual Profit") or 0
            leakage = _safe_sum(df, "Profit Leakage") or 0
            st.write(f"**Period:** {start:%d-%b-%Y} to {end:%d-%b-%Y}")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Sales", _money(sales)); m2.metric("Bills", f"{bills:,}")
            m3.metric("Quantity", f"{qty:,.0f}"); m4.metric("Actual Profit", _money(profit))
            st.metric("Profit Leakage", _money(leakage))
            report_text = ("*G.R. TRADERS — SALES REPORT*\n" f"Period: {start:%d-%b-%Y} to {end:%d-%b-%Y}\n\n"
                f"Sales: {_money(sales)}\nBills: {bills:,}\nQuantity: {qty:,.0f}\n"
                f"Actual Profit: {_money(profit)}\nProfit Leakage: {_money(leakage)}\n\nDetailed Excel report is attached separately.")
            st.text_area("WhatsApp report message", value=report_text, height=180, key="wa_report_text")
            recipient = st.text_input("Send report summary to number", key="wa_report_recipient", placeholder="e.g. 9876543210")
            report_bytes = _report_workbook(df, start, end)
            st.download_button("⬇️ Download complete Excel report", data=report_bytes,
                file_name=f"GR_Traders_Report_{start:%Y%m%d}_{end:%Y%m%d}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            report_url = _wa_url(recipient, st.session_state.get("wa_report_text", report_text))
            if report_url:
                st.link_button("Open WhatsApp to send report summary", report_url, type="primary", use_container_width=True)
            elif recipient:
                st.warning("Enter a valid mobile number including country code.")
            st.info("To send the complete Excel report: download it, open WhatsApp, attach the downloaded file, and press Send. Personal WhatsApp click-to-chat cannot attach files automatically.")

    with tab_group:
        st.subheader("Share report in an existing WhatsApp group")
        st.write("WhatsApp's standard click-to-chat link cannot reliably target an existing group. Generate and download the report, open your group, paste the summary, attach the file and send it manually.")
        st.info("Group sending remains manual. This avoids unofficial WhatsApp automation and protects your personal number from account restrictions.")

    with tab_manager:
        st.subheader("Template Manager")
        st.caption("Templates are saved in WhatsAppTemplates.json in your configured billing data folder, separate from sales and ledger workbooks.")
        if templates:
            names = [t["name"] for t in templates]
            pending = st.session_state.pop("wa_manage_next_selection", None)
            if pending in names:
                st.session_state["wa_manage_template_select"] = pending
                item = next(t for t in templates if t["name"] == pending)
                st.session_state["wa_manage_name"] = item["name"]
                st.session_state["wa_manage_body"] = item["body"]
            elif st.session_state.get("wa_manage_template_select") not in names:
                st.session_state["wa_manage_template_select"] = names[0]
                st.session_state["wa_manage_name"] = templates[0]["name"]
                st.session_state["wa_manage_body"] = templates[0]["body"]
            def sync_managed_template():
                chosen = st.session_state.get("wa_manage_template_select", names[0])
                item = next((t for t in templates if t["name"] == chosen), templates[0])
                st.session_state["wa_manage_name"] = item["name"]
                st.session_state["wa_manage_body"] = item["body"]
            manage_name = st.selectbox("Select template to edit", names, key="wa_manage_template_select", on_change=sync_managed_template)
            edit_name = st.text_input("Template name", key="wa_manage_name")
            _insert_placeholder_controls(st, "wa_manager_lib", "wa_manage_body")
            edit_body = st.text_area("Template message", height=200, key="wa_manage_body")
            b1, b2 = st.columns(2)
            if b1.button("Update template", type="primary", use_container_width=True):
                if not edit_name.strip() or not edit_body.strip():
                    st.error("Template name and message cannot be empty.")
                elif any(t["name"].casefold() == edit_name.strip().casefold() and t["name"] != manage_name for t in templates):
                    st.error("A template with this name already exists.")
                else:
                    updated = [{"name": edit_name.strip(), "body": edit_body} if t["name"] == manage_name else t for t in templates]
                    _save_templates(data_dir, updated)
                    st.session_state["wa_manage_next_selection"] = edit_name.strip()
                    st.success("Template updated.")
                    st.rerun()
            if b2.button("Delete template", use_container_width=True):
                remaining = [t for t in templates if t["name"] != manage_name]
                _save_templates(data_dir, remaining)
                st.session_state["wa_manage_next_selection"] = remaining[0]["name"] if remaining else None
                st.success("Template deleted.")
                st.rerun()
        else:
            st.info("No saved templates yet. Create your first template below.")
        st.divider()
        st.markdown("**Create a new template**")
        new_name = st.text_input("New template name", key="wa_new_template_name")
        _insert_placeholder_controls(st, "wa_new_lib", "wa_new_template_body")
        new_body = st.text_area("New template message", height=170, key="wa_new_template_body")
        if st.button("Save new template", key="wa_save_new_template", use_container_width=True):
            if not new_name.strip() or not new_body.strip():
                st.error("Enter both a template name and message.")
            elif any(t["name"].casefold() == new_name.strip().casefold() for t in templates):
                st.error("A template with this name already exists.")
            else:
                _save_templates(data_dir, templates + [{"name": new_name.strip(), "body": new_body}])
                st.session_state["wa_manage_next_selection"] = new_name.strip()
                st.success("New template saved.")
                st.rerun()
