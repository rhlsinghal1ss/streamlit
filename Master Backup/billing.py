import streamlit as st
import pandas as pd
import os
import zipfile
import base64
import tempfile
import webbrowser

from datetime import datetime, date, timedelta
from openpyxl import Workbook, load_workbook

# ==========================================================
# PAGE CONFIG
# ==========================================================
st.set_page_config(
    page_title="G.R. TRADERS",
    page_icon="💰",
    layout="wide"
)

# ==========================================================
# PATHS
# ==========================================================
BASE_DIR = r"D:\CAMPA\Billing"

MASTER_FILE = os.path.join(BASE_DIR, "Master.xlsx")
SALES_FILE = os.path.join(BASE_DIR, "SalesData.xlsx")
LEDGER_FILE = os.path.join(BASE_DIR, "Ledger.xlsx")
BACKUP_DIR = os.path.join(BASE_DIR, "Backup")

os.makedirs(BASE_DIR, exist_ok=True)
os.makedirs(BACKUP_DIR, exist_ok=True)

# ==========================================================
# INITIALIZE FILES
# ==========================================================
def initialize_files():

    # ---------------- MASTER ----------------
    if not os.path.exists(MASTER_FILE):

        wb = Workbook()

        # PRODUCTS
        ws = wb.active
        ws.title = "Products"

        ws.append([
            "Product",
            "PTR",
            "Category",
            "Active"
        ])

        # CSO
        ws2 = wb.create_sheet("CSO")

        ws2.append([
            "CSO Name",
            "Mobile",
            "Area",
            "Active"
        ])

        # SETTINGS
        ws3 = wb.create_sheet("Settings")

        ws3.append(["Key", "Value"])

        ws3.append([
            "Company Name",
            "G.R. TRADERS"
        ])

        ws3.append([
            "Bill Prefix",
            "GR"
        ])

        ws3.append([
            "Footer Text",
            "Thank You...!!!!"
        ])

        # ==================================================
        # PTD HISTORY
        # ==================================================
        ws4 = wb.create_sheet("PTD_History")

        ws4.append([
            "Product",
            "PTD",
            "Effective From",
            "Effective To",
            "Active",
            "Created At"
        ])

        wb.save(MASTER_FILE)

    # ---------------- SALES ----------------
    if not os.path.exists(SALES_FILE):

        wb = Workbook()

        ws = wb.active
        ws.title = "Sales"

        ws.append([

            "Bill No",

            "Date",

            "CSO",

            "Product",

            "Qty",

            "PTR",

            "Master PTR",

            "PTD",

            "Amount",

            "Expected Profit",

            "Actual Profit",

            "Profit Leakage",

            "Discount",

            "Discount Comment",

            "Created At"
        ])

        wb.save(SALES_FILE)

    # ---------------- LEDGER ----------------
    if not os.path.exists(LEDGER_FILE):

        wb = Workbook()

        ws = wb.active
        ws.title = "Ledger"

        ws.append([

            "Date",

            "CSO",

            "Previous Balance",

            "Today Sale",

            "Discount",

            "Outstanding",

            "Cash Received",

            "UPI Received",

            "Total Received",

            "New Balance",

            "Remarks",

            "Created At"
        ])

        wb.save(LEDGER_FILE)

initialize_files()

# ==========================================================
# SCHEMA FIX
# ==========================================================
def ensure_master_schema():

    wb = load_workbook(MASTER_FILE)

    # ======================================================
    # PRODUCTS
    # ======================================================
    ws = wb["Products"]

    headers = [c.value for c in ws[1]]

    required_cols = [
        "Product",
        "PTR",
        "Category",
        "Active"
    ]

    for col in required_cols:

        if col not in headers:

            ws.cell(
                row=1,
                column=len(headers)+1,
                value=col
            )

            headers.append(col)

    # ======================================================
    # CSO
    # ======================================================
    ws = wb["CSO"]

    headers = [c.value for c in ws[1]]

    required_cols = [
        "CSO Name",
        "Mobile",
        "Area",
        "Active"
    ]

    for col in required_cols:

        if col not in headers:

            ws.cell(
                row=1,
                column=len(headers)+1,
                value=col
            )

            headers.append(col)

    # ======================================================
    # SETTINGS
    # ======================================================
    if "Settings" not in wb.sheetnames:

        ws = wb.create_sheet("Settings")

        ws.append(["Key", "Value"])

        ws.append([
            "Company Name",
            "G.R. TRADERS"
        ])

        ws.append([
            "Bill Prefix",
            "GR"
        ])

        ws.append([
            "Footer Text",
            "Thank You...!!!!"
        ])

    # ======================================================
    # PTD HISTORY
    # ======================================================
    if "PTD_History" not in wb.sheetnames:

        ws = wb.create_sheet("PTD_History")

        ws.append([

            "Product",

            "PTD",

            "Effective From",

            "Effective To",

            "Active",

            "Created At"
        ])

    else:

        ws = wb["PTD_History"]

        headers = [c.value for c in ws[1]]

        required_cols = [

            "Product",

            "PTD",

            "Effective From",

            "Effective To",

            "Active",

            "Created At"
        ]

        for col in required_cols:

            if col not in headers:

                ws.cell(
                    row=1,
                    column=len(headers)+1,
                    value=col
                )

                headers.append(col)

    wb.save(MASTER_FILE)

# ==========================================================
# BOOLEAN NORMALIZER
# ==========================================================
def normalize_active(series):

    return (
        series.replace({
            True: True,
            False: False,
            "TRUE": True,
            "FALSE": False,
            "Yes": True,
            "No": False,
            1: True,
            0: False,
            "": True
        })
        .fillna(True)
        .astype(bool)
    )

# ==========================================================
# LOAD FUNCTIONS
# ==========================================================
@st.cache_data(ttl=5)
def load_products(active_only=True):

    df = pd.read_excel(
        MASTER_FILE,
        sheet_name="Products"
    ).fillna("")

    if "Active" not in df.columns:
        df["Active"] = True

    df["Active"] = normalize_active(
        df["Active"]
    )

    if active_only:
        df = df[df["Active"] == True]

    return df.reset_index(drop=True)

@st.cache_data(ttl=5)
def load_cso(active_only=True):

    df = pd.read_excel(
        MASTER_FILE,
        sheet_name="CSO"
    ).fillna("")

    if "Active" not in df.columns:
        df["Active"] = True

    df["Active"] = normalize_active(
        df["Active"]
    )

    if active_only:
        df = df[df["Active"] == True]

    return df.reset_index(drop=True)

@st.cache_data(ttl=5)
def load_settings():

    return pd.read_excel(
        MASTER_FILE,
        sheet_name="Settings"
    ).fillna("")

# ==========================================================
# LOAD PTD HISTORY
# ==========================================================
@st.cache_data(ttl=5)
def load_ptd_history():

    try:

        df = pd.read_excel(
            MASTER_FILE,
            sheet_name="PTD_History"
        ).fillna("")

        if "Active" not in df.columns:
            df["Active"] = True

        df["Active"] = normalize_active(
            df["Active"]
        )

        return df.reset_index(drop=True)

    except:

        return pd.DataFrame(columns=[

            "Product",

            "PTD",

            "Effective From",

            "Effective To",

            "Active",

            "Created At"
        ])

# ==========================================================
# LOAD SALES
# ==========================================================
def load_sales():

    cols = [

        "Bill No",

        "Date",

        "CSO",

        "Product",

        "Qty",

        "PTR",

        "Master PTR",

        "PTD",

        "Amount",

        "Expected Profit",

        "Actual Profit",

        "Profit Leakage",

        "Discount",

        "Discount Comment",

        "Created At"
    ]

    if not os.path.exists(SALES_FILE):

        return pd.DataFrame(columns=cols)

    try:

        df = pd.read_excel(SALES_FILE)

    except:

        return pd.DataFrame(columns=cols)

    for c in cols:

        if c not in df.columns:

            if c in [

                "Qty",

                "PTR",

                "Master PTR",

                "PTD",

                "Amount",

                "Expected Profit",

                "Actual Profit",

                "Profit Leakage",

                "Discount"
            ]:

                df[c] = 0

            else:

                df[c] = ""

    if not df.empty:

        df["Date"] = pd.to_datetime(
            df["Date"],
            errors="coerce"
        )

    numeric_cols = [

        "Qty",

        "PTR",

        "Master PTR",

        "PTD",

        "Amount",

        "Expected Profit",

        "Actual Profit",

        "Profit Leakage",

        "Discount"
    ]

    for c in numeric_cols:

        df[c] = pd.to_numeric(
            df[c],
            errors="coerce"
        ).fillna(0)

    return df

# ==========================================================
# LOAD LEDGER
# ==========================================================
def load_ledger():

    if not os.path.exists(LEDGER_FILE):
        return pd.DataFrame()

    try:

        df = pd.read_excel(LEDGER_FILE)

        if not df.empty:

            df["Date"] = pd.to_datetime(
                df["Date"],
                errors="coerce"
            )

        return df

    except:

        return pd.DataFrame()

# ==========================================================
# SETTINGS FETCH
# ==========================================================
def get_setting(key, default=""):

    df = load_settings()

    row = df[df["Key"] == key]

    if row.empty:
        return default

    return str(row["Value"].iloc[0])

# ==========================================================
# GET PTD FOR DATE
# ==========================================================
def get_ptd(product, bill_date):

    ptd_df = load_ptd_history()

    if ptd_df.empty:
        return 0

    df = ptd_df[
        ptd_df["Product"].astype(str).str.strip()
        ==
        str(product).strip()
    ].copy()

    if df.empty:
        return 0

    df["Effective From"] = pd.to_datetime(
        df["Effective From"],
        errors="coerce"
    )

    df["Effective To"] = pd.to_datetime(
        df["Effective To"],
        errors="coerce"
    )

    bill_date = pd.to_datetime(bill_date)

    valid_df = df[

        (df["Effective From"] <= bill_date)

        &

        (
            (df["Effective To"].isna())
            |
            (df["Effective To"] == "")
            |
            (df["Effective To"] >= bill_date)
        )
    ]

    if valid_df.empty:
        return 0

    valid_df = valid_df.sort_values(
        "Effective From",
        ascending=False
    )

    try:
        return float(valid_df.iloc[0]["PTD"])

    except:
        return 0

# ==========================================================
# SAVE FUNCTIONS
# ==========================================================
def overwrite_sales(df):

    with pd.ExcelWriter(
        SALES_FILE,
        engine="openpyxl",
        mode="w"
    ) as writer:

        df.to_excel(
            writer,
            sheet_name="Sales",
            index=False
        )

def append_sales(rows):

    cols = [

        "Bill No",

        "Date",

        "CSO",

        "Product",

        "Qty",

        "PTR",

        "Master PTR",

        "PTD",

        "Amount",

        "Expected Profit",

        "Actual Profit",

        "Profit Leakage",

        "Discount",

        "Discount Comment",

        "Created At"
    ]

    if os.path.exists(SALES_FILE):

        try:

            df = pd.read_excel(SALES_FILE)

            for c in cols:

                if c not in df.columns:
                    df[c] = ""

            df = df[cols]

        except:

            df = pd.DataFrame(columns=cols)

    else:

        df = pd.DataFrame(columns=cols)

    new_df = pd.DataFrame(
        rows,
        columns=cols
    )

    final_df = pd.concat(
        [df, new_df],
        ignore_index=True
    )

    final_df.to_excel(
        SALES_FILE,
        index=False
    )
# ==========================================================
# APPEND LEDGER
# ==========================================================
def append_ledger(row):

    cols = [

        "Date",

        "CSO",

        "Previous Balance",

        "Today Sale",

        "Discount",

        "Outstanding",

        "Cash Received",

        "UPI Received",

        "Total Received",

        "New Balance",

        "Remarks",

        "Created At"
    ]

    if os.path.exists(LEDGER_FILE):

        try:

            df = pd.read_excel(LEDGER_FILE)

            for c in cols:

                if c not in df.columns:
                    df[c] = ""

            df = df[cols]

        except:

            df = pd.DataFrame(columns=cols)

    else:

        df = pd.DataFrame(columns=cols)

    new_df = pd.DataFrame(
        [row],
        columns=cols
    )

    final_df = pd.concat(
        [df, new_df],
        ignore_index=True
    )

    final_df.to_excel(
        LEDGER_FILE,
        index=False
    )

# ==========================================================
# BACKUP
# ==========================================================
def create_backup():

    now = datetime.now().strftime("%d%m%Y_%H%M%S")

    file = os.path.join(
        BACKUP_DIR,
        f"Backup_{now}.zip"
    )

    with zipfile.ZipFile(file, "w") as zipf:

        zipf.write(
            MASTER_FILE,
            "Master.xlsx"
        )

        zipf.write(
            SALES_FILE,
            "SalesData.xlsx"
        )

        zipf.write(
            LEDGER_FILE,
            "Ledger.xlsx"
        )

    return file

# ==========================================================
# BILL NUMBER
# ==========================================================
def generate_bill_no():

    prefix = get_setting(
        "Bill Prefix",
        "GR"
    )

    if not os.path.exists(SALES_FILE):

        seq = 1

    else:

        df = load_sales()

        if df.empty:

            seq = 1

        else:

            nums = []

            for b in df["Bill No"].dropna().astype(str):

                try:

                    nums.append(
                        int(
                            b.split("-")[-1]
                        )
                    )

                except:
                    pass

            seq = (
                max(nums) + 1
                if nums else 1
            )

    return f"{prefix}-{str(seq).zfill(5)}"

# ==========================================================
# DELETE BILL
# ==========================================================
def delete_bill(bill_no):

    sales = load_sales()

    sales = sales[
        sales["Bill No"].astype(str)
        != str(bill_no)
    ]

    overwrite_sales(sales)

# ==========================================================
# GET LAST MANUAL BALANCE
# ==========================================================
def get_last_balance(cso_name):

    if not os.path.exists(LEDGER_FILE):
        return None

    try:

        ledger = pd.read_excel(
            LEDGER_FILE
        )

        if ledger.empty:
            return None

        ledger = ledger[
            ledger["CSO"].astype(str)
            ==
            str(cso_name)
        ]

        if ledger.empty:
            return None

        ledger = ledger.sort_values(
            "Created At"
        )

        last_row = ledger.iloc[-1]

        balance = last_row["New Balance"]

        if pd.isna(balance):
            return None

        balance = float(balance)

        if balance <= 0:
            return None

        return balance

    except:

        return None

# ==========================================================
# MIGRATE OLD SALES PROFIT DATA
# ==========================================================
def migrate_old_profit_data():

    sales = load_sales()

    if sales.empty:
        return

    changed = False

    products_df = load_products(
        active_only=False
    )

    ptr_map = dict(
        zip(
            products_df["Product"],
            products_df["PTR"]
        )
    )

    for idx in sales.index:

        ptd = pd.to_numeric(
            sales.at[idx, "PTD"],
            errors="coerce"
        )

        if pd.isna(ptd) or ptd == 0:

            product = sales.at[idx, "Product"]

            bill_date = sales.at[idx, "Date"]

            qty = pd.to_numeric(
                sales.at[idx, "Qty"],
                errors="coerce"
            )

            actual_ptr = pd.to_numeric(
                sales.at[idx, "PTR"],
                errors="coerce"
            )

            master_ptr = ptr_map.get(
                product,
                actual_ptr
            )

            ptd = get_ptd(
                product,
                bill_date
            )

            expected_profit = (
                (master_ptr - ptd)
                * qty
            )

            actual_profit = (
                (actual_ptr - ptd)
                * qty
            )

            leakage = (
                expected_profit -
                actual_profit
            )

            sales.at[idx, "Master PTR"] = master_ptr

            sales.at[idx, "PTD"] = ptd

            sales.at[idx, "Expected Profit"] = expected_profit

            sales.at[idx, "Actual Profit"] = actual_profit

            sales.at[idx, "Profit Leakage"] = leakage

            changed = True

    if changed:

        overwrite_sales(sales)

# ==========================================================
# PRINT BILL
# ==========================================================
def print_bill_html(

    bill_no,

    bill_date,

    cso,

    rows,

    total_qty,

    gross_amount,

    discount_amount=0,

    discount_comment="",

    previous_balance=None
):

    company = get_setting(
        "Company Name",
        "G.R. TRADERS"
    )

    footer = get_setting(
        "Footer Text",
        "Thank You...!!!"
    )

    final_amount = (
        gross_amount -
        discount_amount
    )

    prod_df = load_products(
        active_only=False
    )

    # ======================================================
    # WATERMARK
    # ======================================================
    watermark_path = (
        r"D:\CAMPA\Billing\watermark.png"
    )

    watermark_b64 = ""

    if os.path.exists(watermark_path):

        with open(watermark_path, "rb") as f:

            watermark_b64 = base64.b64encode(
                f.read()
            ).decode()

    # ======================================================
    # PRODUCT MAP
    # ======================================================
    product_map = {}

    for r in rows:

        product_map[
            str(r[0]).strip()
        ] = {

            "qty": int(r[1]),

            "ptr": r[2],

            "amt": r[3]
        }

    # ======================================================
    # BODY ROWS
    # ======================================================
    body_rows = ""

    for _, row in prod_df.iterrows():

        pname = str(
            row["Product"]
        ).strip()

        ptr = (
            float(row["PTR"])
            if pd.notna(row["PTR"])
            else 0
        )

        qty = 0
        amt = 0

        if pname in product_map:

            qty = int(
                product_map[pname]["qty"]
            )

            ptr = product_map[pname]["ptr"]

            amt = product_map[pname]["amt"]

        body_rows += f"""
        <tr>
            <td>{pname}</td>
            <td align="center">{ptr:,.0f}</td>
            <td align="center">{qty}</td>
            <td align="right">{amt:,.0f}</td>
        </tr>
        """

    # ======================================================
    # HTML
    # ======================================================
    html = f"""

    <html>

    <head>

    <style>

    @page {{
        size:A4 portrait;
        margin:5mm;
    }}

    body {{
        font-family:Arial;
        margin:0;
        padding:0;
        font-size:10px;
        position:relative;
    }}

    body::before {{
        content:"";
        position:fixed;
        top:20%;
        left:15%;
        width:70%;
        height:70%;
        background:url("data:image/png;base64,{watermark_b64}") no-repeat center;
        background-size:contain;
        opacity:0.05;
        z-index:-1;
    }}

    .company {{
        text-align:center;
        font-size:24px;
        font-weight:bold;
        border:1px solid black;
        padding:6px;
        background:#d8eef7;
        margin-bottom:4px;
    }}

    table {{
        width:100%;
        border-collapse:collapse;
    }}

    td, th {{
        border:1px solid black;
        padding:3px 5px;
    }}

    th {{
        background:#d8eef7;
        font-size:11px;
    }}

    .top td {{
        background:#fff200;
        font-weight:bold;
        font-size:11px;
    }}

    .box {{
        border:1px solid black;
        margin-bottom:4px;
    }}

    .head {{
        background:#d8eef7;
        font-weight:bold;
        padding:4px;
        font-size:11px;
        border-bottom:1px solid black;
    }}

    .val {{
        min-height:32px;
        padding:8px;
        text-align:center;
        font-size:13px;
    }}

    .comment {{
        min-height:55px;
        padding:6px;
        font-size:10px;
    }}

    .accounts_box {{
        height:65px;
    }}

    .footer {{
        text-align:center;
        margin-top:4px;
        font-size:10px;
        font-weight:bold;
    }}

    </style>

    </head>

    <body onload="window.print()">

    <div class="company">
        {company}
    </div>

    <table class="top">

        <tr>

            <td width="33%">
                Bill No: {bill_no}
            </td>

            <td width="34%" align="center">
                CSO: {cso}
            </td>

            <td width="33%" align="right">
                Date: {bill_date}
            </td>

        </tr>

    </table>

    <div style="
        display:flex;
        gap:6px;
        margin-top:5px;
        align-items:flex-start;
    ">

        <div style="width:72%;">

            <table>

                <tr>
                    <th width="58%">Products</th>
                    <th width="12%">PTR</th>
                    <th width="10%">Qty</th>
                    <th width="20%">Amount</th>
                </tr>

                {body_rows}

                <tr>

                    <td colspan="2" align="right">
                        <b>Gross Total</b>
                    </td>

                    <td align="center">
                        <b>{int(total_qty)}</b>
                    </td>

                    <td align="right">
                        <b>{gross_amount:,.0f}</b>
                    </td>

                </tr>

            </table>

        </div>

        <div style="width:28%;">

            <div class="box">

                <div class="head">
                    Discount
                </div>

                <div class="val">
                    <b>Rs {discount_amount:,.0f}</b>
                </div>

                <div class="comment">
                    <b>Reason:</b><br>
                    {
                        discount_comment
                        if discount_comment
                        else "-"
                    }
                </div>

            </div>

            <div class="box">

                <div class="head">
                    Total Value
                </div>

                <div class="val">
                    <b>Rs {final_amount:,.0f}</b>
                </div>

            </div>

            <div class="box">

                <div class="head">
                    Previous Balance
                </div>

                <div class="val">

                {
                    f"<b>Rs {previous_balance:,.0f}</b>"
                    if previous_balance not in [None, 0]
                    else ""
                }

                </div>

            </div>

            <div class="box">

                <div class="head">
                    New Balance
                </div>

                <div class="val">
                </div>

            </div>

            <div class="box">

                <div class="head">
                    Comments
                </div>

                <div class="comment">
                </div>

            </div>

            <div class="box">

                <div class="head">
                    Accounts Department
                </div>

                <div class="accounts_box">
                </div>

            </div>

        </div>

    </div>

    <div class="footer">
        {footer}
    </div>

    </body>

    </html>
    """



    # ======================================================
    # SAVE TEMP HTML FILE
    # ======================================================
    temp_dir = tempfile.gettempdir()

    file_path = os.path.join(
        temp_dir,
        f"{bill_no}.html"
    )

    with open(
        file_path,
        "w",
        encoding="utf-8"
    ) as f:

        f.write(html)

    # ======================================================
    # OPEN IN DEFAULT BROWSER
    # ======================================================
    webbrowser.open(
        f"file:///{file_path}"
    )

    st.success("🖨 Print window opened")

# ==========================================================
# INITIAL SCHEMA + MIGRATION
# ==========================================================
ensure_master_schema()

migrate_old_profit_data()

# ==========================================================
# SIDEBAR
# ==========================================================
st.sidebar.title("📋 G.R. Traders")

menu = st.sidebar.radio(

    "Select Menu",

    [

        "Daily Billing",

        "Bill Search & Edit",

        "Ledger",

        "Reports",

        "Profit Center",

        "Master Control",

        "Backup Center"
    ]
)
# ==========================================================
# DAILY BILLING
# ==========================================================
if menu == "Daily Billing":

    st.title("💼 Daily Billing")

    if "save_lock" not in st.session_state:
        st.session_state.save_lock = False

    cso_df = load_cso(active_only=True)

    prod_df = load_products(active_only=True)

    if cso_df.empty or prod_df.empty:

        st.warning("Master data missing")

        st.stop()

    # ======================================================
    # HEADER
    # ======================================================
    col1, col2 = st.columns([2,1])

    with col1:

        cso = st.selectbox(
            "👤 Select CSO",
            cso_df["CSO Name"]
        )

    with col2:

        bill_date = st.date_input(
            "📅 Date",
            date.today(),
            key="billing_date"
        )

    st.divider()

    # ======================================================
    # BALANCE
    # ======================================================
    previous_balance = get_last_balance(cso)

    bal1, bal2 = st.columns(2)

    with bal1:

        if previous_balance not in [None, 0]:

            st.info(
                f"📒 Previous Balance: Rs {previous_balance:,.0f}"
            )

        else:

            st.info(
                "📒 Previous Balance: -"
            )

    with bal2:

        st.info(
            "📋 Manual Ledger Mode Enabled"
        )

    st.divider()

    # ======================================================
    # TABLE HEADER
    # ======================================================
    h1, h2, h3, h4 = st.columns([5,2,2,2])

    h1.markdown("**Product**")

    h2.markdown("**Qty**")

    h3.markdown("**PTR**")

    h4.markdown("**Amount**")

    st.markdown("---")

    # ======================================================
    # PRODUCTS
    # ======================================================
    rows = []

    total_qty = 0

    total_amount = 0

    total_expected_profit = 0

    total_actual_profit = 0

    total_leakage = 0

    for i, row in prod_df.iterrows():

        product = row["Product"]

        master_ptr = (
            float(row["PTR"])
            if pd.notna(row["PTR"])
            else 0
        )

        c1, c2, c3, c4 = st.columns(
            [5,2,2,2]
        )

        with c1:

            st.markdown(
                f"<div style='padding-top:6px'>{product}</div>",
                unsafe_allow_html=True
            )

        with c2:

            qty = st.number_input(
                " ",
                min_value=0,
                step=1,
                key=f"qty_{i}",
                label_visibility="collapsed"
            )

        with c3:

            rate = st.number_input(
                " ",
                min_value=0.0,
                value=float(master_ptr),
                step=0.01,
                key=f"ptr_{i}",
                label_visibility="collapsed"
            )

        amt = qty * rate

        with c4:

            st.markdown(
                f"<div style='padding-top:6px'><b>{amt:,.0f}</b></div>",
                unsafe_allow_html=True
            )

        # ==================================================
        # PROFIT CALCULATION
        # ==================================================
        if qty > 0:

            ptd = get_ptd(
                product,
                bill_date
            )

            expected_profit = (
                (master_ptr - ptd)
                * qty
            )

            actual_profit = (
                (rate - ptd)
                * qty
            )

            leakage = (
                expected_profit -
                actual_profit
            )

            rows.append([

                product,

                qty,

                rate,

                amt,

                master_ptr,

                ptd,

                expected_profit,

                actual_profit,

                leakage
            ])

            total_qty += qty

            total_amount += amt

            total_expected_profit += expected_profit

            total_actual_profit += actual_profit

            total_leakage += leakage

    st.divider()

    # ======================================================
    # TOTALS
    # ======================================================
    t1, t2 = st.columns(2)

    with t1:

        st.success(
            f"📦 Total Qty: {total_qty}"
        )

    with t2:

        st.success(
            f"💰 Total Amount: Rs {total_amount:,.0f}"
        )

    # ======================================================
    # PROFIT KPIs
    # ======================================================
    p1, p2, p3 = st.columns(3)

    with p1:

        st.info(
            f"💰 Expected Profit: Rs {total_expected_profit:,.0f}"
        )

    with p2:

        if total_actual_profit < 0:

            st.error(
                f"📉 Actual Loss: Rs {abs(total_actual_profit):,.0f}"
            )

        else:

            st.success(
                f"📈 Actual Profit: Rs {total_actual_profit:,.0f}"
            )

    with p3:

        if total_leakage > 0:

            st.error(
                f"📉 Profit Leakage: Rs {total_leakage:,.0f}"
            )

        else:

            st.success(
                "📉 Profit Leakage: Rs 0"
            )

    st.divider()

    # ======================================================
    # DISCOUNT
    # ======================================================
    st.subheader("🎁 Discount")

    d1, d2 = st.columns([1,2])

    with d1:

        discount_amount = st.number_input(
            "Discount Amount",
            min_value=0.0,
            step=10.0
        )

    with d2:

        discount_comment = st.text_input(
            "Discount Reason"
        )

    if discount_amount > total_amount:

        st.error(
            "Discount cannot exceed bill amount"
        )

        st.stop()

    final_bill_amount = (
        total_amount -
        discount_amount
    )

    st.success(
        f"💰 Final Bill Amount: Rs {final_bill_amount:,.0f}"
    )

    st.divider()

    # ======================================================
    # SAVE
    # ======================================================
    if st.button(

        "💾 Save & Print Bill",

        type="primary",

        use_container_width=True
    ):

        if st.session_state.save_lock:

            st.warning(
                "Already saving..."
            )

            st.stop()

        st.session_state.save_lock = True

        if not rows:

            st.warning(
                "Enter at least one product"
            )

            st.session_state.save_lock = False

            st.stop()

        bill_no = generate_bill_no()

        save_rows = []

        # ==================================================
        # DISCOUNT RATIO
        # ==================================================
        discount_ratio = 0

        if total_amount > 0:

            discount_ratio = (
                discount_amount / total_amount
            )

        for r in rows:

            product = r[0]

            qty = r[1]

            actual_ptr = r[2]

            amt = r[3]

            master_ptr = r[4]

            ptd = r[5]

            expected_profit = r[6]

            # ==============================================
            # DISCOUNT ADJUSTED PROFIT
            # ==============================================
            actual_profit = (
                r[7]
                -
                (r[3] * discount_ratio)
            )

            leakage = (
                expected_profit -
                actual_profit
            )

            save_rows.append([

                bill_no,

                str(bill_date),

                cso,

                product,

                qty,

                actual_ptr,

                master_ptr,

                ptd,

                amt,

                expected_profit,

                actual_profit,

                leakage,

                discount_amount,

                discount_comment,

                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            ])

        append_sales(save_rows)

        st.success(
            f"✅ Bill Saved: {bill_no}"
        )

        # ==================================================
        # PRINT ROWS
        # ==================================================
        print_rows = []

        for r in rows:

            print_rows.append([

                r[0],

                r[1],

                r[2],

                r[3]
            ])

        print_bill_html(

            bill_no,

            bill_date,

            cso,

            print_rows,

            total_qty,

            total_amount,

            discount_amount,

            discount_comment,

            previous_balance
        )

        st.session_state.save_lock = False

# ==========================================================
# BILL SEARCH & EDIT
# ==========================================================
elif menu == "Bill Search & Edit":

    st.title("🔍 Bill Search & Edit")

    sales = load_sales()

    if sales.empty:

        st.warning("No bills found.")

        st.stop()

    # ======================================================
    # PREPARE DATA
    # ======================================================
    sales["OnlyDate"] = pd.to_datetime(
        sales["Date"],
        errors="coerce"
    ).dt.date

    summary = (

        sales.groupby(
            [
                "Bill No",
                "OnlyDate",
                "CSO"
            ]
        )

        .agg(
            Total_Qty=("Qty", "sum"),
            Total_Amount=("Amount", "sum")
        )

        .reset_index()
    )

    summary = summary.rename(
        columns={
            "OnlyDate": "Date"
        }
    )

    latest_time = (
        sales.groupby("Bill No")["Created At"]
        .max()
        .reset_index()
    )

    summary = summary.merge(
        latest_time,
        on="Bill No",
        how="left"
    )

    summary = summary.sort_values(
        "Created At",
        ascending=False
    )

    # ======================================================
    # FILTERS
    # ======================================================
    st.subheader("Search Bills")

    f1, f2, f3, f4 = st.columns(4)

    with f1:

        search_bill = st.text_input(
            "Bill No"
        )

    with f2:

        cso_filter = st.selectbox(
            "CSO",
            ["All"] + sorted(
                summary["CSO"]
                .dropna()
                .unique()
                .tolist()
            )
        )

    with f3:

        use_date = st.checkbox(
            "Filter by Date"
        )

        date_filter = st.date_input(
            "Date",
            date.today()
        )

    with f4:

        min_amt = st.number_input(
            "Min Amount",
            min_value=0,
            step=100
        )

    df = summary.copy()

    if search_bill:

        df = df[
            df["Bill No"]
            .astype(str)
            .str.contains(
                search_bill,
                case=False,
                na=False
            )
        ]

    if cso_filter != "All":

        df = df[
            df["CSO"] == cso_filter
        ]

    if use_date:

        df = df[
            df["Date"] == date_filter
        ]

    df = df[
        df["Total_Amount"] >= min_amt
    ]

    if df.empty:

        st.warning("No matching bills")

        st.stop()

    # ======================================================
    # SUMMARY TABLE
    # ======================================================
    st.dataframe(
        df.rename(columns={
            "Total_Qty": "Qty",
            "Total_Amount": "Amount"
        }),
        width="stretch",
        hide_index=True
    )

    # ======================================================
    # SELECT BILL
    # ======================================================
    selected_bill = st.selectbox(
        "Select Bill",
        df["Bill No"].tolist()
    )

    bill_df = sales[
        sales["Bill No"].astype(str)
        ==
        str(selected_bill)
    ].copy()

    if bill_df.empty:
        st.stop()

    # ======================================================
    # ORIGINAL VALUES
    # ======================================================
    original_cso = str(
        bill_df["CSO"].iloc[0]
    )

    original_date = bill_df[
        "OnlyDate"
    ].iloc[0]

    original_discount = float(
        pd.to_numeric(
            bill_df["Discount"].iloc[0],
            errors="coerce"
        )
    )

    original_comment = str(
        bill_df["Discount Comment"].iloc[0]
    )

    # ======================================================
    # HEADER
    # ======================================================
    st.divider()

    st.subheader(
        f"🧾 Editing Bill: {selected_bill}"
    )

    h1, h2 = st.columns(2)

    with h1:

        new_date = st.date_input(
            "Bill Date",
            original_date,
            key=f"edit_date_{selected_bill}"
        )

    with h2:

        cso_list = (
            load_cso(active_only=False)
            ["CSO Name"]
            .dropna()
            .astype(str)
            .tolist()
        )

        if original_cso in cso_list:
            default_idx = cso_list.index(
                original_cso
            )
        else:
            default_idx = 0

        new_cso = st.selectbox(
            "CSO Name",
            cso_list,
            index=default_idx,
            key=f"edit_cso_{selected_bill}"
        )

    # ======================================================
    # PRODUCT MASTER
    # ======================================================
    product_master = load_products(
        active_only=False
    )

    product_options = (
        product_master["Product"]
        .dropna()
        .astype(str)
        .tolist()
    )

    ptr_map = dict(
        zip(
            product_master["Product"],
            product_master["PTR"]
        )
    )

    # ======================================================
    # PREPARE EDIT DF
    # ======================================================
    edit_df = bill_df[
        ["Product", "Qty", "PTR"]
    ].copy()

    edit_df["Qty"] = pd.to_numeric(
        edit_df["Qty"],
        errors="coerce"
    ).fillna(0)

    edit_df["PTR"] = pd.to_numeric(
        edit_df["PTR"],
        errors="coerce"
    ).fillna(0)

    edit_df["Amount"] = (
        edit_df["Qty"]
        * edit_df["PTR"]
    ).round(2)

    # ======================================================
    # EDITOR
    # ======================================================
    st.subheader("✏ Edit Products")

    edited_df = st.data_editor(
        edit_df,
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        use_container_width=True,
        key=f"editor_{selected_bill}",
        column_config={

            "Product": st.column_config.SelectboxColumn(
                "Product",
                options=product_options,
                required=True
            ),

            "Qty": st.column_config.NumberColumn(
                "Qty",
                min_value=0,
                step=1,
                format="%d"
            ),

            "PTR": st.column_config.NumberColumn(
                "PTR",
                min_value=0.0,
                step=0.01
            )
        }
    )

    # ======================================================
    # CLEAN DATA
    # ======================================================
    edited_df["Product"] = (
        edited_df["Product"]
        .astype(str)
        .fillna("")
        .str.strip()
    )

    edited_df["Qty"] = pd.to_numeric(
        edited_df["Qty"],
        errors="coerce"
    ).fillna(0)

    edited_df["PTR"] = pd.to_numeric(
        edited_df["PTR"],
        errors="coerce"
    ).fillna(0)

    edited_df = edited_df[
        edited_df["Product"] != ""
    ]

    # ======================================================
    # MASTER PTR
    # ======================================================
    edited_df["Master PTR"] = (
        edited_df["Product"]
        .map(ptr_map)
        .fillna(0)
    )

    # ======================================================
    # PTD
    # ======================================================
    edited_df["PTD"] = edited_df.apply(
        lambda x: get_ptd(
            x["Product"],
            new_date
        ),
        axis=1
    )

    # ======================================================
    # AMOUNT
    # ======================================================
    edited_df["Amount"] = (
        edited_df["Qty"]
        * edited_df["PTR"]
    ).round(2)

    # ======================================================
    # TOTALS
    # ======================================================
    total_qty = edited_df["Qty"].sum()

    gross_total = edited_df["Amount"].sum()

    # ======================================================
    # DISCOUNT SECTION
    # ======================================================
    st.divider()

    st.subheader("🎁 Discount")

    d1, d2 = st.columns([1,2])

    with d1:

        discount_amount = st.number_input(
            "Discount Amount",
            min_value=0.0,
            value=float(original_discount),
            step=10.0,
            key=f"edit_discount_{selected_bill}"
        )

    with d2:

        discount_comment = st.text_input(
            "Discount Reason",
            value=original_comment,
            key=f"edit_comment_{selected_bill}"
        )

    if discount_amount > gross_total:

        st.error(
            "Discount cannot exceed bill amount"
        )

        st.stop()

    # ======================================================
    # DISCOUNT RATIO
    # ======================================================
    discount_ratio = 0

    if gross_total > 0:

        discount_ratio = (
            discount_amount / gross_total
        )

    # ======================================================
    # PROFIT CALCULATION
    # ======================================================
    edited_df["Expected Profit"] = (
        (
            edited_df["Master PTR"]
            - edited_df["PTD"]
        )
        * edited_df["Qty"]
    ).round(2)

    edited_df["Actual Profit"] = (
        (
            edited_df["PTR"]
            - edited_df["PTD"]
        )
        * edited_df["Qty"]
    ).round(2)

    edited_df["Actual Profit"] = (
        edited_df["Actual Profit"]
        -
        (edited_df["Amount"] * discount_ratio)
    )

    edited_df["Profit Leakage"] = (
        edited_df["Expected Profit"]
        - edited_df["Actual Profit"]
    ).round(2)

    final_bill_amount = (
        gross_total
        - discount_amount
    )

    # ======================================================
    # KPI
    # ======================================================
    t1, t2, t3 = st.columns(3)

    with t1:

        st.info(
            f"📦 Total Qty: {int(total_qty)}"
        )

    with t2:

        st.success(
            f"💰 Gross Amount: Rs {gross_total:,.0f}"
        )

    with t3:

        st.success(
            f"🧾 Final Amount: Rs {final_bill_amount:,.0f}"
        )

    # ======================================================
    # LIVE PREVIEW
    # ======================================================
    st.subheader("📋 Live Bill Preview")

    st.dataframe(
        edited_df[
            [
                "Product",
                "Qty",
                "PTR",
                "Amount"
            ]
        ],
        width="stretch",
        hide_index=True,
        use_container_width=True
    )

    # ======================================================
    # REPRINT
    # ======================================================
    if st.button(
        "🖨 Reprint Bill",
        use_container_width=True
    ):

        rows = []

        for _, r in edited_df.iterrows():

            rows.append([
                r["Product"],
                int(r["Qty"]),
                float(r["PTR"]),
                float(r["Amount"])
            ])

        previous_balance = get_last_balance(
            new_cso
        )

        print_bill_html(
            selected_bill,
            new_date,
            new_cso,
            rows,
            total_qty,
            gross_total,
            discount_amount,
            discount_comment,
            previous_balance
        )

    # ======================================================
    # SAVE CHANGES
    # ======================================================
    if st.button(
        "💾 Save Changes",
        type="primary",
        use_container_width=True
    ):

        if edited_df.empty:

            st.warning(
                "Bill cannot be empty"
            )

            st.stop()

        create_backup()

        sales_clean = sales[
            sales["Bill No"].astype(str)
            != str(selected_bill)
        ]

        new_rows = []

        for _, r in edited_df.iterrows():

            new_rows.append([

                selected_bill,

                str(new_date),

                new_cso,

                r["Product"],

                r["Qty"],

                r["PTR"],

                r["Master PTR"],

                r["PTD"],

                r["Amount"],

                r["Expected Profit"],

                r["Actual Profit"],

                r["Profit Leakage"],

                discount_amount,

                discount_comment,

                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            ])

        new_df = pd.DataFrame(

            new_rows,

            columns=[

                "Bill No",

                "Date",

                "CSO",

                "Product",

                "Qty",

                "PTR",

                "Master PTR",

                "PTD",

                "Amount",

                "Expected Profit",

                "Actual Profit",

                "Profit Leakage",

                "Discount",

                "Discount Comment",

                "Created At"
            ]
        )

        final_df = pd.concat(
            [sales_clean, new_df],
            ignore_index=True
        )

        overwrite_sales(final_df)

        st.success(
            "✅ Bill Updated Successfully"
        )

        st.rerun()

    # ======================================================
    # DELETE
    # ======================================================
    st.divider()

    confirm_delete = st.checkbox(
        "Confirm Delete",
        key=f"delete_confirm_{selected_bill}"
    )

    if st.button(
        "🗑 Delete Bill",
        use_container_width=True
    ):

        if not confirm_delete:

            st.warning(
                "Please confirm delete first"
            )

        else:

            create_backup()

            delete_bill(selected_bill)

            st.success(
                "✅ Bill Deleted"
            )

            st.rerun()

# ==========================================================
# LEDGER
# ==========================================================
elif menu == "Ledger":

    st.title("📒 Manual Balance Ledger")

    cso_df = load_cso(active_only=True)

    if cso_df.empty:

        st.warning("No CSO found")

        st.stop()

    c1, c2 = st.columns(2)

    with c1:

        ledger_date = st.date_input(
            "📅 Date",
            date.today()
        )

    with c2:

        cso = st.selectbox(
            "👤 Select CSO",
            cso_df["CSO Name"]
        )

    st.divider()

    # ======================================================
    # LAST BALANCE
    # ======================================================
    last_balance = get_last_balance(cso)

    if last_balance not in [None, 0]:

        st.info(
            f"📒 Last Saved Balance: Rs {last_balance:,.0f}"
        )

    else:

        st.info(
            "📒 Last Saved Balance: Empty"
        )
    st.divider()

    # ======================================================
    # MANUAL BALANCE
    # ======================================================
    new_balance = st.number_input(
        "💰 Enter Current Balance",
        min_value=0.0,
        step=100.0
    )

    remarks = st.text_area(
        "📝 Remarks"
    )

    st.divider()

    # ======================================================
    # SAVE
    # ======================================================
    if st.button(
        "💾 Save Balance",
        type="primary",
        use_container_width=True
    ):

        row = [

            str(ledger_date),

            cso,

            "",

            "",

            "",

            "",

            "",

            "",

            "",

            new_balance,

            remarks,

            datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )
        ]

        append_ledger(row)

        st.success(
            "✅ Balance Saved Successfully"
        )

        st.rerun()

    # ======================================================
    # HISTORY
    # ======================================================
    st.divider()

    st.subheader("📋 Balance History")

    ledger = load_ledger()

    if not ledger.empty:

        ledger = ledger[
            ledger["CSO"].astype(str)
            == str(cso)
        ]

        ledger = ledger.sort_values(
            "Created At",
            ascending=False
        )

        show_cols = [

            "Date",

            "CSO",

            "New Balance",

            "Remarks",

            "Created At"
        ]

        st.dataframe(

            ledger[show_cols],

            use_container_width=True,

            hide_index=True
        )

# ==========================================================
# REPORTS MENU
# ==========================================================
elif menu == "Reports":

    st.title("📊 Business Intelligence Dashboard")

    sales = load_sales()

    if sales.empty:

        st.warning("No sales data available")

        st.stop()

    # ======================================================
    # DATA CLEANING
    # ======================================================
    sales["Date"] = pd.to_datetime(
        sales["Date"],
        errors="coerce"
    )

    numeric_cols = [

        "Qty",

        "PTR",

        "Amount",

        "Expected Profit",

        "Actual Profit",

        "Profit Leakage",

        "Discount"
    ]

    for c in numeric_cols:

        if c in sales.columns:

            sales[c] = pd.to_numeric(
                sales[c],
                errors="coerce"
            ).fillna(0)

    sales["Day"] = sales["Date"].dt.date

    sales["Month"] = sales["Date"].dt.strftime(
        "%b-%Y"
    )

    sales["Week"] = sales["Date"].dt.strftime(
        "%Y-W%U"
    )

    # ======================================================
    # PROFESSIONAL CSS
    # ======================================================
    st.markdown("""

    <style>

    .report-title {

        background: linear-gradient(
            90deg,
            #2563eb,
            #1d4ed8
        );

        color:white;

        padding:14px 18px;

        border-radius:12px;

        font-size:22px;

        font-weight:700;

        margin-top:10px;

        margin-bottom:18px;
    }

    .kpi-card {

        background: linear-gradient(
            135deg,
            #0f172a,
            #1e3a8a
        );

        padding:18px;

        border-radius:18px;

        color:white;

        text-align:center;

        box-shadow:0 4px 16px rgba(0,0,0,0.18);

        border:1px solid rgba(255,255,255,0.08);

        min-height:120px;
    }

    .kpi-head {

        font-size:14px;

        color:#cbd5e1;

        margin-bottom:12px;

        font-weight:600;
    }

    .kpi-value {

        font-size:30px;

        font-weight:700;

        line-height:1.2;

        white-space:nowrap;

        overflow:hidden;

        text-overflow:ellipsis;
    }

    div[data-testid="stDataFrame"] {

        border-radius:14px;

        overflow:hidden;

        border:1px solid #dbeafe;
    }

    </style>

    """, unsafe_allow_html=True)

    # ======================================================
    # FILTERS
    # ======================================================
    st.markdown(
        """
        <div class="report-title">
            🔎 Report Filters
        </div>
        """,
        unsafe_allow_html=True
    )

    f1, f2, f3, f4 = st.columns(4)

    with f1:

        start_date = st.date_input(
            "From Date",
            sales["Date"].min().date()
        )

    with f2:

        end_date = st.date_input(
            "To Date",
            sales["Date"].max().date()
        )

    with f3:

        cso_options = sorted(

            sales["CSO"]

            .dropna()

            .astype(str)

            .unique()

            .tolist()
        )

        selected_cso = st.selectbox(

            "Select CSO",

            ["All"] + cso_options
        )

    with f4:

        product_options = sorted(

            sales["Product"]

            .dropna()

            .astype(str)

            .unique()

            .tolist()
        )

        selected_product = st.selectbox(

            "Select Product",

            ["All"] + product_options
        )

    # ======================================================
    # APPLY FILTERS
    # ======================================================
    filtered = sales.copy()

    filtered = filtered[

        (filtered["Date"].dt.date >= start_date)

        &

        (filtered["Date"].dt.date <= end_date)
    ]

    if selected_cso != "All":

        filtered = filtered[
            filtered["CSO"] == selected_cso
        ]

    if selected_product != "All":

        filtered = filtered[
            filtered["Product"] == selected_product
        ]

    if filtered.empty:

        st.warning("No data available after filters")

        st.stop()

    # ======================================================
    # KPI VALUES
    # ======================================================
    total_sales = filtered["Amount"].sum()

    total_qty = filtered["Qty"].sum()

    total_profit = filtered[
        "Actual Profit"
    ].sum()

    total_leakage = filtered[
        "Profit Leakage"
    ].sum()

    total_bills = filtered[
        "Bill No"
    ].nunique()

    avg_bill = (

        total_sales / total_bills

        if total_bills > 0

        else 0
    )

    # ======================================================
    # KPI CARDS
    # ======================================================
    # ======================================================
# KPI CARDS
# ======================================================
    k1, k2, k3, k4, k5, k6 = st.columns(6)

    card_style = """
    <style>
    .metric-card{
        background: linear-gradient(135deg,#0f172a,#1e3a8a);
        padding:18px;
        border-radius:18px;
        text-align:center;
        color:white;
        box-shadow:0 4px 15px rgba(0,0,0,0.15);
        border:1px solid rgba(255,255,255,0.08);
    }

    .metric-title{
        font-size:15px;
        color:#dbeafe;
        margin-bottom:10px;
        font-weight:600;
    }

    .metric-value{
        font-size:28px;
        font-weight:700;
    }
    </style>
    """

    st.markdown(card_style, unsafe_allow_html=True)

    with k1:
        st.markdown(
            f'<div class="metric-card"><div class="metric-title">💰 Total Sales</div><div class="metric-value">₹ {total_sales:,.0f}</div></div>',
            unsafe_allow_html=True
        )

    with k2:
        st.markdown(
            f'<div class="metric-card"><div class="metric-title">📦 Total Qty</div><div class="metric-value">{int(total_qty)}</div></div>',
            unsafe_allow_html=True
        )

    with k3:
        st.markdown(
            f'<div class="metric-card"><div class="metric-title">🧾 Bills</div><div class="metric-value">{total_bills}</div></div>',
            unsafe_allow_html=True
        )

    with k4:
        st.markdown(
            f'<div class="metric-card"><div class="metric-title">📈 Profit</div><div class="metric-value">₹ {total_profit:,.0f}</div></div>',
            unsafe_allow_html=True
        )

    with k5:
        st.markdown(
            f'<div class="metric-card"><div class="metric-title">⚠ Leakage</div><div class="metric-value">₹ {total_leakage:,.0f}</div></div>',
            unsafe_allow_html=True
        )

    with k6:
        st.markdown(
            f'<div class="metric-card"><div class="metric-title">💳 Avg Bill</div><div class="metric-value">₹ {avg_bill:,.0f}</div></div>',
            unsafe_allow_html=True
        )

    st.divider()

    # ======================================================
    # TABS
    # ======================================================
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([

        "📊 Overview",

        "👨‍💼 CSO Analytics",

        "📦 Product Analytics",

        "📈 Trends",

        "💰 Profit Analytics",

        "📋 Detailed Data"
    ])

    # ======================================================
    # TAB 1
    # ======================================================
    with tab1:

        st.markdown(
            """
            <div class="report-title">
                📊 Sales Overview
            </div>
            """,
            unsafe_allow_html=True
        )

        c1, c2 = st.columns(2)

        with c1:

            st.markdown("""
            <div style="
                background:linear-gradient(135deg,#eff6ff,#dbeafe);
                padding:14px;
                border-radius:16px;
                border:1px solid #bfdbfe;
                margin-bottom:10px;
            ">
                <h4 style="margin:0;color:#1e3a8a;">
                    📈 Daily Sales Trend
                </h4>
                <p style="margin:0;color:#475569;font-size:13px;">
                    Day-wise sales movement
                </p>
            </div>
            """, unsafe_allow_html=True)

            daily_sales = (
                filtered.groupby("Day")["Amount"]
                .sum()
                .reset_index()
                .sort_values("Day")
            )

            daily_sales = daily_sales.set_index("Day")

            st.line_chart(
                daily_sales,
                height=350
            )

        with c2:

            st.markdown("""
            <div style="
                background:linear-gradient(135deg,#ecfeff,#cffafe);
                padding:14px;
                border-radius:16px;
                border:1px solid #a5f3fc;
                margin-bottom:10px;
            ">
                <h4 style="margin:0;color:#155e75;">
                    📊 Monthly Sales Overview
                </h4>
                <p style="margin:0;color:#475569;font-size:13px;">
                    Month-wise performance comparison
                </p>
            </div>
            """, unsafe_allow_html=True)

            monthly_sales = (
                filtered.groupby("Month")["Amount"]
                .sum()
                .reset_index()
            )

            monthly_sales = monthly_sales.set_index("Month")

            st.bar_chart(
                monthly_sales,
                height=350
            )

        st.divider()

        st.markdown("""
        <div style="
            background:linear-gradient(135deg,#f8fafc,#e2e8f0);
            padding:16px;
            border-radius:18px;
            border:1px solid #cbd5e1;
            margin-bottom:14px;
        ">
            <h3 style="margin:0;color:#0f172a;">
                📅 Daily Sales Heatmap
            </h3>


        </div>
        """, unsafe_allow_html=True)

        heatmap_df = (
            filtered.groupby(["CSO", "Day"])["Amount"]
            .sum()
            .reset_index()
        )

        heatmap_pivot = pd.pivot_table(
            heatmap_df,
            index="CSO",
            columns="Day",
            values="Amount",
            fill_value=0
        )

        # ======================================================
        # FORMAT COLUMNS
        # ======================================================
        heatmap_pivot.columns = [
            pd.to_datetime(c).strftime("%d-%b")
            for c in heatmap_pivot.columns
        ]

        # ======================================================
        # BETTER READABILITY
        # ======================================================
        styled_heatmap = (
            heatmap_pivot.style

            # softer premium gradient
            .background_gradient(
                cmap="YlGnBu",
                axis=None
            )

            # readable text
            .set_properties(**{
                "text-align": "center",
                "font-size": "13px",
                "font-weight": "600",
                "color": "#0f172a",
                "border": "1px solid #e2e8f0"
            })

            # header style
            .set_table_styles([
                {
                    "selector": "th",
                    "props": [
                        ("background-color", "#0f172a"),
                        ("color", "white"),
                        ("font-size", "13px"),
                        ("padding", "10px"),
                        ("text-align", "center"),
                        ("border", "1px solid #334155")
                    ]
                }
            ])

            # currency format
            .format("₹ {:,.0f}")
        )

        st.dataframe(
            styled_heatmap,
            width="stretch",
            height=420
        )

        # ======================================================
        # HEATMAP SUMMARY
        # ======================================================
        best_day = (
            heatmap_df.groupby("Day")["Amount"]
            .sum()
            .idxmax()
        )

        best_day_sale = (
            heatmap_df.groupby("Day")["Amount"]
            .sum()
            .max()
        )

        st.success(
            f"🔥 Highest Sales Day: "
            f"{pd.to_datetime(best_day).strftime('%d %b %Y')} "
            f"(₹ {best_day_sale:,.0f})"
        )

        st.divider()

        overview_df = pd.DataFrame({

        "Business Metric": [

            "💰 Total Sales",

            "📦 Total Quantity",

            "🧾 Total Bills",

            "💳 Average Bill Value"
        ],

        "Value": [

            f"₹ {total_sales:,.0f}",

            f"{int(total_qty)} Units",

            f"{total_bills} Bills",

            f"₹ {avg_bill:,.0f}"
        ]
    })

    styled_overview = (
        overview_df.style
        .hide(axis="index")
        .set_properties(**{
            "font-size": "14px",
            "padding": "12px",
            "font-weight": "600"
        })
        .set_table_styles([
            {
                "selector": "th",
                "props": [
                    ("background-color", "#1e293b"),
                    ("color", "white"),
                    ("font-size", "14px"),
                    ("padding", "12px")
                ]
            }
        ])
    )

    st.dataframe(
        styled_overview,
        width="stretch",
        height=250
    )

    # ======================================================
    # TAB 2
    # ======================================================
    with tab2:

        st.markdown(
            """
            <div class="report-title">
                👨‍💼 CSO Analytics
            </div>
            """,
            unsafe_allow_html=True
        )

        cso_summary = (

            filtered.groupby("CSO")

            .agg(

                Sales=("Amount", "sum"),

                Qty=("Qty", "sum"),

                Bills=("Bill No", "nunique"),

                Profit=("Actual Profit", "sum"),

                Leakage=("Profit Leakage", "sum")
            )

            .reset_index()
        )

        cso_summary = cso_summary.sort_values(
            "Sales",
            ascending=False
        )

        st.dataframe(

            cso_summary.style.background_gradient(
                cmap="Greens",
                subset=["Sales", "Profit"]
            ).background_gradient(
                cmap="Reds",
                subset=["Leakage"]
            ),

            width="stretch",

            hide_index=True
        )

        st.bar_chart(
            cso_summary.set_index("CSO")
            [["Sales"]]
        )

        st.divider()

        st.subheader(
            "📦 CSO Wise Product Matrix"
        )

        matrix = pd.pivot_table(

            filtered,

            index="CSO",

            columns="Product",

            values="Qty",

            aggfunc="sum",

            fill_value=0
        )

        st.dataframe(

            matrix.style.background_gradient(
                cmap="YlGnBu"
            ),

            width="stretch"
        )
            # ======================================================
    # TAB 3
    # ======================================================
    with tab3:

        st.markdown(
            """
            <div class="report-title">
                📦 Product Analytics
            </div>
            """,
            unsafe_allow_html=True
        )

        product_summary = (

            filtered.groupby("Product")

            .agg(

                Sales=("Amount", "sum"),

                Qty=("Qty", "sum"),

                Profit=("Actual Profit", "sum"),

                Leakage=("Profit Leakage", "sum")
            )

            .reset_index()
        )

        product_summary = product_summary.sort_values(
            "Sales",
            ascending=False
        )

        st.dataframe(

            product_summary.style.background_gradient(
                cmap="Blues",
                subset=["Sales", "Qty"]
            ).background_gradient(
                cmap="Greens",
                subset=["Profit"]
            ).background_gradient(
                cmap="Reds",
                subset=["Leakage"]
            ),

            width="stretch",

            hide_index=True
        )

        c1, c2 = st.columns(2)

        with c1:

            st.subheader(
                "🏆 Top Selling Products"
            )

            top_products = product_summary.head(10)

            st.bar_chart(
                top_products.set_index("Product")
                [["Sales"]]
            )

        with c2:

            st.subheader(
                "📦 Quantity Movement"
            )

            qty_products = product_summary.head(10)

            st.bar_chart(
                qty_products.set_index("Product")
                [["Qty"]]
            )

        st.divider()

        st.subheader(
            "📊 Product Contribution %"
        )

        contribution_df = product_summary.copy()

        contribution_df["Contribution %"] = (

            contribution_df["Sales"]

            /

            contribution_df["Sales"].sum()

        ) * 100

        contribution_df = contribution_df[[

            "Product",

            "Contribution %"
        ]]

        st.dataframe(

            contribution_df.style.background_gradient(
                cmap="PuBuGn"
            ),

            width="stretch",

            hide_index=True
        )

        st.divider()

        st.subheader(
            "🚫 Zero Sale Products"
        )

        all_products = load_products(
            active_only=False
        )

        sold_products = filtered[
            "Product"
        ].astype(str).unique().tolist()

        zero_sale = all_products[

            ~all_products["Product"]

            .astype(str)

            .isin(sold_products)
        ]

        if zero_sale.empty:

            st.success(
                "All products sold"
            )

        else:

            st.dataframe(

                zero_sale,

                width="stretch",

                hide_index=True
            )

    # ======================================================
    # TAB 4
    # ======================================================
    with tab4:

        st.markdown(
            """
            <div class="report-title">
                📈 Trends Dashboard
            </div>
            """,
            unsafe_allow_html=True
        )

        trend_type = st.selectbox(

            "Select Trend Type",

            [
                "Daily",
                "Weekly",
                "Monthly"
            ]
        )

        if trend_type == "Daily":

            trend_df = (

                filtered.groupby("Day")

                ["Amount"]

                .sum()

                .reset_index()
            )

            trend_df.columns = [
                "Period",
                "Sales"
            ]

        elif trend_type == "Weekly":

            trend_df = (

                filtered.groupby("Week")

                ["Amount"]

                .sum()

                .reset_index()
            )

            trend_df.columns = [
                "Period",
                "Sales"
            ]

        else:

            trend_df = (

                filtered.groupby("Month")

                ["Amount"]

                .sum()

                .reset_index()
            )

            trend_df.columns = [
                "Period",
                "Sales"
            ]

        trend_df["Growth %"] = (

            trend_df["Sales"]

            .pct_change()

            * 100

        ).fillna(0)

        st.dataframe(

            trend_df.style.background_gradient(
                cmap="GnBu"
            ),

            width="stretch",

            hide_index=True
        )

        c1, c2 = st.columns(2)

        with c1:

            st.line_chart(
                trend_df.set_index("Period")
                [["Sales"]]
            )

        with c2:

            st.bar_chart(
                trend_df.set_index("Period")
                [["Growth %"]]
            )

    # ======================================================
    # TAB 5
    # ======================================================
    with tab5:

        st.markdown(
            """
            <div class="report-title">
                💰 Profit Analytics
            </div>
            """,
            unsafe_allow_html=True
        )

        profit_summary = (

            filtered.groupby("Product")

            .agg(

                Expected_Profit=(
                    "Expected Profit",
                    "sum"
                ),

                Actual_Profit=(
                    "Actual Profit",
                    "sum"
                ),

                Leakage=(
                    "Profit Leakage",
                    "sum"
                )
            )

            .reset_index()
        )

        profit_summary = profit_summary.sort_values(
            "Actual_Profit",
            ascending=False
        )

        st.dataframe(

            profit_summary.style.background_gradient(
                cmap="Greens",
                subset=["Expected_Profit", "Actual_Profit"]
            ).background_gradient(
                cmap="Reds",
                subset=["Leakage"]
            ),

            width="stretch",

            hide_index=True
        )

        c1, c2 = st.columns(2)

        with c1:

            st.subheader(
                "📈 Product Profitability"
            )

            st.bar_chart(
                profit_summary.set_index("Product")
                [["Actual_Profit"]]
            )

        with c2:

            st.subheader(
                "📉 Leakage Analysis"
            )

            leakage_chart = profit_summary.sort_values(
                "Leakage",
                ascending=False
            )

            st.bar_chart(
                leakage_chart.set_index("Product")
                [["Leakage"]]
            )

        st.divider()

        st.subheader(
            "🚨 Leakage Bills"
        )

        leakage_bills = filtered[
            filtered["Profit Leakage"] > 0
        ][[

            "Bill No",

            "Date",

            "CSO",

            "Product",

            "Qty",

            "PTR",

            "Profit Leakage"
        ]]

        if leakage_bills.empty:

            st.success(
                "No leakage bills found"
            )

        else:

            st.dataframe(

                leakage_bills.style.background_gradient(
                    cmap="Reds",
                    subset=["Profit Leakage"]
                ),

                width="stretch",

                hide_index=True
            )

    # ======================================================
    # TAB 6
    # ======================================================
    with tab6:

        st.markdown(
            """
            <div class="report-title">
                📋 Detailed Sales Explorer
            </div>
            """,
            unsafe_allow_html=True
        )

        detailed_df = filtered.sort_values(
            "Date",
            ascending=False
        )

        detailed_df.index = range(
            1,
            len(detailed_df)+1
        )

        st.dataframe(

            detailed_df.style.background_gradient(
                cmap="Blues",
                subset=["Amount"]
            ).background_gradient(
                cmap="Greens",
                subset=["Actual Profit"]
            ).background_gradient(
                cmap="Reds",
                subset=["Profit Leakage"]
            ),

            width="stretch"
        )

        st.divider()

        csv = detailed_df.to_csv(
            index=False
        )

        st.download_button(

            label="⬇ Download Complete Report",

            data=csv,

            file_name=f"Reports_{datetime.now().strftime('%d%m%Y_%H%M')}.csv",

            mime="text/csv",

            use_container_width=True
        )

# ==========================================================
# END REPORTS MENU
# ==========================================================



# ==========================================================
# PROFIT CENTER
# ==========================================================
elif menu == "Profit Center":

    st.title("💰 Profit Center")

    sales = load_sales()

    if sales.empty:

        st.warning("No sales found.")

        st.stop()

    numeric_cols = [

        "Amount",

        "Expected Profit",

        "Actual Profit",

        "Profit Leakage",

        "Qty",

        "PTR",

        "PTD",

        "Master PTR"
    ]

    for c in numeric_cols:

        if c in sales.columns:

            sales[c] = pd.to_numeric(
                sales[c],
                errors="coerce"
            ).fillna(0)

    sales["OnlyDate"] = pd.to_datetime(
        sales["Date"],
        errors="coerce"
    ).dt.date

    tab1, tab2, tab3 = st.tabs([

        "📦 PTD Management",

        "📊 Profit Dashboard",

        "📉 Leakage Analysis"
    ])

    # ======================================================
    # PTD MANAGEMENT
    # ======================================================
    with tab1:

        st.subheader("📦 PTD Management")

        prod_df = load_products(
            active_only=False
        )

        ptd_df = load_ptd_history()

        c1, c2 = st.columns(2)

        with c1:

            selected_product = st.selectbox(
                "Product",
                prod_df["Product"]
            )

        with c2:

            new_ptd = st.number_input(
                "PTD",
                min_value=0.0,
                step=0.01
            )

        d1, d2 = st.columns(2)

        with d1:

            effective_from = st.date_input(
                "Effective From",
                date.today()
            )

        with d2:

            active_flag = st.checkbox(
                "Active",
                value=True
            )

        if st.button(
            "💾 Save PTD",
            type="primary"
        ):

            # ==================================================
            # VALIDATION
            # ==================================================
            if new_ptd <= 0:

                st.error(
                    "PTD must be greater than 0"
                )

                st.stop()

            existing = ptd_df[

                (ptd_df["Product"] == selected_product)

                &

                (
                    pd.to_datetime(
                        ptd_df["Effective From"]
                    ).dt.date
                    ==
                    effective_from
                )
            ]

            if not existing.empty:

                st.error(
                    "PTD already exists for this date"
                )

                st.stop()

            wb = load_workbook(MASTER_FILE)

            ws = wb["PTD_History"]

            # ==================================================
            # CLOSE OLD ACTIVE
            # ==================================================
            for row in ws.iter_rows(min_row=2):

                if (

                    str(row[0].value).strip()
                    ==
                    str(selected_product).strip()

                    and

                    str(row[4].value).lower()
                    == "true"
                ):

                    row[3].value = (
                        effective_from -
                        timedelta(days=1)
                    )

                    row[4].value = False

            ws.append([

                selected_product,

                new_ptd,

                str(effective_from),

                "",

                active_flag,

                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            ])

            wb.save(MASTER_FILE)

            load_ptd_history.clear()

            migrate_old_profit_data()

            st.success(
                "✅ PTD Saved Successfully"
            )

            st.rerun()

        st.divider()

        st.subheader("📋 PTD History")

        st.dataframe(
            ptd_df,
            use_container_width=True,
            hide_index=True
        )

    # ======================================================
    # PROFIT DASHBOARD
    # ======================================================
    with tab2:

        st.subheader("📊 Profit Dashboard")

        total_sale = sales["Amount"].sum()

        total_expected_profit = sales[
            "Expected Profit"
        ].sum()

        total_actual_profit = sales[
            "Actual Profit"
        ].sum()

        total_leakage = sales[
            "Profit Leakage"
        ].sum()

        profit_percent = 0

        if total_sale > 0:

            profit_percent = (
                total_actual_profit
                /
                total_sale
            ) * 100

        k1, k2, k3, k4 = st.columns(4)

        k1.metric(
            "💰 Total Sale",
            f"Rs {total_sale:,.0f}"
        )

        if total_actual_profit < 0:

            k2.error(
                f"📉 Loss: Rs {abs(total_actual_profit):,.0f}"
            )

        else:

            k2.success(
                f"📈 Profit: Rs {total_actual_profit:,.0f}"
            )

        k3.metric(
            "🎯 Expected Profit",
            f"Rs {total_expected_profit:,.0f}"
        )

        k4.metric(
            "📉 Leakage",
            f"Rs {total_leakage:,.0f}"
        )

        st.success(
            f"💹 Profit %: {profit_percent:.2f}%"
        )

        st.divider()

        # ==================================================
        # PRODUCT PROFIT
        # ==================================================
        st.subheader("📦 Product Wise Profit")

        product_profit = (

            sales.groupby("Product")

            .agg(

                Sale=("Amount", "sum"),

                Actual_Profit=("Actual Profit", "sum"),

                Leakage=("Profit Leakage", "sum")
            )

            .reset_index()
        )

        product_profit = product_profit.sort_values(
            "Actual_Profit",
            ascending=False
        )

        st.dataframe(
            product_profit,
            use_container_width=True,
            hide_index=True
        )

        st.bar_chart(
            product_profit.set_index("Product")[
                "Actual_Profit"
            ]
        )

        st.divider()

        # ==================================================
        # CSO PROFIT
        # ==================================================
        st.subheader("👨‍💼 CSO Wise Profit")

        cso_profit = (

            sales.groupby("CSO")

            .agg(

                Sale=("Amount", "sum"),

                Actual_Profit=("Actual Profit", "sum"),

                Leakage=("Profit Leakage", "sum")
            )

            .reset_index()
        )

        cso_profit = cso_profit.sort_values(
            "Actual_Profit",
            ascending=False
        )

        st.dataframe(
            cso_profit,
            use_container_width=True,
            hide_index=True
        )

        st.bar_chart(
            cso_profit.set_index("CSO")[
                "Actual_Profit"
            ]
        )

    # ======================================================
    # LEAKAGE ANALYSIS
    # ======================================================
    with tab3:

        st.subheader("📉 Profit Leakage Analysis")

        leakage_df = sales[

            sales["Profit Leakage"] > 0

        ].copy()

        leakage_df = leakage_df.sort_values(
            "Profit Leakage",
            ascending=False
        )

        show_cols = [

            "Bill No",

            "Date",

            "CSO",

            "Product",

            "Qty",

            "Master PTR",

            "PTR",

            "Expected Profit",

            "Actual Profit",

            "Profit Leakage"
        ]

        st.dataframe(

            leakage_df[show_cols],

            use_container_width=True,

            hide_index=True
        )

        st.bar_chart(
            leakage_df.groupby("CSO")[
                "Profit Leakage"
            ].sum()
        )

# ==========================================================
# MASTER CONTROL
# ==========================================================
elif menu == "Master Control":

    st.title("⚙️ Master Control")

    prod_df = load_products(
        active_only=False
    )

    cso_df = load_cso(
        active_only=False
    )

    settings_df = load_settings()

    tab1, tab2, tab3 = st.tabs([

        "Products",

        "CSO",

        "Settings"
    ])

    # ======================================================
    # PRODUCTS
    # ======================================================
    with tab1:

        st.subheader("📦 Products")

        edited_prod = st.data_editor(

            prod_df,

            num_rows="dynamic",

            width="stretch"
        )

        if st.button("💾 Save Products"):

            with pd.ExcelWriter(

                MASTER_FILE,

                engine="openpyxl",

                mode="a",

                if_sheet_exists="replace"
            ) as writer:

                edited_prod.to_excel(

                    writer,

                    sheet_name="Products",

                    index=False
                )

            load_products.clear()

            st.success(
                "Products Saved"
            )

            st.rerun()

    # ======================================================
    # CSO
    # ======================================================
    with tab2:

        st.subheader("👤 CSO")

        edited_cso = st.data_editor(

            cso_df,

            num_rows="dynamic",

            width="stretch"
        )

        if st.button("💾 Save CSO"):

            with pd.ExcelWriter(

                MASTER_FILE,

                engine="openpyxl",

                mode="a",

                if_sheet_exists="replace"
            ) as writer:

                edited_cso.to_excel(

                    writer,

                    sheet_name="CSO",

                    index=False
                )

            load_cso.clear()

            st.success(
                "CSO Saved"
            )

            st.rerun()

    # ======================================================
    # SETTINGS
    # ======================================================
    with tab3:

        st.subheader("⚙️ Settings")

        edited_settings = st.data_editor(

            settings_df,

            num_rows="dynamic",

            width="stretch"
        )

        if st.button("💾 Save Settings"):

            with pd.ExcelWriter(

                MASTER_FILE,

                engine="openpyxl",

                mode="a",

                if_sheet_exists="replace"
            ) as writer:

                edited_settings.to_excel(

                    writer,

                    sheet_name="Settings",

                    index=False
                )

            load_settings.clear()

            st.success(
                "Settings Saved"
            )

            st.rerun()

# ==========================================================
# BACKUP CENTER
# ==========================================================
elif menu == "Backup Center":

    st.title("💾 Backup Center")

    st.info(
        "Backup Master + Sales + Ledger files"
    )

    if st.button(
        "📦 Create Backup",
        type="primary"
    ):

        file = create_backup()

        st.success(
            f"Backup Created: {os.path.basename(file)}"
        )

# ==========================================================
# FOOTER
# ==========================================================
st.divider()

st.caption(
    "G.R. Traders | Developed by Rahul Singhal"
)