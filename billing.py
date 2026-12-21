import streamlit as st
import pandas as pd
import os
import zipfile
import base64
import tempfile
import glob
import logging
import traceback
from dashboard import render_dashboard
from advanced_reports import render_advanced_reports
from profit_intelligence import render_profit_intelligence
from print_engine import render_print_controls, render_print_actions, pdf_bytes_from_html
from targets import render_targets, load_health_settings, initialize_targets_file
from whatsapp_free import render_whatsapp_sharing
import json
import hashlib
import secrets
import hmac
import re
import math
import time
import shutil
from contextlib import contextmanager
from logging.handlers import RotatingFileHandler
from datetime import datetime, date, timedelta
from openpyxl import Workbook, load_workbook
from paths import (
    APP_DIR, BASE_DIR, LOG_DIR, MASTER_FILE, SALES_FILE, LEDGER_FILE,
    BACKUP_DIR, MONTHLY_SALES_DIR, BILL_SEQUENCE_FILE, MIGRATION_FLAG,
    MIGRATION_MANIFEST, PROFIT_MIGRATION_FLAG, LEGACY_SALES_BACKUP,
    AUDIT_FILE, BACKUP_STATE_FILE, BILL_SEQUENCE_LOCK, FILE_WRITE_LOCK,
    AUTH_SECRET_FILE, PRINTED_BILLS_DIR, WATERMARK_FILE,
    resolve_saved_pdf_directory,
)

# ==========================================================
# LOGGING SETUP
# ==========================================================
LOG_FILE = os.path.join(LOG_DIR, "billing.log")

logger = logging.getLogger("BillingApp")
logger.setLevel(logging.INFO)

# Rotating file handler (max 5 MB, keep 3 backups)
handler = RotatingFileHandler(LOG_FILE, maxBytes=5*1024*1024, backupCount=3) if not logger.handlers else None
formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(module)s - %(funcName)s - %(message)s')
if handler is not None:
    handler.setFormatter(formatter)
    logger.addHandler(handler)

# Also log to console for development (optional)
# console = logging.StreamHandler()
# console.setLevel(logging.INFO)
# console.setFormatter(formatter)
# logger.addHandler(console)

logger.info("="*60)
logger.info("APPLICATION STARTED")
logger.info("="*60)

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
# All filesystem locations are defined centrally in paths.py. Keeping this
# block preserves the existing initialization sequence and business logic.
AUTH_TOKEN_TTL_HOURS = 24 * 7

os.makedirs(BASE_DIR, exist_ok=True)
os.makedirs(BACKUP_DIR, exist_ok=True)
os.makedirs(MONTHLY_SALES_DIR, exist_ok=True)
initialize_targets_file()

# ==========================================================
# CONSTANTS (to avoid duplication)
# ==========================================================
SALES_COLUMNS = [
    "Bill No", "Date", "CSO", "Product", "Qty", "PTR",
    "Master PTR", "PTD", "Amount", "Expected Profit",
    "Actual Profit", "Profit Leakage", "Discount",
    "Discount Comment", "Sale Type", "Created At"
]

NUMERIC_COLUMNS = [
    "Qty", "PTR", "Master PTR", "PTD", "Amount",
    "Expected Profit", "Actual Profit", "Profit Leakage", "Discount"
]

LEDGER_COLUMNS = [
    "Date", "CSO", "Previous Balance", "Today Sale", "Discount",
    "Outstanding", "Cash Received", "UPI Received", "Total Received",
    "New Balance", "Remarks", "Created At"
]

# ==========================================================
# INITIALIZE FILES
# ==========================================================
def initialize_files():
    try:
        # ---------------- MASTER ----------------
        if not os.path.exists(MASTER_FILE):
            wb = Workbook()
            # PRODUCTS
            ws = wb.active
            ws.title = "Products"
            ws.append(["Product", "PTR", "Category", "Active"])
            # CSO
            ws2 = wb.create_sheet("CSO")
            ws2.append(["CSO Name", "Mobile", "Area", "Active"])
            # SETTINGS
            ws3 = wb.create_sheet("Settings")
            ws3.append(["Key", "Value"])
            ws3.append(["Company Name", "G.R. TRADERS"])
            ws3.append(["Bill Prefix", "GR"])
            ws3.append(["Footer Text", "Thank You...!!!!"])
            # PTD HISTORY
            ws4 = wb.create_sheet("PTD_History")
            ws4.append(["Product", "PTD", "Effective From", "Effective To", "Active", "Created At"])
            wb.save(MASTER_FILE)
            logger.info("Master file created")

        # ---------------- SALES ---------------- (if old file exists, will be migrated later)
        if not os.path.exists(SALES_FILE) and not os.path.exists(MIGRATION_FLAG):
            wb = Workbook()
            ws = wb.active
            ws.title = "Sales"
            ws.append(SALES_COLUMNS)
            wb.save(SALES_FILE)
            logger.info("SalesData.xlsx created (empty legacy store)")

        # ---------------- LEDGER ----------------
        if not os.path.exists(LEDGER_FILE):
            wb = Workbook()
            ws = wb.active
            ws.title = "Ledger"
            ws.append(LEDGER_COLUMNS)
            wb.save(LEDGER_FILE)
            logger.info("Ledger.xlsx created")
    except Exception as e:
        logger.error(f"Failed to initialize files: {e}\n{traceback.format_exc()}")
        st.error(f"Initialization failed: {e}")

initialize_files()

# ==========================================================
# SCHEMA FIX
# ==========================================================
@st.cache_resource(show_spinner=False)
def ensure_master_schema():
    try:
        wb = load_workbook(MASTER_FILE)

        # PRODUCTS
        ws = wb["Products"]
        headers = [c.value for c in ws[1]]
        required_cols = ["Product", "PTR", "Category", "Active"]
        for col in required_cols:
            if col not in headers:
                ws.cell(row=1, column=len(headers)+1, value=col)
                headers.append(col)

        # CSO
        ws = wb["CSO"]
        headers = [c.value for c in ws[1]]
        required_cols = ["CSO Name", "Mobile", "Area", "Active"]
        for col in required_cols:
            if col not in headers:
                ws.cell(row=1, column=len(headers)+1, value=col)
                headers.append(col)

        # SETTINGS
        if "Settings" not in wb.sheetnames:
            ws = wb.create_sheet("Settings")
            ws.append(["Key", "Value"])
            ws.append(["Company Name", "G.R. TRADERS"])
            ws.append(["Bill Prefix", "GR"])
            ws.append(["Footer Text", "Thank You...!!!!"])

        # PTD HISTORY
        if "PTD_History" not in wb.sheetnames:
            ws = wb.create_sheet("PTD_History")
            ws.append(["Product", "PTD", "Effective From", "Effective To", "Active", "Created At"])
        else:
            ws = wb["PTD_History"]
            headers = [c.value for c in ws[1]]
            required_cols = ["Product", "PTD", "Effective From", "Effective To", "Active", "Created At"]
            for col in required_cols:
                if col not in headers:
                    ws.cell(row=1, column=len(headers)+1, value=col)
                    headers.append(col)

        # USERS / LOGIN
        if "Users" not in wb.sheetnames:
            ws = wb.create_sheet("Users")
            ws.append(["Username", "Password Hash", "Salt", "Role", "Active", "Permissions", "Created At", "Last Login"])

        # APPEARANCE
        if "Appearance" not in wb.sheetnames:
            ws = wb.create_sheet("Appearance")
            ws.append(["Key", "Value"])
            defaults = {
                "Primary Color":"#1F4E78", "Accent Color":"#2E75B6", "Background Color":"#F7F9FC",
                "Card Background":"#FFFFFF", "Text Color":"#1F2937", "Muted Text":"#6B7280",
                "Border Color":"#D1D5DB", "Success Color":"#16A34A", "Warning Color":"#D97706",
                "Error Color":"#DC2626", "Info Color":"#2563EB", "Auto Backup Enabled":"TRUE",
                "Backup Retention":"10"
            }
            for k,v in defaults.items(): ws.append([k,v])

        # CATEGORY COLORS
        if "Category_Colors" not in wb.sheetnames:
            ws = wb.create_sheet("Category_Colors")
            ws.append(["Category", "Color"])

        # PRINT SETTINGS
        if "Print_Settings" not in wb.sheetnames:
            ws = wb.create_sheet("Print_Settings")
            ws.append(["Key", "Value"])
            print_defaults = {
                "Show Company Name":"TRUE", "Show Bill No":"TRUE", "Show CSO":"TRUE",
                "Show Date":"TRUE", "Show PTR":"TRUE", "Show Quantity":"TRUE",
                "Show Amount":"TRUE", "Show Gross Total":"TRUE", "Show Discount":"TRUE",
                "Show Discount Reason":"TRUE", "Show Previous Balance":"TRUE",
                "Show New Balance":"FALSE", "Show Comments":"FALSE",
                "Show Accounts Department":"TRUE", "Show Footer":"TRUE",
                "Show Watermark":"TRUE", "Show Zero Quantity Products":"FALSE",
                "Page Size":"A4", "Orientation":"Portrait", "Font Size":"10",
                "Company Font Size":"24", "Header Background":"#D8EEF7",
                "Table Header Background":"#D8EEF7", "Highlight Background":"#FFF200",
                "Border Color":"#000000", "Footer Font Size":"10"
            }
            for k,v in print_defaults.items(): ws.append([k,v])

        wb.save(MASTER_FILE)
        logger.info("Master schema verified/updated")
    except Exception as e:
        logger.error(f"ensure_master_schema failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to update master schema: {e}")

ensure_master_schema()

# ==========================================================
# CORE SAFETY / AUTH / AUDIT UTILITIES
# ==========================================================
@contextmanager
def file_lock(lock_path, timeout=30, stale_after=300):
    """Cross-process lock with PID/timestamp metadata and stale-lock recovery."""
    start = time.time()
    acquired = False
    while time.time() - start < timeout:
        try:
            fd = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_RDWR)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(json.dumps({"pid": os.getpid(), "created": time.time()}))
                f.flush(); os.fsync(f.fileno())
            acquired = True
            break
        except FileExistsError:
            try:
                age = time.time() - os.path.getmtime(lock_path)
                if age > stale_after:
                    os.remove(lock_path)
                    logger.warning(f"Removed stale lock: {lock_path} (age={age:.0f}s)")
                    continue
            except FileNotFoundError:
                continue
            except Exception as e:
                logger.warning(f"Could not inspect lock {lock_path}: {e}")
            time.sleep(0.15)
    if not acquired:
        raise TimeoutError(f"Could not acquire lock: {os.path.basename(lock_path)} after {timeout}s")
    try:
        yield
    finally:
        try:
            os.remove(lock_path)
        except FileNotFoundError:
            pass


def atomic_write_text(path, text):
    directory = os.path.dirname(path) or "."
    fd, tmp = tempfile.mkstemp(prefix=".__tmp_", dir=directory, text=True)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 240000).hex()
    return digest, salt


def verify_password(password, stored_hash, salt):
    digest, _ = hash_password(password, salt)
    return secrets.compare_digest(digest, str(stored_hash))


def default_permissions():
    return {
        "Home": True,
        "Daily Billing": True,
        "Bill Search & Edit": True,
        "Ledger": True,
        "Reports": True,
        "Profit Center": True,
        "Profit Intelligence": True,
        "Targets": True,
        "WhatsApp Sharing": True,
        "Target Management": False,
        "Backup Center": False,
        "Create Bill": True,
        "Edit Bill": True,
        "Delete Bill": False,
        "Ledger Entry": True,
        "PTD Management": False,
    }


def admin_permissions():
    p = default_permissions()
    for k in p: p[k] = True
    return p


def load_users_raw():
    try:
        if not os.path.exists(MASTER_FILE): return pd.DataFrame(columns=["Username","Password Hash","Salt","Role","Active","Permissions","Created At","Last Login"])
        wb = load_workbook(MASTER_FILE, read_only=True, data_only=True)
        if "Users" not in wb.sheetnames:
            wb.close(); return pd.DataFrame(columns=["Username","Password Hash","Salt","Role","Active","Permissions","Created At","Last Login"])
        wb.close()
        return pd.read_excel(MASTER_FILE, sheet_name="Users").fillna("")
    except Exception as e:
        logger.error(f"load_users_raw failed: {e}\n{traceback.format_exc()}")
        return pd.DataFrame(columns=["Username","Password Hash","Salt","Role","Active","Permissions","Created At","Last Login"])


def save_users(df):
    with file_lock(FILE_WRITE_LOCK):
        with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name="Users", index=False)
    st.cache_data.clear()


def get_user(username):
    df = load_users_raw()
    if df.empty: return None
    m = df[df["Username"].astype(str).str.lower() == str(username).strip().lower()]
    return None if m.empty else m.iloc[0].to_dict()


def has_users():
    df = load_users_raw()
    return not df.empty


def authenticate(username, password):
    user = get_user(username)
    if not user or not bool(normalize_active(pd.Series([user.get("Active", True)])).iloc[0]):
        return None
    if not verify_password(password, user.get("Password Hash", ""), user.get("Salt", "")):
        return None
    try:
        df = load_users_raw()
        idx = df.index[df["Username"].astype(str).str.lower() == str(username).strip().lower()]
        if len(idx):
            df.loc[idx[0], "Last Login"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            save_users(df)
    except Exception as e:
        logger.warning(f"Could not update last login: {e}")
    return user


def _get_auth_secret():
    """Load/create a persistent server-side secret used to sign login tokens."""
    try:
        if os.path.exists(AUTH_SECRET_FILE):
            with open(AUTH_SECRET_FILE, "rb") as f:
                secret = f.read()
            if secret:
                return secret
        secret = secrets.token_bytes(32)
        with file_lock(FILE_WRITE_LOCK):
            if os.path.exists(AUTH_SECRET_FILE):
                with open(AUTH_SECRET_FILE, "rb") as f:
                    return f.read()
            fd, tmp = tempfile.mkstemp(prefix=".__auth_", dir=BASE_DIR)
            try:
                with os.fdopen(fd, "wb") as f:
                    f.write(secret); f.flush(); os.fsync(f.fileno())
                os.replace(tmp, AUTH_SECRET_FILE)
            finally:
                if os.path.exists(tmp): os.remove(tmp)
        return secret
    except Exception as e:
        logger.error(f"Could not load auth secret: {e}")
        return None

def _make_auth_token(user):
    secret = _get_auth_secret()
    if not secret: return ""
    payload = {
        "u": str(user.get("Username", "")),
        "h": hashlib.sha256(str(user.get("Password Hash", "")).encode()).hexdigest()[:16],
        "e": int(datetime.now().timestamp()) + AUTH_TOKEN_TTL_HOURS * 3600
    }
    raw = base64.urlsafe_b64encode(json.dumps(payload, separators=(",", ":")).encode()).decode().rstrip("=")
    sig = hmac.new(secret, raw.encode(), hashlib.sha256).hexdigest()
    return raw + "." + sig

def _restore_auth_from_query():
    """Restore authentication after Streamlit reconnect/refresh using a signed URL token."""
    if st.session_state.get("auth_user"): return True
    try:
        token = st.query_params.get("auth", "")
        if not token or "." not in token: return False
        raw, sig = token.rsplit(".", 1)
        secret = _get_auth_secret()
        expected = hmac.new(secret, raw.encode(), hashlib.sha256).hexdigest() if secret else ""
        if not secret or not hmac.compare_digest(sig, expected):
            st.query_params.pop("auth", None); return False
        padded = raw + "=" * (-len(raw) % 4)
        payload = json.loads(base64.urlsafe_b64decode(padded.encode()).decode())
        if int(payload.get("e", 0)) < int(datetime.now().timestamp()):
            st.query_params.pop("auth", None); return False
        user = get_user(payload.get("u", ""))
        if not user or not bool(normalize_active(pd.Series([user.get("Active", True)])).iloc[0]):
            st.query_params.pop("auth", None); return False
        current_hash = hashlib.sha256(str(user.get("Password Hash", "")).encode()).hexdigest()[:16]
        if not hmac.compare_digest(current_hash, str(payload.get("h", ""))):
            st.query_params.pop("auth", None); return False
        st.session_state.auth_user = user
        return True
    except Exception as e:
        logger.warning(f"Could not restore login session: {e}")
        try: st.query_params.pop("auth", None)
        except Exception: pass
        return False

def current_user():
    return st.session_state.get("auth_user")


def is_admin():
    u = current_user()
    return bool(u and str(u.get("Role", "")).lower() == "admin")


def permissions_for_user():
    u = current_user()
    if not u: return {}
    if str(u.get("Role", "")).lower() == "admin": return admin_permissions()
    defaults = default_permissions()
    try:
        raw = u.get("Permissions", "{}")
        p = json.loads(raw) if raw else {}
        if not isinstance(p, dict):
            p = {}
        # Backward-compatible permission migration: users created before
        # Home was introduced automatically receive Home access. Existing
        # explicit permissions are preserved unchanged.
        for key, value in defaults.items():
            if key not in p:
                p[key] = value
        return p
    except Exception:
        return defaults


def can(permission):
    return bool(permissions_for_user().get(permission, False))


def audit(action, module="", bill_no="", details="", status="SUCCESS"):
    """Append an auditable event without making audit failure break business operations."""
    try:
        columns = ["Timestamp","Username","Role","Action","Module","Bill No","Details","Status"]
        row = [datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
               str((current_user() or {}).get("Username", "SYSTEM")),
               str((current_user() or {}).get("Role", "SYSTEM")),
               action, module, bill_no, str(details)[:2000], status]
        with file_lock(FILE_WRITE_LOCK):
            if os.path.exists(AUDIT_FILE):
                try: df = pd.read_excel(AUDIT_FILE)
                except Exception: df = pd.DataFrame(columns=columns)
            else: df = pd.DataFrame(columns=columns)
            df = pd.concat([df, pd.DataFrame([row], columns=columns)], ignore_index=True)
            df.to_excel(AUDIT_FILE, index=False)
    except Exception as e:
        logger.error(f"Audit failed: {e}")


def save_setting_value(key, value):
    df = load_settings().copy()
    if df.empty or "Key" not in df.columns:
        df = pd.DataFrame(columns=["Key","Value"])
    m = df["Key"].astype(str) == str(key)
    if m.any(): df.loc[m, "Value"] = value
    else: df.loc[len(df)] = [key, value]
    with file_lock(FILE_WRITE_LOCK):
        with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name="Settings", index=False)
    load_settings.clear()


@st.cache_data(ttl=60, show_spinner=False)
def load_appearance():
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name="Appearance").fillna("")
        return dict(zip(df["Key"].astype(str), df["Value"].astype(str)))
    except Exception:
        return {}


def apply_appearance():
    a = load_appearance()
    primary = a.get("Primary Color", "#1F4E78")
    accent = a.get("Accent Color", "#2E75B6")
    bg = a.get("Background Color", "#F7F9FC")
    card = a.get("Card Background", "#FFFFFF")
    text = a.get("Text Color", "#1F2937")
    border = a.get("Border Color", "#D1D5DB")
    st.markdown(f"""<style>
    :root {{ --gr-primary:{primary}; --gr-accent:{accent}; }}
    .stApp {{ background:{bg}; color:{text}; }}
    [data-testid="stMetric"] {{ background:linear-gradient(145deg,{card} 0%,#eef4ff 58%,#dbeafe 100%); border:1px solid {border}; border-radius:18px; padding:17px 18px; box-shadow:0 11px 24px rgba(15,23,42,.15), inset 0 1px 0 rgba(255,255,255,.95), inset 0 -7px 15px rgba(15,23,42,.035); min-height:118px; overflow:visible; position:relative; }}
    [data-testid="stMetric"]::before {{ content:""; position:absolute; right:-30px; top:-38px; width:105px; height:105px; border-radius:50%; background:radial-gradient(circle,rgba(255,255,255,.72),rgba(255,255,255,0) 68%); pointer-events:none; }}
    [data-testid="stMetricLabel"] {{ white-space:normal !important; overflow:visible !important; text-overflow:clip !important; overflow-wrap:anywhere !important; line-height:1.25 !important; }}
    [data-testid="stMetricValue"] {{ white-space:normal !important; overflow:visible !important; overflow-wrap:anywhere !important; word-break:break-word !important; text-overflow:clip !important; line-height:1.08 !important; font-size:clamp(1.25rem,2.1vw,2rem) !important; }}
    [data-testid="stMetricDelta"] {{ white-space:normal !important; overflow:visible !important; overflow-wrap:anywhere !important; }}
    [data-testid="stMetricDelta"] {{ white-space:normal !important; overflow-wrap:anywhere !important; }}
    .stButton>button[kind="primary"] {{ background:{primary}; border-color:{primary}; }}
    </style>""", unsafe_allow_html=True)


def ensure_initial_admin():
    """First-run setup: no default password is embedded in source code."""
    if has_users(): return True
    st.title("🔐 G.R. TRADERS — Initial Administrator Setup")
    st.info("No user account exists yet. Create the first Administrator account to continue.")
    with st.form("initial_admin_setup"):
        u = st.text_input("Administrator Username", value="admin")
        p1 = st.text_input("Password", type="password")
        p2 = st.text_input("Confirm Password", type="password")
        ok = st.form_submit_button("Create Administrator", type="primary", use_container_width=True)
    if ok:
        if not u.strip() or len(p1) < 8:
            st.error("Username is required and password must be at least 8 characters.")
        elif p1 != p2:
            st.error("Passwords do not match.")
        else:
            h, salt = hash_password(p1)
            df = pd.DataFrame([[u.strip(),h,salt,"Admin",True,json.dumps(admin_permissions()),datetime.now().strftime("%Y-%m-%d %H:%M:%S"),""]],
                              columns=["Username","Password Hash","Salt","Role","Active","Permissions","Created At","Last Login"])
            save_users(df); audit("CREATE_ADMIN","Authentication",details="Initial administrator created")
            st.success("Administrator created. Please log in.")
            st.rerun()
    return False


def login_screen():
    apply_appearance()
    if not ensure_initial_admin(): return False
    st.title("🔐 G.R. TRADERS")
    st.subheader("Sign in")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary", use_container_width=True)
    if submitted:
        user = authenticate(username, password)
        if user:
            st.session_state.auth_user = user
            token = _make_auth_token(user)
            if token: st.query_params["auth"] = token
            audit("LOGIN","Authentication",details="Successful login")
            st.rerun()
        else:
            audit("LOGIN_FAILED","Authentication",details=f"Username: {username}",status="FAILED")
            st.error("Invalid username/password or inactive account.")
    return False


def logout():
    u = current_user()
    if u: audit("LOGOUT","Authentication",details="User logged out")
    for k in ["auth_user"]: st.session_state.pop(k, None)
    try: st.query_params.pop("auth", None)
    except Exception: pass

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
@st.cache_data(ttl=60, show_spinner=False)
def load_products(active_only=True):
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name="Products").fillna("")
        if "Active" not in df.columns:
            df["Active"] = True
        df["Active"] = normalize_active(df["Active"])
        if active_only:
            df = df[df["Active"] == True]
        return df.reset_index(drop=True)
    except Exception as e:
        logger.error(f"load_products failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to load products: {e}")
        return pd.DataFrame()

@st.cache_data(ttl=60, show_spinner=False)
def load_cso(active_only=True):
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name="CSO").fillna("")
        if "Active" not in df.columns:
            df["Active"] = True
        df["Active"] = normalize_active(df["Active"])
        if active_only:
            df = df[df["Active"] == True]
        return df.reset_index(drop=True)
    except Exception as e:
        logger.error(f"load_cso failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to load CSO: {e}")
        return pd.DataFrame()

@st.cache_data(ttl=60, show_spinner=False)
def load_settings():
    try:
        return pd.read_excel(MASTER_FILE, sheet_name="Settings").fillna("")
    except Exception as e:
        logger.error(f"load_settings failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to load settings: {e}")
        return pd.DataFrame()

@st.cache_data(ttl=60, show_spinner=False)
def load_category_colors():
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name="Category_Colors").fillna("")
        if "Category" not in df.columns or "Color" not in df.columns:
            return {}
        return {str(r["Category"]).strip(): str(r["Color"]).strip() for _, r in df.iterrows() if str(r["Category"]).strip()}
    except Exception:
        return {}

@st.cache_data(ttl=5)
def load_ptd_history():
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name="PTD_History").fillna("")
        if "Active" not in df.columns:
            df["Active"] = True
        df["Active"] = normalize_active(df["Active"])
        return df.reset_index(drop=True)
    except Exception as e:
        logger.error(f"load_ptd_history failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to load PTD history: {e}")
        return pd.DataFrame(columns=["Product", "PTD", "Effective From", "Effective To", "Active", "Created At"])

# ---------- LEDGER LOAD ----------
@st.cache_data(ttl=30, show_spinner=False)
def load_ledger():
    try:
        if not os.path.exists(LEDGER_FILE):
            return pd.DataFrame()
        df = pd.read_excel(LEDGER_FILE)
        if df.empty:
            return df
        # Normalize ledger dates/timestamps immediately. Excel may contain a
        # mixture of datetime cells and text timestamps from older versions.
        if "Date" in df.columns:
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        if "Created At" in df.columns:
            df["Created At"] = pd.to_datetime(df["Created At"], errors="coerce")
        else:
            # Older ledgers may not have Created At. Use Date as a safe fallback
            # so sorting never compares datetime objects with strings.
            df["Created At"] = df.get("Date", pd.NaT)
        for c in ["Amount", "New Balance"]:
            if c in df.columns:
                df[c] = pd.to_numeric(df[c], errors="coerce")
        return df
    except Exception as e:
        logger.error(f"load_ledger failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to load ledger: {e}")
        return pd.DataFrame()

# ==========================================================
# SALES FILE HELPER FUNCTIONS (to reduce duplication)
# ==========================================================
def normalize_sales_dataframe(df):
    """Ensure all SALES_COLUMNS exist, convert numerics, parse dates."""
    if df.empty:
        return pd.DataFrame(columns=SALES_COLUMNS)
    # Add missing columns
    for col in SALES_COLUMNS:
        if col not in df.columns:
            if col in NUMERIC_COLUMNS:
                df[col] = 0
            else:
                df[col] = ""
    # Convert numeric columns
    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    # Parse dates/timestamps. Created At is normalized because Excel can return
    # a mixture of native datetimes and text values, which otherwise breaks
    # sort_values/groupby operations.
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    if "Created At" in df.columns:
        df["Created At"] = pd.to_datetime(df["Created At"], errors="coerce")
    # Existing historical bills are retail unless explicitly marked otherwise.
    if "Sale Type" in df.columns:
        df["Sale Type"] = df["Sale Type"].fillna("").astype(str).str.strip().replace({"": "Retail"})
    # Return only SALES_COLUMNS in order
    return df[SALES_COLUMNS]

def read_sales_file(filepath):
    """Read and normalize a sales Excel file. Returns empty DataFrame if file missing or error."""
    try:
        if not os.path.exists(filepath):
            return pd.DataFrame(columns=SALES_COLUMNS)
        df = pd.read_excel(filepath)
        return normalize_sales_dataframe(df)
    except Exception as e:
        logger.error(f"read_sales_file({filepath}) failed: {e}\n{traceback.format_exc()}")
        st.error(f"Error reading sales file: {e}")
        return pd.DataFrame(columns=SALES_COLUMNS)

def write_sales_file(df, filepath):
    """Write a normalized sales DataFrame to an Excel file."""
    try:
        df.to_excel(filepath, index=False)
        logger.info(f"Sales data written to {filepath}")
    except Exception as e:
        logger.error(f"write_sales_file({filepath}) failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to write sales data: {e}")
        raise

# ==========================================================
# MONTHLY SALES HELPERS
# ==========================================================
def get_monthly_file(date_obj):
    """Return path to monthly sales file for given date."""
    return os.path.join(MONTHLY_SALES_DIR, f"Sales_{date_obj.year}_{date_obj.month:02d}.xlsx")

def load_monthly_sales(date_obj):
    """Load sales data for a specific month (date_obj can be date/datetime)."""
    return read_sales_file(get_monthly_file(date_obj))

def load_sales_range(start_date, end_date):
    """Load all monthly sales files covering the requested dates, then filter exact dates.
    This deliberately derives the month list from the first day of each month so dates such as
    31-Aug cannot accidentally skip the following month when Python normalizes month lengths.
    """
    try:
        start_date = pd.to_datetime(start_date).date()
        end_date = pd.to_datetime(end_date).date()
    except Exception:
        return pd.DataFrame(columns=SALES_COLUMNS)
    if start_date > end_date:
        return pd.DataFrame(columns=SALES_COLUMNS)

    cur = date(start_date.year, start_date.month, 1)
    last = date(end_date.year, end_date.month, 1)
    dfs = []
    while cur <= last:
        df = load_monthly_sales(cur)
        if not df.empty:
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
            df = df.dropna(subset=["Date"])
            if not df.empty:
                df = df[(df["Date"].dt.date >= start_date) & (df["Date"].dt.date <= end_date)]
                if not df.empty: dfs.append(df)
        if cur.month == 12:
            cur = date(cur.year + 1, 1, 1)
        else:
            cur = date(cur.year, cur.month + 1, 1)

    if not dfs:
        return pd.DataFrame(columns=SALES_COLUMNS)
    result = pd.concat(dfs, ignore_index=True)
    result["Date"] = pd.to_datetime(result["Date"], errors="coerce")
    return result.sort_values(["Date", "Bill No", "Product"], kind="stable").reset_index(drop=True)

# ---------- BACKWARD COMPATIBILITY / MIGRATION ----------
def _sales_signature(df):
    d = normalize_sales_dataframe(df.copy())
    if d.empty: return {"rows":0,"bills":0,"qty":0.0,"amount":0.0}
    return {"rows":int(len(d)),"bills":int(d["Bill No"].astype(str).nunique()),
            "qty":float(d["Qty"].sum()),"amount":float(d["Amount"].sum())}

def _sales_signatures_match(a, b, tolerance=0.01):
    sa, sb = _sales_signature(a), _sales_signature(b)
    return (sa["rows"] == sb["rows"] and sa["bills"] == sb["bills"] and
            math.isclose(sa["qty"], sb["qty"], abs_tol=tolerance, rel_tol=0.0) and
            math.isclose(sa["amount"], sb["amount"], abs_tol=tolerance, rel_tol=0.0))


def _read_all_monthly_raw():
    dfs=[]
    for f in sorted(glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx"))):
        d=read_sales_file(f)
        if not d.empty: dfs.append(d)
    return pd.concat(dfs,ignore_index=True) if dfs else pd.DataFrame(columns=SALES_COLUMNS)


def _validate_sales_dataset(df, label="sales"):
    problems=[]
    d=normalize_sales_dataframe(df.copy())
    if d.empty: return problems
    if d["Bill No"].isna().any(): problems.append(f"{label}: Bill No contains NaN")
    if d["Bill No"].astype(str).str.strip().eq("").any(): problems.append(f"{label}: blank Bill No")
    if d["Date"].isna().any(): problems.append(f"{label}: invalid Date rows={int(d['Date'].isna().sum())}")
    dup=d["Bill No"].astype(str).duplicated(keep=False)
    # Multiple product rows per bill are valid; duplicate bill numbers across rows are expected.
    # Validate unique bill->date/month consistency instead.
    if d.loc[~d["Date"].isna()].groupby(d["Bill No"].astype(str))["Date"].apply(lambda x: x.dt.to_period("M").nunique()).gt(1).any():
        problems.append(f"{label}: a bill spans multiple months")
    return problems


def _write_staged_months(df, staging_dir):
    os.makedirs(staging_dir, exist_ok=True)
    d=normalize_sales_dataframe(df.copy())
    if d.empty: return
    d=d.dropna(subset=["Date"]).copy()
    for (y,m), g in d.groupby([d["Date"].dt.year,d["Date"].dt.month]):
        path=os.path.join(staging_dir,f"Sales_{int(y)}_{int(m):02d}.xlsx")
        g.to_excel(path,index=False)


def _highest_bill_sequence(df):
    best=0
    if df.empty: return 0
    for x in df["Bill No"].astype(str):
        m=re.search(r"(\d+)\s*$",x)
        if m:
            try: best=max(best,int(m.group(1)))
            except: pass
    return best


def _migrate_old_sales_locked():
    """One-time, atomic legacy migration. Never destroys the source before verification."""
    if os.path.exists(MIGRATION_FLAG):
        return True
    if not os.path.exists(SALES_FILE):
        atomic_write_text(MIGRATION_FLAG,"completed\n")
        return True
    staging=os.path.join(BASE_DIR,".migration_staging")
    backup_stage=os.path.join(BASE_DIR,".migration_backup")
    try:
        if os.path.exists(staging): shutil.rmtree(staging)
        if os.path.exists(backup_stage): shutil.rmtree(backup_stage)
        os.makedirs(staging,exist_ok=True)
        legacy=read_sales_file(SALES_FILE)
        if legacy.empty:
            # Empty legacy file is safe to archive, but do not delete the source.
            shutil.copy2(SALES_FILE, LEGACY_SALES_BACKUP)
            manifest={"status":"completed","rows":0,"bills":0,"migration_date":datetime.now().isoformat(),"validation":"passed"}
            atomic_write_text(MIGRATION_MANIFEST,json.dumps(manifest,indent=2))
            atomic_write_text(MIGRATION_FLAG,"completed\n")
            return True
        legacy["Date"]=pd.to_datetime(legacy["Date"],errors="coerce")
        problems=_validate_sales_dataset(legacy,"legacy")
        if problems: raise ValueError("; ".join(problems))
        _write_staged_months(legacy,staging)
        staged_parts=[]
        for f in sorted(glob.glob(os.path.join(staging,"Sales_*.xlsx"))):
            staged_parts.append(read_sales_file(f))
        staged=pd.concat(staged_parts,ignore_index=True) if staged_parts else pd.DataFrame(columns=SALES_COLUMNS)
        if not _sales_signatures_match(staged, legacy):
            raise ValueError(f"Migration validation mismatch: legacy={_sales_signature(legacy)}, staged={_sales_signature(staged)}")
        problems=_validate_sales_dataset(staged,"staged")
        if problems: raise ValueError("; ".join(problems))
        # Ensure existing monthly store, if any, is not silently mixed with legacy source.
        existing=_read_all_monthly_raw()
        if not existing.empty and not _sales_signatures_match(existing, legacy):
            raise ValueError("MonthlySales already contains different data; refusing to overwrite it automatically.")
        # Backup current monthly state, then install staged state.
        os.makedirs(backup_stage,exist_ok=True)
        for f in glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx")):
            shutil.copy2(f,os.path.join(backup_stage,os.path.basename(f)))
        for f in glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx")):
            os.remove(f)
        for f in glob.glob(os.path.join(staging,"Sales_*.xlsx")):
            os.replace(f,os.path.join(MONTHLY_SALES_DIR,os.path.basename(f)))
        installed=_read_all_monthly_raw()
        if not _sales_signatures_match(installed, legacy):
            # Rollback production monthly store.
            for f in glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx")): os.remove(f)
            for f in glob.glob(os.path.join(backup_stage,"Sales_*.xlsx")): shutil.copy2(f,os.path.join(MONTHLY_SALES_DIR,os.path.basename(f)))
            raise ValueError("Post-commit verification failed; monthly data was rolled back.")
        seq=_highest_bill_sequence(legacy)
        atomic_write_text(BILL_SEQUENCE_FILE,str(seq))
        # Preserve the original source before finalizing.
        shutil.copy2(SALES_FILE,LEGACY_SALES_BACKUP)
        manifest={"status":"completed","migration_date":datetime.now().isoformat(),"source_signature":_sales_signature(legacy),"installed_signature":_sales_signature(installed),"highest_bill_sequence":seq,"validation":"passed"}
        atomic_write_text(MIGRATION_MANIFEST,json.dumps(manifest,indent=2))
        atomic_write_text(MIGRATION_FLAG,"completed\n")
        # Only after every verification/manifest write succeeds is legacy file removed from live path.
        try: os.remove(SALES_FILE)
        except FileNotFoundError: pass
        return True
    except Exception as e:
        logger.error(f"Migration failed: {e}\n{traceback.format_exc()}")
        try:
            if os.path.exists(backup_stage):
                for f in glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx")): os.remove(f)
                for f in glob.glob(os.path.join(backup_stage,"Sales_*.xlsx")): shutil.copy2(f,os.path.join(MONTHLY_SALES_DIR,os.path.basename(f)))
        except Exception: pass
        st.error(f"❌ Migration was NOT completed: {e}\n\nYour legacy SalesData.xlsx was preserved. Do not create or delete sales files manually; fix the reported issue and run the application again.")
        return False

def migrate_old_sales():
    with file_lock(FILE_WRITE_LOCK, timeout=120):
        return _migrate_old_sales_locked()

migration_ok = migrate_old_sales()
if not migration_ok:
    st.stop()

# ---------- MAIN load_sales() (loads all monthly files) ----------
@st.cache_data(ttl=30, show_spinner=False)
def load_sales():
    """Load all sales from all monthly files (for search & edit)."""
    all_files = glob.glob(os.path.join(MONTHLY_SALES_DIR, "Sales_*.xlsx"))
    dfs = []
    for file in all_files:
        df = read_sales_file(file)
        if not df.empty:
            dfs.append(df)
    if dfs:
        return pd.concat(dfs, ignore_index=True)
    else:
        return pd.DataFrame(columns=SALES_COLUMNS)

# ==========================================================
# BILL SEQUENCE
# ==========================================================
def get_bill_sequence():
    try:
        if os.path.exists(BILL_SEQUENCE_FILE):
            with open(BILL_SEQUENCE_FILE,'r',encoding='utf-8') as f:
                v=f.read().strip(); return int(v) if v else 0
        sales=load_sales() if 'load_sales' in globals() else pd.DataFrame()
        seq=_highest_bill_sequence(sales)
        atomic_write_text(BILL_SEQUENCE_FILE,str(seq))
        return seq
    except Exception as e:
        logger.error(f"get_bill_sequence failed: {e}\n{traceback.format_exc()}")
        return 0

def update_bill_sequence(new_seq):
    atomic_write_text(BILL_SEQUENCE_FILE,str(int(new_seq)))

# ==========================================================
# SETTINGS FETCH
# ==========================================================
def get_setting(key, default=""):
    try:
        df = load_settings()
        row = df[df["Key"] == key]
        if row.empty:
            return default
        return str(row["Value"].iloc[0])
    except Exception as e:
        logger.error(f"get_setting({key}) failed: {e}\n{traceback.format_exc()}")
        return default

# ==========================================================
# GET PTD FOR DATE (cached)
# ==========================================================
@st.cache_data(ttl=300)
def get_ptd(product, bill_date):
    try:
        ptd_df = load_ptd_history()
        if ptd_df.empty:
            return 0
        df = ptd_df[ptd_df["Product"].astype(str).str.strip() == str(product).strip()].copy()
        if df.empty:
            return 0
        df["Effective From"] = pd.to_datetime(df["Effective From"], errors='coerce')
        df["Effective To"] = pd.to_datetime(df["Effective To"], errors='coerce')
        bill_date = pd.to_datetime(bill_date)
        valid_df = df[
            (df["Effective From"] <= bill_date) &
            (
                (df["Effective To"].isna()) |
                (df["Effective To"] == "") |
                (df["Effective To"] >= bill_date)
            )
        ]
        if valid_df.empty:
            return 0
        valid_df = valid_df.sort_values("Effective From", ascending=False)
        return float(valid_df.iloc[0]["PTD"])
    except Exception as e:
        logger.error(f"get_ptd({product}, {bill_date}) failed: {e}\n{traceback.format_exc()}")
        return 0

# ==========================================================
# SAVE FUNCTIONS (modified for monthly files)
# ==========================================================
def overwrite_sales(df):
    """Transactionally rebuild all monthly sales files; restores prior state on ANY failure."""
    staging=os.path.join(BASE_DIR,".sales_write_staging")
    old=os.path.join(BASE_DIR,".sales_write_old")
    with file_lock(FILE_WRITE_LOCK, timeout=120):
        try:
            d=normalize_sales_dataframe(df.copy())
            if d.empty: raise ValueError("Sales dataset cannot be empty for overwrite_sales")
            if d["Date"].isna().any(): raise ValueError("Cannot save sales with invalid dates")
            problems=_validate_sales_dataset(d,"sales")
            if problems: raise ValueError("; ".join(problems))
            if os.path.exists(staging): shutil.rmtree(staging)
            if os.path.exists(old): shutil.rmtree(old)
            os.makedirs(staging); os.makedirs(old)
            _write_staged_months(d,staging)
            current=glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx"))
            for f in current: shutil.copy2(f,os.path.join(old,os.path.basename(f)))
            try:
                for f in current: os.remove(f)
                for f in glob.glob(os.path.join(staging,"Sales_*.xlsx")):
                    os.replace(f,os.path.join(MONTHLY_SALES_DIR,os.path.basename(f)))
                verify=_read_all_monthly_raw()
                if not _sales_signatures_match(verify,d):
                    raise ValueError("Sales write verification failed")
            except Exception:
                # Restore the exact previous production state, including the empty state.
                for f in glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx")):
                    try: os.remove(f)
                    except Exception: pass
                for f in glob.glob(os.path.join(old,"Sales_*.xlsx")):
                    shutil.copy2(f,os.path.join(MONTHLY_SALES_DIR,os.path.basename(f)))
                raise
            finally:
                shutil.rmtree(old,ignore_errors=True); shutil.rmtree(staging,ignore_errors=True)
            st.cache_data.clear(); logger.info("overwrite_sales completed")
            return True
        except Exception as e:
            logger.error(f"overwrite_sales failed: {e}\n{traceback.format_exc()}")
            st.error(f"Failed to overwrite sales data: {e}")
            raise

def append_sales(rows):
    """Append a bill to its month file only; do not rebuild the entire sales history."""
    if not rows:
        return
    try:
        new_df = normalize_sales_dataframe(pd.DataFrame(rows, columns=SALES_COLUMNS))
        if new_df["Date"].isna().any():
            raise ValueError("Invalid bill date")
        months = new_df["Date"].dt.to_period("M").unique()
        if len(months) != 1:
            raise ValueError("A single bill cannot contain rows from multiple months")
        bill_ids = set(new_df["Bill No"].astype(str))
        bill_date = pd.to_datetime(new_df["Date"].iloc[0]).date()
        target = get_monthly_file(bill_date)

        with file_lock(FILE_WRITE_LOCK, timeout=120):
            existing_month = read_sales_file(target)
            duplicates = set(existing_month["Bill No"].astype(str)) & bill_ids if not existing_month.empty else set()
            if duplicates:
                raise ValueError(f"Duplicate bill number(s): {', '.join(sorted(duplicates))}")
            combined = pd.concat([existing_month, new_df], ignore_index=True)
            problems = _validate_sales_dataset(combined, "monthly sales")
            if problems:
                raise ValueError("; ".join(problems))
            fd, tmp = tempfile.mkstemp(prefix=".__sales_append_", suffix=".xlsx", dir=MONTHLY_SALES_DIR)
            os.close(fd)
            try:
                combined.to_excel(tmp, index=False, engine="openpyxl")
                verify = read_sales_file(tmp)
                if not _sales_signatures_match(verify, combined):
                    raise ValueError("Monthly sales append verification failed")
                os.replace(tmp, target)
            finally:
                if os.path.exists(tmp):
                    try:
                        os.remove(tmp)
                    except OSError:
                        pass
        st.cache_data.clear()
        logger.info(f"append_sales: added {len(rows)} rows to {os.path.basename(target)}")
    except Exception as e:
        logger.error(f"append_sales failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to append sales: {e}")
        raise

# ==========================================================
# APPEND LEDGER
# ==========================================================
def append_ledger(row):
    try:
        with file_lock(FILE_WRITE_LOCK, timeout=120):
            if os.path.exists(LEDGER_FILE):
                df = load_ledger()
            else:
                df = pd.DataFrame(columns=LEDGER_COLUMNS)
            new_df = pd.DataFrame([row], columns=LEDGER_COLUMNS)
            final_df = pd.concat([df, new_df], ignore_index=True)
            fd, tmp = tempfile.mkstemp(prefix=".__ledger_", suffix=".xlsx", dir=os.path.dirname(LEDGER_FILE) or ".")
            os.close(fd)
            try:
                final_df.to_excel(tmp, index=False, engine="openpyxl")
                os.replace(tmp, LEDGER_FILE)
            finally:
                if os.path.exists(tmp):
                    try: os.remove(tmp)
                    except OSError: pass
        st.cache_data.clear()
        logger.info(f"Ledger updated for CSO {row[1]}")
    except Exception as e:
        logger.error(f"append_ledger failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to update ledger: {e}")
        raise

# ==========================================================
# BACKUP (includes monthly files)
# ==========================================================
def verify_backup(zip_path):
    try:
        with zipfile.ZipFile(zip_path,"r") as z:
            bad=z.testzip()
            if bad: return False,f"Corrupt ZIP member: {bad}"
            names=z.namelist()
            if not names: return False,"Backup ZIP is empty"
            with tempfile.TemporaryDirectory() as td:
                z.extractall(td)
                for name in names:
                    if name.lower().endswith(".xlsx"):
                        fp=os.path.join(td,name)
                        wb=load_workbook(fp,read_only=True,data_only=True)
                        wb.close()
        return True,"verified"
    except Exception as e: return False,str(e)


def create_backup():
    try:
        os.makedirs(BACKUP_DIR,exist_ok=True)
        now=datetime.now().strftime("%d%m%Y_%H%M%S")
        final=os.path.join(BACKUP_DIR,f"Backup_{now}.zip")
        fd, temp = tempfile.mkstemp(prefix=".__backup_", suffix=".zip", dir=os.path.dirname(final) or ".")
        os.close(fd)
        with zipfile.ZipFile(temp,"w",zipfile.ZIP_DEFLATED) as z:
            for path,arc in [(MASTER_FILE,"Master.xlsx"),(LEDGER_FILE,"Ledger.xlsx"),(AUDIT_FILE,"AuditLog.xlsx"),(BILL_SEQUENCE_FILE,"bill_sequence.txt"),(MIGRATION_MANIFEST,"migration_manifest.json")]:
                if os.path.exists(path): z.write(path,arc)
            for f in glob.glob(os.path.join(MONTHLY_SALES_DIR,"Sales_*.xlsx")): z.write(f,os.path.join("MonthlySales",os.path.basename(f)))
            if os.path.exists(LEGACY_SALES_BACKUP): z.write(LEGACY_SALES_BACKUP,"SalesData_legacy_backup.xlsx")
        os.replace(temp,final)
        ok,msg=verify_backup(final)
        if not ok:
            try: os.remove(final)
            except: pass
            raise ValueError(f"Backup verification failed: {msg}")
        atomic_write_text(BACKUP_STATE_FILE,json.dumps({"last_verified":datetime.now().isoformat(),"file":final},indent=2))
        logger.info(f"Verified backup created: {final}"); audit("BACKUP_CREATED","Backup Center",details=os.path.basename(final))
        # Retention
        try:
            keep=max(1,int(get_setting("Backup Retention","10")))
            backups=sorted(glob.glob(os.path.join(BACKUP_DIR,"Backup_*.zip")),key=os.path.getmtime,reverse=True)
            for old in backups[keep:]:
                try: os.remove(old)
                except: pass
        except Exception: pass
        return final
    except Exception as e:
        logger.error(f"create_backup failed: {e}\n{traceback.format_exc()}"); return None


def automatic_verified_backup():
    """Check daily backup at most once per browser session.
    The persistent state/file existence check remains authoritative; session state
    prevents this check (and any backup creation) from running on every widget rerun.
    """
    today_key = date.today().isoformat()
    if st.session_state.get("_auto_backup_checked_date") == today_key:
        return
    st.session_state["_auto_backup_checked_date"] = today_key
    try:
        if str(get_setting("Auto Backup Enabled","TRUE")).upper() not in ("TRUE","YES","1"): return
        state={}
        if os.path.exists(BACKUP_STATE_FILE):
            try:
                with open(BACKUP_STATE_FILE, encoding="utf-8") as fh: state=json.load(fh)
            except Exception: state={}
        last=state.get("last_verified","")
        backup_file=state.get("file")
        if last and str(last)[:10] == today_key and backup_file and os.path.exists(backup_file): return
        create_backup()
    except Exception as e: logger.error(f"automatic_verified_backup failed: {e}")

# ==========================================================
# BILL NUMBER (using sequence)
# ==========================================================
def generate_bill_no():
    prefix=get_setting("Bill Prefix","GR").strip() or "GR"
    with file_lock(BILL_SEQUENCE_LOCK):
        # BILL_SEQUENCE_LOCK serializes allocation. Avoid scanning every historical
        # monthly workbook for each new bill; append_sales validates the target month.
        seq = get_bill_sequence() + 1
        candidate = f"{prefix}-{str(seq).zfill(5)}"
        update_bill_sequence(seq)
        audit("GENERATE_BILL_NUMBER","Daily Billing",bill_no=candidate)
        return candidate

# ==========================================================
# DELETE BILL (improved - search all monthly files)
# ==========================================================
def _clear_all_monthly_sales_transactionally():
    """Atomically clear the monthly sales store with rollback-safe directory replacement.

    We never delete individual sales files before the replacement state is ready. The
    current directory is first renamed to a same-volume recovery directory, an empty
    monthly directory is created, and only after that succeeds is the old directory
    removed. Any failure before commit restores the original directory.
    """
    old=os.path.join(BASE_DIR,".sales_empty_old")
    with file_lock(FILE_WRITE_LOCK):
        if not os.path.isdir(MONTHLY_SALES_DIR):
            os.makedirs(MONTHLY_SALES_DIR,exist_ok=True)
            return True
        shutil.rmtree(old,ignore_errors=True)
        moved=False
        try:
            # Same-volume rename is the safest commit primitive available on Windows.
            os.replace(MONTHLY_SALES_DIR, old)
            moved=True
            os.makedirs(MONTHLY_SALES_DIR,exist_ok=True)
            # Commit point: the new empty directory exists and is usable.
            test_path=os.path.join(MONTHLY_SALES_DIR,".write_test")
            with open(test_path,"w",encoding="utf-8") as fh: fh.write("ok")
            os.remove(test_path)
            shutil.rmtree(old,ignore_errors=True)
            return True
        except Exception:
            # Remove only the incomplete replacement and restore the intact old store.
            try:
                if os.path.isdir(MONTHLY_SALES_DIR): shutil.rmtree(MONTHLY_SALES_DIR,ignore_errors=True)
            finally:
                if moved and os.path.isdir(old):
                    os.replace(old, MONTHLY_SALES_DIR)
            raise

def delete_bill(bill_no):
    """Delete a bill by bill number using the same full-dataset transactional writer as edits."""
    try:
        bill_no_str=str(bill_no)
        sales=load_sales()
        if sales.empty or not (sales["Bill No"].astype(str)==bill_no_str).any():
            st.warning(f"Bill {bill_no} not found.")
            return False
        remaining=sales[sales["Bill No"].astype(str)!=bill_no_str].copy()
        overwrite_sales(remaining) if not remaining.empty else _clear_all_monthly_sales_transactionally()
        st.cache_data.clear()
        audit("DELETE_BILL","Bill Search & Edit",bill_no=bill_no_str)
        logger.info(f"Bill {bill_no} deleted successfully.")
        st.success(f"✅ Bill {bill_no} deleted.")
        return True
    except Exception as e:
        logger.error(f"delete_bill failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to delete bill: {e}")
        raise

# ==========================================================
# GET LAST MANUAL BALANCE
# ==========================================================
@st.cache_data(ttl=30, show_spinner=False)
def get_last_balance(cso_name):
    try:
        if not os.path.exists(LEDGER_FILE):
            return None
        ledger = pd.read_excel(LEDGER_FILE)
        if ledger.empty:
            return None
        ledger = ledger[ledger["CSO"].astype(str) == str(cso_name)]
        if ledger.empty:
            return None
        ledger["Created At"] = pd.to_datetime(ledger.get("Created At"), errors="coerce")
        if ledger["Created At"].isna().all() and "Date" in ledger.columns:
            ledger["Created At"] = pd.to_datetime(ledger["Date"], errors="coerce")
        ledger = ledger.sort_values("Created At", na_position="first")
        last_row = ledger.iloc[-1]
        balance = last_row["New Balance"]
        if pd.isna(balance):
            return None
        balance = float(balance)
        if balance <= 0:
            return None
        return balance
    except Exception as e:
        logger.error(f"get_last_balance for {cso_name} failed: {e}\n{traceback.format_exc()}")
        return None

# ==========================================================
# MIGRATE OLD SALES PROFIT DATA
# ==========================================================
def migrate_old_profit_data():
    """One-time repair of legacy profit columns. Never rescan all sales on every rerun."""
    if os.path.exists(PROFIT_MIGRATION_FLAG):
        return True
    try:
        sales = load_sales()
        if sales.empty:
            atomic_write_text(PROFIT_MIGRATION_FLAG, "completed\n")
            return True
        changed = False
        products_df = load_products(active_only=False)
        ptr_map = dict(zip(products_df["Product"], products_df["PTR"]))
        for idx in sales.index:
            ptd = pd.to_numeric(sales.at[idx, "PTD"], errors='coerce')
            if pd.isna(ptd) or ptd == 0:
                product = sales.at[idx, "Product"]
                bill_date = sales.at[idx, "Date"]
                qty = pd.to_numeric(sales.at[idx, "Qty"], errors='coerce')
                actual_ptr = pd.to_numeric(sales.at[idx, "PTR"], errors='coerce')
                master_ptr = ptr_map.get(product, actual_ptr)
                ptd = get_ptd(product, bill_date)
                expected_profit = (master_ptr - ptd) * qty
                actual_profit = (actual_ptr - ptd) * qty
                leakage = expected_profit - actual_profit
                sales.at[idx, "Master PTR"] = master_ptr
                sales.at[idx, "PTD"] = ptd
                sales.at[idx, "Expected Profit"] = expected_profit
                sales.at[idx, "Actual Profit"] = actual_profit
                sales.at[idx, "Profit Leakage"] = leakage
                changed = True
        if changed:
            overwrite_sales(sales)
            logger.info("Old profit data migration completed")
        atomic_write_text(PROFIT_MIGRATION_FLAG, "completed\n")
        return True
    except Exception as e:
        logger.error(f"migrate_old_profit_data failed: {e}\n{traceback.format_exc()}")
        st.error(f"Profit data migration failed: {e}")

migrate_old_profit_data()

# ==========================================================
# PRINT SETTINGS
# ==========================================================
@st.cache_data(ttl=60, show_spinner=False)
def load_print_settings():
    defaults = {
        "Show Company Name":"TRUE", "Show Bill No":"TRUE", "Show CSO":"TRUE",
        "Show Date":"TRUE", "Show PTR":"TRUE", "Show Quantity":"TRUE",
        "Show Amount":"TRUE", "Show Gross Total":"TRUE", "Show Discount":"TRUE",
        "Show Discount Reason":"TRUE", "Show Previous Balance":"TRUE",
        "Show New Balance":"FALSE", "Show Comments":"FALSE",
        "Show Accounts Department":"TRUE", "Show Footer":"TRUE",
        "Show Watermark":"TRUE", "Show Zero Quantity Products":"FALSE",
        "Page Size":"A4", "Orientation":"Portrait", "Font Size":"10",
        "Company Font Size":"24", "Header Background":"#D8EEF7",
        "Table Header Background":"#D8EEF7", "Highlight Background":"#FFF200",
        "Border Color":"#000000", "Footer Font Size":"10",
        "Border Width":"1", "Table Border Width":"1", "Box Border Width":"1",
        "Cell Padding":"3", "Table Header Padding":"3", "Section Gap":"5",
        "Company Padding":"6", "Box Padding":"4", "Box Value Height":"32",
        "Comments Height":"55", "Accounts Height":"65", "Product Table Width":"72",
        "Side Panel Width":"28", "Product Column Width":"58", "PTR Column Width":"12",
        "Qty Column Width":"10", "Amount Column Width":"20", "Company Radius":"0",
        "Box Radius":"0", "Table Radius":"0",
        "PDF Save Directory":PRINTED_BILLS_DIR,
        "PDF Filename Template":"Bill_{bill_no}_{date}.pdf"
    }
    try:
        df=pd.read_excel(MASTER_FILE,sheet_name="Print_Settings").fillna("")
        vals=dict(zip(df["Key"].astype(str),df["Value"].astype(str)))
        defaults.update(vals)
    except Exception as e:
        logger.warning(f"load_print_settings failed: {e}")
    # A saved absolute path may refer to the folder's previous location.
    # Keep valid custom paths; otherwise fall back to the portable local folder.
    defaults["PDF Save Directory"] = resolve_saved_pdf_directory(
        defaults.get("PDF Save Directory", PRINTED_BILLS_DIR)
    )
    return defaults

def print_bool(settings,key):
    return str(settings.get(key,"TRUE")).upper() in ("TRUE","YES","1","ON")

@st.cache_data(ttl=3600, show_spinner=False)
def _load_watermark_b64(watermark_path):
    try:
        if not watermark_path or not os.path.exists(watermark_path): return ""
        with open(watermark_path, "rb") as f:
            return base64.b64encode(f.read()).decode()
    except Exception as e:
        logger.warning(f"Could not load watermark: {e}")
        return ""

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
    previous_balance=None,
    open_browser=True,
    return_html=False,
    settings_override=None,
    print_mode="full"
):
    """Generate the configured print layout. Can either open the browser or return HTML for live preview."""
    try:
        company = get_setting("Company Name", "G.R. TRADERS")
        footer = get_setting("Footer Text", "Thank You...!!!")
        final_amount = gross_amount - discount_amount
        prod_df = load_products(active_only=False)
        ps = settings_override.copy() if settings_override is not None else load_print_settings()

        page_size = ps.get("Page Size", "A4")
        orientation = ps.get("Orientation", "Portrait").lower()
        font_size = int(float(ps.get("Font Size", "10")))
        company_font_size = int(float(ps.get("Company Font Size", "24")))
        footer_font_size = int(float(ps.get("Footer Font Size", "10")))
        border_color = ps.get("Border Color", "#000000")
        header_bg = ps.get("Header Background", "#D8EEF7")
        table_header_bg = ps.get("Table Header Background", "#D8EEF7")
        highlight_bg = ps.get("Highlight Background", "#FFF200")
        border_width = float(ps.get("Border Width", "1"))
        table_border_width = float(ps.get("Table Border Width", "1"))
        box_border_width = float(ps.get("Box Border Width", "1"))
        cell_padding = float(ps.get("Cell Padding", "3"))
        header_padding = float(ps.get("Table Header Padding", "3"))
        section_gap = float(ps.get("Section Gap", "5"))
        company_padding = float(ps.get("Company Padding", "6"))
        box_padding = float(ps.get("Box Padding", "4"))
        box_value_height = float(ps.get("Box Value Height", "32"))
        comments_height = float(ps.get("Comments Height", "55"))
        accounts_height = float(ps.get("Accounts Height", "65"))
        product_width = float(ps.get("Product Table Width", "72"))
        side_width = float(ps.get("Side Panel Width", "28"))
        product_col = float(ps.get("Product Column Width", "58"))
        ptr_col = float(ps.get("PTR Column Width", "12"))
        qty_col = float(ps.get("Qty Column Width", "10"))
        amount_col = float(ps.get("Amount Column Width", "20"))
        company_radius = float(ps.get("Company Radius", "0"))
        box_radius = float(ps.get("Box Radius", "0"))
        table_radius = float(ps.get("Table Radius", "0"))

        watermark_path = WATERMARK_FILE
        watermark_b64 = _load_watermark_b64(watermark_path) if print_bool(ps, "Show Watermark") else ""

        # Rows may be [product, qty, ptr, amount] for legacy/retail calls or
        # [product, qty, ptr, amount, sale_type] for mixed retail/wholesale bills.
        normalized_rows = []
        for r in rows:
            sale_type = str(r[4]).strip() if len(r) >= 5 and r[4] else "Retail"
            normalized_rows.append({
                "product": str(r[0]).strip(),
                "qty": int(float(r[1])),
                "ptr": float(r[2]),
                "amt": float(r[3]),
                "sale_type": sale_type if sale_type in ("Retail", "Wholesale") else "Retail"
            })

        retail_map = {r["product"]: r for r in normalized_rows if r["sale_type"] == "Retail"}
        wholesale_lines = [r for r in normalized_rows if r["sale_type"] == "Wholesale" and r["qty"] > 0]

        # Retail table keeps the established format. Full mode includes zero-sale
        # master products; sold-only mode prints only sold retail products.
        if print_mode == "sold_only":
            retail_products = list(retail_map.keys())
        else:
            retail_products = [str(r["Product"]).strip() for _, r in prod_df.iterrows()]
            for pname in retail_map:
                if pname not in retail_products:
                    retail_products.append(pname)

        def build_table_rows(products, row_map, allow_zero=False):
            body = ""
            for pname in products:
                master_row = prod_df[prod_df["Product"].astype(str).str.strip() == pname]
                default_ptr = float(master_row.iloc[0]["PTR"]) if not master_row.empty and pd.notna(master_row.iloc[0]["PTR"]) else 0
                rr = row_map.get(pname)
                qty = int(rr["qty"]) if rr else 0
                ptr = float(rr["ptr"]) if rr else default_ptr
                amt = float(rr["amt"]) if rr else 0
                if qty == 0 and not allow_zero:
                    continue
                cells = [f"<td>{pname}</td>"]
                if print_bool(ps, "Show PTR"):
                    cells.append(f'<td align="center">{ptr:,.0f}</td>')
                if print_bool(ps, "Show Quantity"):
                    cells.append(f'<td align="center">{qty}</td>')
                if print_bool(ps, "Show Amount"):
                    cells.append(f'<td align="right">{amt:,.0f}</td>')
                body += "<tr>" + "".join(cells) + "</tr>"
            return body

        header_cells = [f'<th width="{product_col}%">Products</th>']
        if print_bool(ps, "Show PTR"): header_cells.append(f'<th width="{ptr_col}%">PTR</th>')
        if print_bool(ps, "Show Quantity"): header_cells.append(f'<th width="{qty_col}%">Qty</th>')
        if print_bool(ps, "Show Amount"): header_cells.append(f'<th width="{amount_col}%">Amount</th>')
        product_header = "".join(header_cells)

        retail_body_rows = build_table_rows(retail_products, retail_map, allow_zero=(print_mode != "sold_only"))
        wholesale_body_rows = ""
        if wholesale_lines:
            wholesale_products = []
            wholesale_map = {}
            for rr in wholesale_lines:
                wholesale_products.append(rr["product"])
                wholesale_map[rr["product"]] = rr
            wholesale_body_rows = build_table_rows(wholesale_products, wholesale_map, allow_zero=False)

        def table_html(title, body, total_qty_value, total_amount_value, total_label="Gross Total"):
            if not body:
                return ""
            gross_cells = []
            if print_bool(ps, "Show Gross Total"):
                show_qty = print_bool(ps, "Show Quantity")
                show_amt = print_bool(ps, "Show Amount")
                label_span = 1 + int(print_bool(ps, "Show PTR"))
                if not show_qty and not show_amt:
                    label_span = 1
                elif show_qty and show_amt:
                    label_span = 2 + int(print_bool(ps, "Show PTR"))
                gross_cells.append(f'<td colspan="{label_span}" align="right"><b>{total_label}</b></td>')
                if show_qty:
                    gross_cells.append(f'<td align="center"><b>{int(total_qty_value)}</b></td>')
                if show_amt:
                    gross_cells.append(f'<td align="right"><b>{total_amount_value:,.0f}</b></td>')
            gross = "<tr>" + "".join(gross_cells) + "</tr>" if gross_cells else ""
            title_html = f'<div class="sale-title">{title}</div>' if title else ""
            return f'<div class="sale-section">{title_html}<table><tr>{product_header}</tr>{body}{gross}</table></div>'

        retail_qty = sum(r["qty"] for r in retail_map.values())
        retail_amt = sum(r["amt"] for r in retail_map.values())
        wholesale_qty = sum(r["qty"] for r in wholesale_lines)
        wholesale_amt = sum(r["amt"] for r in wholesale_lines)
        retail_table_html = table_html("", retail_body_rows, retail_qty, retail_amt, "Gross Total")
        wholesale_table_html = table_html("Wholesale Price Items", wholesale_body_rows, wholesale_qty, wholesale_amt, "Wholesale Total")

        company_html = f'<div class="company">{company}</div>' if print_bool(ps, "Show Company Name") else ""
        meta_cells = []
        if print_bool(ps, "Show Bill No"): meta_cells.append(f'<td>Bill No: {bill_no}</td>')
        if print_bool(ps, "Show CSO"): meta_cells.append(f'<td align="center">CSO: {cso}</td>')
        if print_bool(ps, "Show Date"): meta_cells.append(f'<td align="right">Date: {bill_date}</td>')
        meta_html = f'<table class="top"><tr>{"".join(meta_cells)}</tr></table>' if meta_cells else ""

        side_boxes = ""
        if print_bool(ps, "Show Discount"):
            reason_html = f'<div class="comment"><b>Reason:</b><br>{discount_comment if discount_comment else "-"}</div>' if print_bool(ps, "Show Discount Reason") else ""
            side_boxes += f'<div class="box"><div class="head">Discount</div><div class="val"><b>Rs {discount_amount:,.0f}</b></div>{reason_html}</div>'
        side_boxes += f'<div class="box"><div class="head">Total Value</div><div class="val"><b>Rs {final_amount:,.0f}</b></div></div>'
        if print_bool(ps, "Show Previous Balance"):
            prev = f'<b>Rs {previous_balance:,.0f}</b>' if previous_balance not in [None, 0] else ""
            side_boxes += f'<div class="box"><div class="head">Previous Balance</div><div class="val">{prev}</div></div>'
        if print_bool(ps, "Show New Balance"):
            side_boxes += '<div class="box"><div class="head">New Balance</div><div class="val"></div></div>'
        if print_bool(ps, "Show Comments"):
            side_boxes += '<div class="box"><div class="head">Comments</div><div class="comment"></div></div>'
        if print_bool(ps, "Show Accounts Department"):
            side_boxes += '<div class="box"><div class="head">Accounts Department</div><div class="accounts_box"></div></div>'
        footer_html = f'<div class="footer">{footer}</div>' if print_bool(ps, "Show Footer") else ""

        html = f"""
        <html><head><style>
        @page {{ size:{page_size} {orientation}; margin:5mm; }}
        body {{ font-family:Arial; margin:0; padding:0; font-size:{font_size}px; position:relative; }}
        body::before {{ content:""; position:fixed; top:20%; left:15%; width:70%; height:70%;
            background:url("data:image/png;base64,{watermark_b64}") no-repeat center; background-size:contain;
            opacity:0.05; z-index:-1; }}
        .company {{ text-align:center; font-size:{company_font_size}px; font-weight:bold;
            border:{border_width}px solid {border_color}; padding:{company_padding}px; background:{header_bg}; margin-bottom:{section_gap}px; border-radius:{company_radius}px; }}
        table {{ width:100%; border-collapse:collapse; border-radius:{table_radius}px; overflow:hidden; }}
        .sale-section {{ margin-bottom:{section_gap}px; }}
        .sale-title {{ background:{header_bg}; border:{table_border_width}px solid {border_color}; border-bottom:0; padding:{header_padding}px 6px; font-weight:bold; font-size:{font_size}px; }}
        td, th {{ border:{table_border_width}px solid {border_color}; padding:{cell_padding}px 5px; }}
        th {{ background:{table_header_bg}; font-size:{font_size}px; padding:{header_padding}px 5px; }}
        .top td {{ background:{highlight_bg}; font-weight:bold; font-size:{font_size}px; }}
        .box {{ border:{box_border_width}px solid {border_color}; margin-bottom:{section_gap}px; border-radius:{box_radius}px; overflow:hidden; }}
        .head {{ background:{header_bg}; font-weight:bold; padding:{box_padding}px; font-size:{font_size}px; border-bottom:{box_border_width}px solid {border_color}; }}
        .val {{ min-height:{box_value_height}px; padding:{box_padding}px; text-align:center; font-size:{font_size+2}px; }}
        .comment {{ min-height:{comments_height}px; padding:{box_padding}px; font-size:{font_size}px; }}
        .accounts_box {{ height:{accounts_height}px; }}
        .footer {{ text-align:center; margin-top:4px; font-size:{footer_font_size}px; font-weight:bold; }}
        </style></head><body>
        {company_html}
        {meta_html}
        <div style="display:flex; gap:{section_gap}px; margin-top:{section_gap}px; align-items:flex-start;">
            <div style="width:{product_width}%;">{retail_table_html}{wholesale_table_html}</div>
            <div style="width:{side_width}%;">{side_boxes}</div>
        </div>
        {footer_html}
        </body></html>
        """

        if return_html:
            return html
        # Build the alternate compact version once so the operator can choose
        # Full Bill or Sold Items Only without another application preview.
        sold_html = html if print_mode == "sold_only" else print_bill_html(
            bill_no, bill_date, cso, rows, total_qty, gross_amount,
            discount_amount, discount_comment, previous_balance,
            open_browser=False, return_html=True, settings_override=settings_override,
            print_mode="sold_only"
        )
        full_html = html if print_mode == "full" else print_bill_html(
            bill_no, bill_date, cso, rows, total_qty, gross_amount,
            discount_amount, discount_comment, previous_balance,
            open_browser=False, return_html=True, settings_override=settings_override,
            print_mode="full"
        )
        render_print_actions(
            st, full_html, bill_no,
            pdf_save_dir=ps.get("PDF Save Directory", PRINTED_BILLS_DIR),
            filename_template=ps.get("PDF Filename Template", "Bill_{bill_no}_{date}.pdf"),
            bill_date=bill_date, sold_only_html=sold_html, selected_mode=print_mode
        )
        audit("PRINT_BILL", "Bill Search & Edit", bill_no=bill_no)
        return html
    except Exception as e:
        logger.error(f"print_bill_html failed: {e}\n{traceback.format_exc()}")
        st.error(f"Failed to open print window: {e}")

# ==========================================================
# AUTHENTICATION GATE
# ==========================================================
if "auth_user" not in st.session_state:
    _restore_auth_from_query()
if "auth_user" not in st.session_state:
    login_screen()
    st.stop()

apply_appearance()
automatic_verified_backup()

# ==========================================================
# SIDEBAR
# ==========================================================
st.sidebar.title("📋 G.R. Traders")
u = current_user() or {}
st.sidebar.caption(f"👤 {u.get('Username','')} · {u.get('Role','')}")
if st.sidebar.button("🚪 Logout", use_container_width=True):
    logout(); st.rerun()
all_menus=["Home","Daily Billing","Bill Search & Edit","Ledger","Reports","Profit Center","Profit Intelligence","Targets","WhatsApp Sharing"]
menu_options=[m for m in all_menus if can(m)]
if is_admin(): menu_options += ["Master Control","Backup Center"]
elif can("Backup Center"): menu_options += ["Backup Center"]
if not menu_options:
    st.error("Your account has no menu permissions. Ask an Administrator to update your access.")
    st.stop()
default_menu=st.session_state.pop('force_menu', None)
menu=st.sidebar.radio('Select Menu',menu_options,index=(menu_options.index(default_menu) if default_menu in menu_options else 0))

# ==========================================================
# MENU HANDLING
# ==========================================================
if menu == "Home":
    try:
        render_dashboard(st, load_sales(), load_products=load_products, load_cso=load_cso)
        if st.session_state.pop('home_open_editor', False):
            st.session_state['open_bill_from_home'] = st.session_state.get('open_bill_from_home')
            st.session_state['force_menu'] = 'Bill Search & Edit'
            st.rerun()
    except Exception as e:
        st.error(f"Dashboard error: {e}")

elif menu == "Daily Billing":
    st.title("💼 Daily Billing")
    if "save_lock" not in st.session_state:
        st.session_state.save_lock = False

    refresh_col, status_col = st.columns([1, 5])
    with refresh_col:
        if st.button("↻ Refresh Billing", key="refresh_daily_billing", use_container_width=True):
            # Streamlit runs synchronously within this session. A visible button means
            # no save handler is currently executing, so a stale lock can be cleared.
            st.session_state.save_lock = False
            st.cache_data.clear()
            st.rerun()
    with status_col:
        st.caption("Reloads master data and balances while preserving the entries currently on screen.")

    try:
        cso_df = load_cso(active_only=True)
        prod_df = load_products(active_only=True)
        if cso_df.empty or prod_df.empty:
            st.warning("Master data missing")
            st.stop()
    except Exception as e:
        st.error(f"Error loading master data: {e}")
        st.stop()

    col1, col2 = st.columns([2,1])
    with col1:
        cso = st.selectbox("👤 Select CSO", cso_df["CSO Name"])
    with col2:
        bill_date = st.date_input("📅 Date", date.today(), key="billing_date")
    st.divider()

    previous_balance = get_last_balance(cso)
    bal1, bal2 = st.columns(2)
    with bal1:
        if previous_balance not in [None, 0]:
            st.info(f"📒 Previous Balance: Rs {previous_balance:,.0f}")
        else:
            st.info("📒 Previous Balance: -")
    with bal2:
        st.info("📒 Ledger balance is maintained separately")
    st.divider()

    # ------------------------------------------------------
    # RETAIL PRODUCTS — existing workflow remains unchanged.
    # ------------------------------------------------------
    st.subheader("🛒 Retail Sale")
    st.caption("Normal products use the Master PTR and the product's buying price (PTD).")
    h1, h2, h3, h4 = st.columns([5,2,2,2])
    h1.markdown("**Product**")
    h2.markdown("**Qty**")
    h3.markdown("**PTR**")
    h4.markdown("**Amount**")
    st.markdown("---")

    rows = []
    total_qty = 0
    total_amount = 0
    total_expected_profit = 0
    total_actual_profit = 0
    total_leakage = 0
    retail_products_in_bill = set()

    for i, row in prod_df.iterrows():
        product = str(row["Product"]).strip()
        master_ptr = float(row["PTR"]) if pd.notna(row["PTR"]) else 0

        c1, c2, c3, c4 = st.columns([5,2,2,2])
        with c1:
            st.markdown(f"<div style='padding-top:6px'>{product}</div>", unsafe_allow_html=True)
        with c2:
            qty = st.number_input(" ", min_value=0, step=1, key=f"qty_{i}", label_visibility="collapsed")
        with c3:
            rate = st.number_input(" ", min_value=0.0, value=float(master_ptr), step=0.01, key=f"ptr_{i}", label_visibility="collapsed")
        amt = qty * rate
        with c4:
            st.markdown(f"<div style='padding-top:6px'><b>{amt:,.0f}</b></div>", unsafe_allow_html=True)

        if qty > 0:
            if product in retail_products_in_bill:
                st.error(f"Duplicate retail product detected: {product}")
                continue
            retail_products_in_bill.add(product)
            ptd = get_ptd(product, bill_date)
            expected_profit = (master_ptr - ptd) * qty
            actual_profit = (rate - ptd) * qty
            leakage = expected_profit - actual_profit
            rows.append([product, qty, rate, amt, master_ptr, ptd, expected_profit, actual_profit, leakage, "Retail"])
            total_qty += qty
            total_amount += amt
            total_expected_profit += expected_profit
            total_actual_profit += actual_profit
            total_leakage += leakage

    # ------------------------------------------------------
    # WHOLESALE ADD-ON ROWS
    # Same bill, same product can appear again. Only PTR changes;
    # PTD is always taken automatically from the product master/history.
    # ------------------------------------------------------
    if "wholesale_rows" not in st.session_state:
        st.session_state.wholesale_rows = 0
    wcol1, wcol2 = st.columns([3,1])
    with wcol1:
        st.markdown("### 🔵 Wholesale Items")
        st.caption("Use this only when a product on this bill is sold at a wholesale price. PTD remains unchanged.")
    with wcol2:
        if st.button("＋ Add Wholesale Item", use_container_width=True, key="add_wholesale_item"):
            st.session_state.wholesale_rows += 1
            st.rerun()

    wholesale_rows = []
    wholesale_products = prod_df["Product"].astype(str).str.strip().tolist()
    for j in range(st.session_state.wholesale_rows):
        c1,c2,c3,c4,c5 = st.columns([4.5,1.5,2,1.5,1.5])
        with c1:
            wp = st.selectbox("Product", [""] + wholesale_products, key=f"wholesale_product_{j}")
        with c2:
            wqty = st.number_input("Qty", min_value=0, step=1, key=f"wholesale_qty_{j}")
        master_ptr = 0.0
        if wp:
            m = prod_df[prod_df["Product"].astype(str).str.strip() == wp]
            if not m.empty and pd.notna(m.iloc[0]["PTR"]):
                master_ptr = float(m.iloc[0]["PTR"])
        with c3:
            wholesale_price = st.number_input("Wholesale Price", min_value=0.0, step=0.01, key=f"wholesale_ptr_{j}")
        with c4:
            st.markdown(f"**PTD**<br>₹ {get_ptd(wp, bill_date):,.2f}" if wp else "**PTD**<br>—", unsafe_allow_html=True)
        wamt = wqty * wholesale_price
        with c5:
            st.markdown(f"<div style='padding-top:6px'><b>{wamt:,.0f}</b></div>", unsafe_allow_html=True)

        if wp and wqty > 0:
            key_pair = (wp, "Wholesale")
            if any(r[0] == wp for r in wholesale_rows):
                st.error(f"Duplicate wholesale product detected in this bill: {wp}")
            else:
                ptd = get_ptd(wp, bill_date)
                expected_profit = (master_ptr - ptd) * wqty
                actual_profit = (wholesale_price - ptd) * wqty
                leakage = 0.0  # wholesale price is intentional, so it is not pricing leakage
                wholesale_rows.append([wp, wqty, wholesale_price, wamt, master_ptr, ptd, expected_profit, actual_profit, leakage, "Wholesale"])

    all_rows = rows + wholesale_rows
    total_qty = sum(float(r[1]) for r in all_rows)
    total_amount = sum(float(r[3]) for r in all_rows)
    total_expected_profit = sum(float(r[6]) for r in all_rows)
    total_actual_profit = sum(float(r[7]) for r in all_rows)
    total_leakage = sum(float(r[8]) for r in all_rows)

    st.divider()
    t1, t2 = st.columns(2)
    with t1:
        st.success(f"📦 Total Qty: {int(total_qty)}")
    with t2:
        st.success(f"💰 Total Amount: Rs {total_amount:,.0f}")

    p1, p2, p3 = st.columns(3)
    with p1:
        st.info(f"💰 Expected Profit: Rs {total_expected_profit:,.0f}")
    with p2:
        if total_actual_profit < 0:
            st.error(f"📉 Actual Loss: Rs {abs(total_actual_profit):,.0f}")
        else:
            st.success(f"📈 Actual Profit: Rs {total_actual_profit:,.0f}")
    with p3:
        if total_leakage > 0:
            st.error(f"📉 Profit Leakage: Rs {total_leakage:,.0f}")
        else:
            st.success("📉 Profit Leakage: Rs 0")

    # Simple bill preview before save — not a print preview.
    st.divider()
    st.subheader("🧾 Bill Preview")
    if all_rows:
        preview = pd.DataFrame([
            {"Product": r[0], "Qty": int(r[1]), "Price": float(r[2]), "Amount": float(r[3]), "Type": r[9]}
            for r in all_rows
        ])
        st.dataframe(preview, width="stretch", hide_index=True)
    else:
        st.info("No products entered yet.")

    st.subheader("🖨 Print Type")
    if "daily_print_type" not in st.session_state:
        st.session_state.daily_print_type = "Print Full Bill"
    pc1, pc2 = st.columns(2)
    with pc1:
        if st.button("🧾 Print Full Bill", use_container_width=True, type="primary" if st.session_state.daily_print_type == "Print Full Bill" else "secondary", key="choose_full_print"):
            st.session_state.daily_print_type = "Print Full Bill"
            st.rerun()
    with pc2:
        if st.button("📄 Print Sold Items Only", use_container_width=True, type="primary" if st.session_state.daily_print_type == "Print Sold Items Only" else "secondary", key="choose_sold_print"):
            st.session_state.daily_print_type = "Print Sold Items Only"
            st.rerun()
    print_type = st.session_state.daily_print_type
    st.caption(f"Selected: **{print_type}**. This is a bill-content choice, not a print preview.")

    st.divider()
    st.subheader("🎁 Discount")
    d1, d2 = st.columns([1,2])
    with d1:
        discount_amount = st.number_input("Discount Amount", min_value=0.0, step=10.0, key="daily_discount_amount")
    with d2:
        discount_comment = st.text_input("Discount Reason", key="daily_discount_comment")
    if discount_amount > total_amount:
        st.error("Discount cannot exceed bill amount")
        st.stop()
    final_bill_amount = total_amount - discount_amount
    st.success(f"💰 Final Bill Amount: Rs {final_bill_amount:,.0f}")
    st.divider()

    if st.button("💾 Save & Print Bill", type="primary", use_container_width=True):
        if st.session_state.save_lock:
            st.warning("Already saving...")
            st.stop()
        st.session_state.save_lock = True
        if not all_rows:
            st.warning("Enter at least one product")
            st.session_state.save_lock = False
            st.stop()

        try:
            bill_no = generate_bill_no()
            save_rows = []
            discount_ratio = discount_amount / total_amount if total_amount > 0 else 0
            for r in all_rows:
                product, qty, actual_ptr, amt, master_ptr, ptd, expected_profit, actual_profit, leakage, sale_type = r
                actual_profit_adjusted = actual_profit - (amt * discount_ratio)
                leakage_adjusted = (expected_profit - actual_profit_adjusted) if sale_type == "Retail" else 0.0
                save_rows.append([
                    bill_no, str(bill_date), cso, product, qty, actual_ptr,
                    master_ptr, ptd, amt, expected_profit, actual_profit_adjusted,
                    leakage_adjusted, discount_amount, discount_comment, sale_type,
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ])
            append_sales(save_rows)
            st.success(f"✅ Bill Saved: {bill_no}")

            print_rows = [[r[0], int(r[1]), float(r[2]), float(r[3]), r[9]] for r in all_rows]
            print_bill_html(
                bill_no, bill_date, cso, print_rows,
                total_qty, total_amount, discount_amount,
                discount_comment, previous_balance,
                print_mode="full" if print_type == "Print Full Bill" else "sold_only"
            )
            st.session_state.wholesale_rows = 0
        except Exception as e:
            st.error(f"Error saving bill: {e}")
        finally:
            st.session_state.save_lock = False

elif menu == "Bill Search & Edit":
    st.title("🔍 Bill Search & Edit")
    try:
        sales = load_sales()
    except Exception as e:
        st.error(f"Error loading sales: {e}")
        st.stop()

    if sales.empty:
        st.warning("No bills found.")
        st.stop()

    sales["OnlyDate"] = pd.to_datetime(sales["Date"], errors='coerce').dt.date
    summary = (
        sales.groupby(["Bill No", "OnlyDate", "CSO"])
        .agg(Total_Qty=("Qty", "sum"), Total_Amount=("Amount", "sum"))
        .reset_index()
        .rename(columns={"OnlyDate": "Date"})
    )
    latest_time = sales.groupby("Bill No")["Created At"].max().reset_index()
    summary = summary.merge(latest_time, on="Bill No", how="left")
    summary = summary.sort_values("Created At", ascending=False)

    st.subheader("Search Bills")
    f1, f2, f3, f4 = st.columns(4)
    with f1:
        search_bill = st.text_input("Bill No")
    with f2:
        cso_filter = st.selectbox("CSO", ["All"] + sorted(summary["CSO"].dropna().unique().tolist()))
    with f3:
        use_date = st.checkbox("Filter by Date")
        date_filter = st.date_input("Date", date.today())
    with f4:
        min_amt = st.number_input("Min Amount", min_value=0, step=100)

    df = summary.copy()
    if search_bill:
        df = df[df["Bill No"].astype(str).str.contains(search_bill, case=False, na=False)]
    if cso_filter != "All":
        df = df[df["CSO"] == cso_filter]
    if use_date:
        df = df[df["Date"] == date_filter]
    df = df[df["Total_Amount"] >= min_amt]
    if df.empty:
        st.warning("No matching bills")
        st.stop()

    st.dataframe(
        df.rename(columns={"Total_Qty": "Qty", "Total_Amount": "Amount"}),
        width="stretch",
        hide_index=True
    )

    bill_options=df['Bill No'].tolist()
    home_bill=st.session_state.pop('open_bill_from_home', None)
    default_bill_index=bill_options.index(home_bill) if home_bill in bill_options else 0
    selected_bill = st.selectbox('Select Bill', bill_options, index=default_bill_index)
    bill_df = sales[sales["Bill No"].astype(str) == str(selected_bill)].copy()
    if bill_df.empty:
        st.stop()

    original_cso = str(bill_df["CSO"].iloc[0])
    original_date = bill_df["OnlyDate"].iloc[0]
    original_discount = float(pd.to_numeric(bill_df["Discount"].iloc[0], errors='coerce'))
    original_comment = str(bill_df["Discount Comment"].iloc[0])

    st.divider()
    st.subheader(f"🧾 Editing Bill: {selected_bill}")
    h1, h2 = st.columns(2)
    with h1:
        new_date = st.date_input("Bill Date", original_date, key=f"edit_date_{selected_bill}")
    with h2:
        cso_list = load_cso(active_only=False)["CSO Name"].dropna().astype(str).tolist()
        default_idx = cso_list.index(original_cso) if original_cso in cso_list else 0
        new_cso = st.selectbox("CSO Name", cso_list, index=default_idx, key=f"edit_cso_{selected_bill}")

    product_master = load_products(active_only=False)
    product_options = product_master["Product"].dropna().astype(str).tolist()
    ptr_map = dict(zip(product_master["Product"], product_master["PTR"]))

    edit_df = bill_df[["Product", "Qty", "PTR", "Sale Type"]].copy()
    edit_df["Sale Type"] = edit_df["Sale Type"].fillna("Retail").astype(str).str.strip().replace({"": "Retail"})
    edit_df["Qty"] = pd.to_numeric(edit_df["Qty"], errors='coerce').fillna(0)
    edit_df["PTR"] = pd.to_numeric(edit_df["PTR"], errors='coerce')

    st.subheader("✏ Edit Products")
    edited_df = st.data_editor(
        edit_df,
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        key=f"editor_{selected_bill}",
        column_config={
            "Product": st.column_config.SelectboxColumn("Product", options=product_options, required=True),
            "Qty": st.column_config.NumberColumn("Qty", min_value=0, step=1, format="%d"),
            "PTR": st.column_config.NumberColumn("PTR / Wholesale Price", min_value=0.0, step=0.01),
            "Sale Type": st.column_config.SelectboxColumn("Sale Type", options=["Retail", "Wholesale"], required=True)
        }
    )

    edited_df["Product"] = edited_df["Product"].fillna("").astype(str).str.strip()
    edited_df["Qty"] = pd.to_numeric(edited_df["Qty"], errors='coerce').fillna(0)
    # Preserve an explicit PTR=0. Only blank/NaN PTR values are auto-filled from Master PTR.
    ptr_blank = edited_df["PTR"].isna() | edited_df["PTR"].astype(str).str.strip().eq("")
    edited_df["PTR"] = pd.to_numeric(edited_df["PTR"], errors='coerce')
    edited_df = edited_df[edited_df["Product"] != ""]
    edited_df["Sale Type"] = edited_df["Sale Type"].fillna("Retail").astype(str).str.strip().replace({"": "Retail"})
    dup_mask = edited_df.duplicated(subset=["Product", "Sale Type"], keep=False)
    if dup_mask.any():
        dupes = edited_df.loc[dup_mask, ["Product", "Sale Type"]].drop_duplicates()
        for _, dr in dupes.iterrows():
            st.error(f"Duplicate {dr['Sale Type'].lower()} product in bill: {dr['Product']}")
        st.stop()
    edited_df["Master PTR"] = edited_df["Product"].map(ptr_map).fillna(0)
    edited_df.loc[ptr_blank.reindex(edited_df.index, fill_value=False), "PTR"] = edited_df.loc[ptr_blank.reindex(edited_df.index, fill_value=False), "Product"].map(ptr_map).fillna(0)
    edited_df["PTR"] = edited_df["PTR"].fillna(0)
    edited_df["PTD"] = edited_df.apply(lambda x: get_ptd(x["Product"], new_date), axis=1)
    edited_df["Amount"] = (edited_df["Qty"] * edited_df["PTR"]).round(2)

    total_qty = edited_df["Qty"].sum()
    gross_total = edited_df["Amount"].sum()

    st.divider()
    st.subheader("🎁 Discount")
    d1, d2 = st.columns([1,2])
    with d1:
        discount_amount = st.number_input("Discount Amount", min_value=0.0, value=float(original_discount), step=10.0, key=f"edit_discount_{selected_bill}")
    with d2:
        discount_comment = st.text_input("Discount Reason", value=original_comment, key=f"edit_comment_{selected_bill}")
    if discount_amount > gross_total:
        st.error("Discount cannot exceed bill amount")
        st.stop()

    discount_ratio = discount_amount / gross_total if gross_total > 0 else 0
    edited_df["Expected Profit"] = ((edited_df["Master PTR"] - edited_df["PTD"]) * edited_df["Qty"]).round(2)
    edited_df["Actual Profit"] = ((edited_df["PTR"] - edited_df["PTD"]) * edited_df["Qty"]).round(2)
    edited_df["Actual Profit"] = edited_df["Actual Profit"] - (edited_df["Amount"] * discount_ratio)
    edited_df["Profit Leakage"] = (edited_df["Expected Profit"] - edited_df["Actual Profit"]).round(2)
    edited_df.loc[edited_df["Sale Type"] == "Wholesale", "Profit Leakage"] = 0.0
    final_bill_amount = gross_total - discount_amount

    t1, t2, t3 = st.columns(3)
    with t1:
        st.info(f"📦 Total Qty: {int(total_qty)}")
    with t2:
        st.success(f"💰 Gross Amount: Rs {gross_total:,.0f}")
    with t3:
        st.success(f"🧾 Final Amount: Rs {final_bill_amount:,.0f}")

    st.caption("Amount is calculated automatically as Qty × PTR. Add/remove products directly above; the saved Excel rows are rebuilt automatically — no Excel row number is required.")
    st.subheader("📋 Live Bill Preview")
    live_preview = edited_df[["Product", "Qty", "PTR", "Amount"]].copy()
    live_preview["Amount"] = (live_preview["Qty"] * live_preview["PTR"]).round(2)
    st.dataframe(live_preview, width="stretch", hide_index=True)
    st.markdown(f"**Gross:** ₹ {gross_total:,.2f} &nbsp;&nbsp; **Discount:** ₹ {discount_amount:,.2f} &nbsp;&nbsp; **Final:** ₹ {final_bill_amount:,.2f}")
    st.caption("Every Qty/PTR change is recalculated as Qty × PTR. Adding a product creates a new backend row automatically; removing a product removes its backend row when you save.")

    reprint_type = st.radio("Print Type", ["Print Full Bill", "Print Sold Items Only"], horizontal=True, key=f"reprint_type_{selected_bill}")
    if st.button("🖨 Reprint Bill", use_container_width=True):
        rows = []
        for _, r in edited_df.iterrows():
            rows.append([r["Product"], int(r["Qty"]), float(r["PTR"]), float(r["Amount"]), r["Sale Type"]])
        prev_bal = get_last_balance(new_cso)
        print_bill_html(selected_bill, new_date, new_cso, rows, total_qty, gross_total,
                        discount_amount, discount_comment, prev_bal,
                        print_mode="full" if reprint_type == "Print Full Bill" else "sold_only")

    if st.button("💾 Save Changes", type="primary", use_container_width=True, disabled=not can("Edit Bill")):
        if edited_df.empty:
            st.warning("Bill cannot be empty")
            st.stop()
        try:
            create_backup()
            sales_clean = sales[sales["Bill No"].astype(str) != str(selected_bill)]
            new_rows = []
            for _, r in edited_df.iterrows():
                new_rows.append([
                    selected_bill, str(new_date), new_cso,
                    r["Product"], r["Qty"], r["PTR"],
                    r["Master PTR"], r["PTD"], r["Amount"],
                    r["Expected Profit"], r["Actual Profit"],
                    r["Profit Leakage"], discount_amount,
                    discount_comment, r["Sale Type"],
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ])
            new_df = pd.DataFrame(new_rows, columns=SALES_COLUMNS)
            final_df = pd.concat([sales_clean, new_df], ignore_index=True)
            overwrite_sales(final_df)
            audit("EDIT_BILL","Bill Search & Edit",bill_no=selected_bill,details=f"New Date={new_date}; CSO={new_cso}")
            st.success("✅ Bill Updated Successfully")
            st.rerun()
        except Exception as e:
            st.error(f"Error saving changes: {e}")

    st.divider()
    confirm_delete = st.checkbox("Confirm Delete", key=f"delete_confirm_{selected_bill}")
    if st.button("🗑 Delete Bill", use_container_width=True, disabled=not can("Delete Bill")):
        if not confirm_delete:
            st.warning("Please confirm delete first")
        else:
            try:
                create_backup()
                delete_bill(selected_bill)
                st.rerun()
            except Exception as e:
                st.error(f"Error deleting bill: {e}")

elif menu == "Ledger":
    st.title("📒 Ledger Management")
    ledger = load_ledger()
    if ledger.empty:
        st.warning("No ledger data available")
        ledger = pd.DataFrame(columns=LEDGER_COLUMNS)

    if not ledger.empty:
        ledger["Date"] = pd.to_datetime(ledger["Date"], errors='coerce')
        ledger["New Balance"] = pd.to_numeric(ledger["New Balance"], errors='coerce').fillna(0)

    tab1, tab2 = st.tabs(["➕ Balance Entry", "📊 Outstanding Dashboard"])

    with tab1:
        st.subheader("➕ Add / Update Balance")
        cso_df = load_cso(active_only=True)
        if cso_df.empty:
            st.warning("No CSO found")
            st.stop()
        selected_cso = st.selectbox("👤 Select CSO", cso_df["CSO Name"])
        current_balance = get_last_balance(selected_cso)
        if current_balance is None:
            current_balance = 0
        st.info(f"💰 Current Outstanding: ₹ {current_balance:,.0f}")

        col1, col2 = st.columns(2)
        with col1:
            entry_date = st.date_input("Date", date.today())
        with col2:
            new_balance = st.number_input("New Balance", min_value=0.0, step=100.0)
        remarks = st.text_area("Remarks")

        if st.button("💾 Save Balance", type="primary", use_container_width=True):
            row = [
                str(entry_date), selected_cso, "", "", "", "", "", "", "",
                new_balance, remarks,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ]
            try:
                append_ledger(row)
                audit("LEDGER_ENTRY","Ledger",details=f"CSO={selected_cso}; New Balance={new_balance}")
                st.success("✅ Balance Saved Successfully")
                st.rerun()
            except Exception as e:
                st.error(f"Error saving balance: {e}")

        st.divider()
        st.subheader(f"📈 {selected_cso} Analytics")
        cso_ledger = ledger[ledger["CSO"].astype(str) == selected_cso].copy()
        if not cso_ledger.empty:
            cso_ledger = cso_ledger.sort_values("Date")
            k1, k2, k3, k4 = st.columns(4)
            with k1:
                st.metric("Current", f"₹ {cso_ledger['New Balance'].iloc[-1]:,.0f}")
            with k2:
                st.metric("Highest", f"₹ {cso_ledger['New Balance'].max():,.0f}")
            with k3:
                st.metric("Lowest", f"₹ {cso_ledger['New Balance'].min():,.0f}")
            with k4:
                st.metric("Average", f"₹ {cso_ledger['New Balance'].mean():,.0f}")

            st.subheader("📈 Balance Trend")
            chart_df = cso_ledger[["Date", "New Balance"]].set_index("Date")
            st.line_chart(chart_df, height=300)

            st.subheader("📋 Balance History")
            st.dataframe(
                cso_ledger[["Date", "New Balance", "Remarks", "Created At"]].sort_values("Date", ascending=False),
                width="stretch",
                hide_index=True
            )

    with tab2:
        st.subheader("📊 Current Outstanding Dashboard")
        if ledger.empty:
            st.warning("No outstanding data available")
        else:
            ledger["Created At"] = pd.to_datetime(ledger.get("Created At"), errors="coerce")
            if ledger["Created At"].isna().all() and "Date" in ledger.columns:
                ledger["Created At"] = pd.to_datetime(ledger["Date"], errors="coerce")
            latest = ledger.sort_values("Created At", na_position="first").groupby("CSO").tail(1).copy()
            summary = pd.DataFrame({
                "CSO": latest["CSO"],
                "Current Outstanding": latest["New Balance"],
                "Last Updated": latest["Date"].dt.date,
                "Entries": latest["CSO"].map(ledger["CSO"].value_counts())
            })
            summary = summary.sort_values("Current Outstanding", ascending=False)

            k1, k2, k3, k4 = st.columns(4)
            with k1:
                st.metric("Total Outstanding", f"₹ {summary['Current Outstanding'].sum():,.0f}")
            with k2:
                st.metric("Total CSOs", len(summary))
            with k3:
                st.metric("Highest Balance", f"₹ {summary['Current Outstanding'].max():,.0f}")
            with k4:
                st.metric("Average Balance", f"₹ {summary['Current Outstanding'].mean():,.0f}")

            st.divider()
            st.subheader("🏆 Top Outstanding CSOs")
            top_df = summary[["CSO", "Current Outstanding"]].set_index("CSO")
            st.bar_chart(top_df)

            st.divider()
            st.subheader("📋 Current Outstanding Summary")
            st.dataframe(summary, width="stretch", hide_index=True)

            st.divider()
            selected_view_cso = st.selectbox("View Individual CSO", summary["CSO"])
            detail = ledger[ledger["CSO"] == selected_view_cso].copy().sort_values("Date")
            st.subheader(f"📈 {selected_view_cso} Outstanding Trend")
            trend = detail[["Date", "New Balance"]].set_index("Date")
            st.line_chart(trend, height=300)
            st.dataframe(
                detail[["Date", "New Balance", "Remarks", "Created At"]].sort_values("Date", ascending=False),
                width="stretch",
                hide_index=True
            )

elif menu == "WhatsApp Sharing":
    try:
        render_whatsapp_sharing(st, load_sales_range, load_ledger, load_cso, BASE_DIR)
    except Exception as e:
        logger.error(f"WhatsApp Sharing error: {e}\n{traceback.format_exc()}")
        st.error(f"WhatsApp Sharing error: {e}")

elif menu == "Reports":
    try:
        render_advanced_reports(st, load_sales(), load_products, load_category_colors)
    except Exception as e:
        logger.error(f"Advanced Reports error: {e}\n{traceback.format_exc()}")
        st.error(f"Reports error: {e}")

elif menu == "Profit Intelligence":
    try:
        render_profit_intelligence(st, load_sales(), load_products, get_ptd)
    except Exception as e:
        logger.error(f"Profit Intelligence error: {e}\n{traceback.format_exc()}")
        st.error(f"Profit Intelligence error: {e}")

elif menu == "Targets":
    try:
        render_targets(st, load_sales(), load_products, load_cso, selected_date=date.today(), can_manage=(is_admin() or can("Target Management")), audit_fn=audit)
    except Exception as e:
        logger.error(f"Targets error: {e}\n{traceback.format_exc()}")
        st.error(f"Targets error: {e}")

elif menu == "Profit Center":
    st.title("💰 Profit Center")
    try:
        sales = load_sales()
        if sales.empty:
            st.warning("No sales found.")
            st.stop()

        numeric_cols = ["Amount", "Expected Profit", "Actual Profit", "Profit Leakage", "Qty", "PTR", "PTD", "Master PTR"]
        for c in numeric_cols:
            if c in sales.columns:
                sales[c] = pd.to_numeric(sales[c], errors='coerce').fillna(0)

        sales["OnlyDate"] = pd.to_datetime(sales["Date"], errors='coerce').dt.date

        # Date range filter
        st.subheader("📅 Select Date Range")
        col1, col2 = st.columns(2)
        min_date = sales["OnlyDate"].min() if not sales.empty else date.today()
        max_date = sales["OnlyDate"].max() if not sales.empty else date.today()
        with col1:
            from_date = st.date_input("From", min_date, key="profit_from")
        with col2:
            to_date = st.date_input("To", max_date, key="profit_to")
        filtered = sales[(sales["OnlyDate"] >= from_date) & (sales["OnlyDate"] <= to_date)]
        if filtered.empty:
            st.warning("No data in selected date range.")
            st.stop()
        sales = filtered

        tab1, tab2, tab3 = st.tabs(["📦 PTD Management", "📊 Profit Dashboard", "📉 Leakage Analysis"])

        with tab1:
            st.subheader("📦 PTD Management")
            prod_df = load_products(active_only=False)
            ptd_df = load_ptd_history()
            c1, c2 = st.columns(2)
            with c1:
                selected_product = st.selectbox("Product", prod_df["Product"])
            with c2:
                new_ptd = st.number_input("PTD", min_value=0.0, step=0.01)
            d1, d2 = st.columns(2)
            with d1:
                effective_from = st.date_input("Effective From", date.today())
            with d2:
                active_flag = st.checkbox("Active", value=True)

            if st.button("💾 Save PTD", type="primary", disabled=not can("PTD Management")):
                try:
                    if new_ptd <= 0:
                        st.error("PTD must be greater than 0")
                        st.stop()
                    existing = ptd_df[
                        (ptd_df["Product"] == selected_product) &
                        (pd.to_datetime(ptd_df["Effective From"]).dt.date == effective_from)
                    ]
                    if not existing.empty:
                        st.error("PTD already exists for this date")
                        st.stop()
                    product_history = ptd_df[ptd_df["Product"].astype(str).str.strip() == str(selected_product).strip()].copy()
                    if not product_history.empty:
                        product_history["Effective From"] = pd.to_datetime(product_history["Effective From"], errors="coerce")
                        prior_dates = product_history["Effective From"].dropna()
                        if not prior_dates.empty and effective_from <= prior_dates.max().date():
                            st.error(f"Effective From must be later than the latest existing PTD date ({prior_dates.max().date()}).")
                            st.stop()
                    wb = load_workbook(MASTER_FILE)
                    ws = wb["PTD_History"]
                    for row in ws.iter_rows(min_row=2):
                        if (str(row[0].value).strip() == str(selected_product).strip() and
                            str(row[4].value).lower() == "true"):
                            row[3].value = effective_from - timedelta(days=1)
                            row[4].value = False
                    ws.append([
                        selected_product, new_ptd, str(effective_from), "",
                        active_flag, datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    ])
                    wb.save(MASTER_FILE)
                    st.cache_data.clear()
                    load_ptd_history.clear()
                    migrate_old_profit_data()
                    st.success("✅ PTD Saved Successfully")
                    st.rerun()
                except Exception as e:
                    logger.error(f"PTD save failed: {e}\n{traceback.format_exc()}")
                    st.error(f"Error saving PTD: {e}")

            st.divider()
            st.subheader("📋 PTD History")
            st.dataframe(ptd_df, width="stretch", hide_index=True)

        with tab2:
            st.subheader("📊 Profit Dashboard")
            total_sale = sales["Amount"].sum()
            total_expected_profit = sales["Expected Profit"].sum()
            total_actual_profit = sales["Actual Profit"].sum()
            total_leakage = sales["Profit Leakage"].sum()
            profit_percent = (total_actual_profit / total_sale * 100) if total_sale > 0 else 0

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("💰 Total Sale", f"Rs {total_sale:,.0f}")
            if total_actual_profit < 0:
                k2.error(f"📉 Loss: Rs {abs(total_actual_profit):,.0f}")
            else:
                k2.success(f"📈 Profit: Rs {total_actual_profit:,.0f}")
            k3.metric("🎯 Expected Profit", f"Rs {total_expected_profit:,.0f}")
            k4.metric("📉 Leakage", f"Rs {total_leakage:,.0f}")
            st.success(f"💹 Profit %: {profit_percent:.2f}%")

            st.divider()
            st.subheader("📦 Product Wise Profit")
            product_profit = sales.groupby("Product").agg(
                Sale=("Amount", "sum"),
                Actual_Profit=("Actual Profit", "sum"),
                Leakage=("Profit Leakage", "sum")
            ).reset_index().sort_values("Actual_Profit", ascending=False)
            st.dataframe(product_profit, width="stretch", hide_index=True)
            st.bar_chart(product_profit.set_index("Product")["Actual_Profit"])

            st.divider()
            st.subheader("👨‍💼 CSO Wise Profit")
            cso_profit = sales.groupby("CSO").agg(
                Sale=("Amount", "sum"),
                Actual_Profit=("Actual Profit", "sum"),
                Leakage=("Profit Leakage", "sum")
            ).reset_index().sort_values("Actual_Profit", ascending=False)
            st.dataframe(cso_profit, width="stretch", hide_index=True)
            st.bar_chart(cso_profit.set_index("CSO")["Actual_Profit"])

        with tab3:
            st.subheader("📉 Profit Leakage Analysis")
            leakage_df = sales[sales["Profit Leakage"] > 0].copy().sort_values("Profit Leakage", ascending=False)
            show_cols = ["Bill No", "Date", "CSO", "Product", "Qty", "Master PTR", "PTR",
                         "Expected Profit", "Actual Profit", "Profit Leakage"]
            st.dataframe(leakage_df[show_cols], width="stretch", hide_index=True)
            st.bar_chart(leakage_df.groupby("CSO")["Profit Leakage"].sum())

    except Exception as e:
        logger.error(f"Profit Center error: {e}\n{traceback.format_exc()}")
        st.error(f"Error in Profit Center: {e}")

elif menu == "Master Control":
    st.title("⚙️ Master Control")
    try:
        prod_df=load_products(active_only=False); cso_df=load_cso(active_only=False); settings_df=load_settings()
        tab_names=["Products","CSO","Settings","🎨 Appearance","🏷 Category Colors","🖨 Print Settings","🩺 Data Health","📜 Audit Log","👥 User Management"]
        tabs=st.tabs(tab_names)
        with tabs[0]:
            st.subheader("📦 Products")
            edited_prod=st.data_editor(prod_df,num_rows="dynamic",width="stretch")
            if st.button("💾 Save Products"):
                try:
                    check = edited_prod.copy()
                    check["Product"] = check["Product"].astype(str).str.strip()
                    if check["Product"].eq("").any():
                        st.error("Product name cannot be blank.")
                        st.stop()
                    dup_products = check.loc[check["Product"].duplicated(keep=False), "Product"].unique().tolist()
                    if dup_products:
                        st.error("Duplicate product names are not allowed: " + ", ".join(dup_products[:20]))
                        st.stop()
                    with file_lock(FILE_WRITE_LOCK):
                        with pd.ExcelWriter(MASTER_FILE,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer: edited_prod.to_excel(writer,sheet_name="Products",index=False)
                    st.cache_data.clear(); load_products.clear(); audit("UPDATE_PRODUCTS","Master Control",details=f"Rows={len(edited_prod)}"); st.success("Products Saved"); st.rerun()
                except Exception as e: st.error(f"Error saving products: {e}")
        with tabs[1]:
            st.subheader("👤 CSO")
            edited_cso=st.data_editor(cso_df,num_rows="dynamic",width="stretch")
            if st.button("💾 Save CSO"):
                try:
                    with file_lock(FILE_WRITE_LOCK):
                        with pd.ExcelWriter(MASTER_FILE,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer: edited_cso.to_excel(writer,sheet_name="CSO",index=False)
                    st.cache_data.clear(); load_cso.clear(); audit("UPDATE_CSO","Master Control",details=f"Rows={len(edited_cso)}"); st.success("CSO Saved"); st.rerun()
                except Exception as e: st.error(f"Error saving CSO: {e}")
        with tabs[2]:
            st.subheader("⚙️ Settings")
            edited_settings=st.data_editor(settings_df,num_rows="dynamic",width="stretch")
            if st.button("💾 Save Settings"):
                try:
                    with file_lock(FILE_WRITE_LOCK):
                        with pd.ExcelWriter(MASTER_FILE,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer: edited_settings.to_excel(writer,sheet_name="Settings",index=False)
                    st.cache_data.clear(); load_settings.clear(); audit("UPDATE_SETTINGS","Master Control"); st.success("Settings Saved"); st.rerun()
                except Exception as e: st.error(f"Error saving settings: {e}")
        with tabs[3]:
            st.subheader("🎨 Appearance & Customization")
            a=load_appearance(); presets={
                "Professional":{"Primary Color":"#1F4E78","Accent Color":"#2E75B6","Background Color":"#F7F9FC","Card Background":"#FFFFFF","Text Color":"#1F2937","Border Color":"#D1D5DB"},
                "Minimal":{"Primary Color":"#374151","Accent Color":"#6B7280","Background Color":"#FFFFFF","Card Background":"#F9FAFB","Text Color":"#111827","Border Color":"#E5E7EB"},
                "Fresh Blue":{"Primary Color":"#0F766E","Accent Color":"#0891B2","Background Color":"#F0FDFA","Card Background":"#FFFFFF","Text Color":"#134E4A","Border Color":"#99F6E4"},
                "Dark":{"Primary Color":"#111827","Accent Color":"#374151","Background Color":"#0F172A","Card Background":"#1E293B","Text Color":"#F8FAFC","Border Color":"#475569"}}
            preset=st.selectbox("Theme Preset",["Custom"]+list(presets.keys()))
            if preset!="Custom" and st.button("Apply Preset"):
                for k,v in presets[preset].items():
                    a[k]=v
                with file_lock(FILE_WRITE_LOCK):
                    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                        pd.DataFrame([[k,v] for k,v in a.items()],columns=["Key","Value"]).to_excel(writer,index=False,sheet_name="Appearance")
                audit("APPEARANCE_PRESET","Master Control",details=preset); st.success("Preset applied"); st.rerun()
            keys=["Primary Color","Accent Color","Background Color","Card Background","Text Color","Muted Text","Border Color","Success Color","Warning Color","Error Color","Info Color"]
            edited={}
            cols=st.columns(2)
            for i,k in enumerate(keys):
                with cols[i%2]: edited[k]=st.color_picker(k,a.get(k,"#1F4E78"),key="color_"+k)
            if st.button("💾 Save Appearance"):
                merged=a.copy(); merged.update(edited)
                with file_lock(FILE_WRITE_LOCK):
                    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                        pd.DataFrame([[k,v] for k,v in merged.items()],columns=["Key","Value"]).to_excel(writer,index=False,sheet_name="Appearance")
                audit("UPDATE_APPEARANCE","Master Control"); st.success("Appearance saved"); st.rerun()
            if st.button("↩ Reset Appearance"):
                defaults={"Primary Color":"#1F4E78","Accent Color":"#2E75B6","Background Color":"#F7F9FC","Card Background":"#FFFFFF","Text Color":"#1F2937","Muted Text":"#6B7280","Border Color":"#D1D5DB","Success Color":"#16A34A","Warning Color":"#D97706","Error Color":"#DC2626","Info Color":"#2563EB","Auto Backup Enabled":"TRUE","Backup Retention":"10"}
                with file_lock(FILE_WRITE_LOCK):
                    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                        pd.DataFrame([[k,v] for k,v in defaults.items()],columns=["Key","Value"]).to_excel(writer,index=False,sheet_name="Appearance")
                audit("RESET_APPEARANCE","Master Control"); st.success("Appearance reset"); st.rerun()
        with tabs[4]:
            st.subheader("🏷 Dynamic Category Colors")
            cats=sorted([str(x).strip() for x in prod_df.get("Category",pd.Series(dtype=str)).dropna().unique() if str(x).strip()])
            try: cc=pd.read_excel(MASTER_FILE,sheet_name="Category_Colors").fillna("")
            except: cc=pd.DataFrame(columns=["Category","Color"])
            cmap=dict(zip(cc.get("Category",pd.Series(dtype=str)).astype(str),cc.get("Color",pd.Series(dtype=str)).astype(str)))
            rows=[]
            for cat in cats: rows.append([cat,cmap.get(cat,"#2E75B6")])
            cdf=pd.DataFrame(rows,columns=["Category","Color"])
            if cdf.empty: st.info("No product categories found.")
            else:
                st.caption("Choose a color for each category. These colors are used in Category Analysis and category visual indicators; you do not need to enter HEX codes.")
                chosen = {}
                cc_cols = st.columns(2)
                for i, cat in enumerate(cats):
                    with cc_cols[i % 2]:
                        chosen[cat] = st.color_picker(cat, cmap.get(cat, "#2E75B6"), key=f"category_color_{cat}")
                if st.button("💾 Save Category Colors"):
                    edited_cc = pd.DataFrame([[cat, chosen[cat]] for cat in cats], columns=["Category", "Color"])
                    with file_lock(FILE_WRITE_LOCK):
                        with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                            edited_cc.to_excel(writer,index=False,sheet_name="Category_Colors")
                    audit("UPDATE_CATEGORY_COLORS","Master Control",details=f"Categories={len(edited_cc)}"); st.success("Category colors saved"); st.rerun()
        with tabs[5]:
            st.subheader("🖨 Print / PDF Settings")
            st.info("Control what appears on printed bills and customize the print appearance. These settings do not change billing calculations.")
            ps=load_print_settings()
            bool_keys=["Show Company Name","Show Bill No","Show CSO","Show Date","Show PTR","Show Quantity","Show Amount","Show Gross Total","Show Discount","Show Discount Reason","Show Previous Balance","Show New Balance","Show Comments","Show Accounts Department","Show Footer","Show Watermark","Show Zero Quantity Products"]
            labels={k:k.replace("Show ","") for k in bool_keys}
            pcols=st.columns(3); pvals={}
            for i,k in enumerate(bool_keys):
                with pcols[i%3]: pvals[k]=st.checkbox(labels[k], value=print_bool(ps,k), key="printopt_"+k)
            st.markdown("### Print Appearance")
            # All appearance values are initialized from the current settings before
            # being displayed/saved. This prevents Master Control from referencing
            # stale or undefined preview variables.
            header_bg = ps.get("Header Background", "#D8EEF7")
            table_header_bg = ps.get("Table Header Background", "#D8EEF7")
            highlight_bg = ps.get("Highlight Background", "#FFF200")
            border_width = float(ps.get("Border Width", "1"))
            table_border_width = float(ps.get("Table Border Width", "1"))
            box_border_width = float(ps.get("Box Border Width", "1"))
            cell_padding = float(ps.get("Cell Padding", "3"))
            table_header_padding = float(ps.get("Table Header Padding", "3"))
            section_gap = float(ps.get("Section Gap", "5"))
            company_padding = float(ps.get("Company Padding", "6"))
            box_padding = float(ps.get("Box Padding", "4"))
            box_value_height = float(ps.get("Box Value Height", "32"))
            comments_height = float(ps.get("Comments Height", "55"))
            accounts_height = float(ps.get("Accounts Height", "65"))
            product_width = float(ps.get("Product Table Width", "72"))
            side_width = float(ps.get("Side Panel Width", "28"))
            product_col = float(ps.get("Product Column Width", "58"))
            ptr_col = float(ps.get("PTR Column Width", "12"))
            qty_col = float(ps.get("Qty Column Width", "10"))
            amount_col = float(ps.get("Amount Column Width", "20"))
            company_radius = float(ps.get("Company Radius", "0"))
            box_radius = float(ps.get("Box Radius", "0"))
            table_radius = float(ps.get("Table Radius", "0"))
            c1,c2,c3=st.columns(3)
            with c1:
                page_size=st.selectbox("Page Size",["A4","A5","Letter"],index=["A4","A5","Letter"].index(ps.get("Page Size","A4")) if ps.get("Page Size","A4") in ["A4","A5","Letter"] else 0)
                orientation=st.selectbox("Orientation",["Portrait","Landscape"],index=0 if ps.get("Orientation","Portrait").lower()=="portrait" else 1)
            with c2:
                font_size=st.number_input("Body Font Size",min_value=7,max_value=18,value=int(float(ps.get("Font Size","10"))),step=1)
                company_font_size=st.number_input("Company Font Size",min_value=12,max_value=36,value=int(float(ps.get("Company Font Size","24"))),step=1)
            with c3:
                footer_font_size=st.number_input("Footer Font Size",min_value=7,max_value=18,value=int(float(ps.get("Footer Font Size","10"))),step=1)
                border_color=st.color_picker("Border Color",ps.get("Border Color","#000000"))
                header_bg=st.color_picker("Header Background",header_bg)
                table_header_bg=st.color_picker("Table Header Background",table_header_bg)
            st.info('PDF is available as a browser download after printing. The app does not attempt to choose a local download folder.')
            pdf_save_dir = resolve_saved_pdf_directory(ps.get('PDF Save Directory', PRINTED_BILLS_DIR))
            pdf_filename_template = ps.get('PDF Filename Template', 'Bill_{bill_no}_{date}.pdf')

            preview_rows = [
                ["Sample Water 750ML", 12, 146.94, 1763.28, "Retail"],
                ["Sample Cola 750ML", 8, 130.00, 1040.00, "Retail"],
                ["Sample Water 750ML", 25, 138.00, 3450.00, "Wholesale"],
            ]
            preview_ps = ps.copy()
            preview_html=print_bill_html("GR-00001",date.today().strftime("%d-%b-%Y"),"Sample CSO",preview_rows,45,6253.28,50,"Sample discount",12500,open_browser=False,return_html=True,settings_override=preview_ps)
            render_print_controls(
                st, preview_html, 'GR-00001', height=900,
                pdf_save_dir=pdf_save_dir,
                filename_template=pdf_filename_template,
                bill_date=date.today().strftime("%d-%b-%Y")
            )

            if st.button("💾 Save Print Settings",type="primary"):
                merged=ps.copy(); merged.update({**{k:("TRUE" if pvals[k] else "FALSE") for k in bool_keys},"Page Size":page_size,"Orientation":orientation,"Font Size":str(font_size),"Company Font Size":str(company_font_size),"Footer Font Size":str(footer_font_size),"Border Color":border_color,"Header Background":header_bg,"Table Header Background":table_header_bg,"Highlight Background":highlight_bg,
                    "Border Width":str(border_width),"Table Border Width":str(table_border_width),"Box Border Width":str(box_border_width),"Cell Padding":str(cell_padding),"Table Header Padding":str(header_padding),"Section Gap":str(section_gap),"Company Padding":str(company_padding),"Box Padding":str(box_padding),"Box Value Height":str(box_value_height),"Comments Height":str(comments_height),"Accounts Height":str(accounts_height),"Product Table Width":str(product_width),"Side Panel Width":str(side_width),"Product Column Width":str(product_col),"PTR Column Width":str(ptr_col),"Qty Column Width":str(qty_col),"Amount Column Width":str(amount_col),"Company Radius":str(company_radius),"Box Radius":str(box_radius),"Table Radius":str(table_radius),"PDF Save Directory":pdf_save_dir,"PDF Filename Template":pdf_filename_template})
                with file_lock(FILE_WRITE_LOCK):
                    with pd.ExcelWriter(MASTER_FILE,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
                        pd.DataFrame([[k,v] for k,v in merged.items()],columns=["Key","Value"]).to_excel(writer,index=False,sheet_name="Print_Settings")
                audit("UPDATE_PRINT_SETTINGS","Master Control"); st.success("Print settings saved"); st.rerun()

        with tabs[6]:
            st.subheader("🩺 Data Health")
            run_health = st.button("🔎 Run Full Health Check",type="primary")
            if run_health:
                sales=load_sales(); issues=[]
                issues += _validate_sales_dataset(sales,"MonthlySales")
                if not sales.empty:
                    dup=sales.groupby("Bill No").size(); dup=dup[dup>0]
                    # Bills can legitimately have multiple product rows. Check each bill belongs to exactly one month.
                    cross=sales.groupby(sales["Bill No"].astype(str))["Date"].apply(lambda x:x.dt.to_period("M").nunique());
                    if (cross>1).any(): issues.append(f"Bills spanning multiple months: {int((cross>1).sum())}")
                if not os.path.exists(MASTER_FILE): issues.append("Master.xlsx missing")
                if not os.path.exists(LEDGER_FILE): issues.append("Ledger.xlsx missing")
                seq=get_bill_sequence(); maxseq=_highest_bill_sequence(sales)
                if seq<maxseq: issues.append(f"Bill sequence behind highest bill: sequence={seq}, highest={maxseq}")
                try:
                    if not load_products(False).empty and load_products(False)["Product"].astype(str).duplicated().any(): issues.append("Duplicate product names in master")
                except: pass
                c1,c2,c3,c4=st.columns(4); c1.metric("Sales Rows",len(sales)); c2.metric("Bills",sales["Bill No"].nunique() if not sales.empty else 0); c3.metric("Issues",len(issues)); c4.metric("Sequence",seq)
                if issues:
                    st.error("Data Health: ACTION REQUIRED")
                    for x in issues: st.write("• "+x)
                else: st.success("🟢 Data Health: GOOD — no critical integrity issues found.")
                audit("DATA_HEALTH_CHECK","Master Control",details=json.dumps({"issues":issues,"rows":len(sales)}))
        with tabs[7]:
            st.subheader("📜 Audit Log")
            if os.path.exists(AUDIT_FILE):
                adf=pd.read_excel(AUDIT_FILE).fillna("")
                st.dataframe(adf.sort_values("Timestamp",ascending=False),use_container_width=True,hide_index=True)
                st.download_button("⬇ Download Audit Log",adf.to_csv(index=False),file_name="AuditLog.csv",mime="text/csv",use_container_width=True)
            else: st.info("No audit events yet.")
        with tabs[8]:
            if not is_admin():
                st.error("Administrator access required.")
            else:
                st.subheader("👥 User & Access Management")
                st.caption("Create, edit, activate/deactivate, reset passwords, change roles and permissions. Deactivation is recommended over permanent deletion because it preserves audit history.")
                udf = load_users_raw()
                if udf.empty:
                    st.info("No users found.")
                else:
                    user_names = udf["Username"].astype(str).tolist()
                    selected_user = st.selectbox("Select Existing User", user_names, key="manage_existing_user")
                    idxs = udf.index[udf["Username"].astype(str).str.lower() == selected_user.lower()]
                    i = idxs[0] if len(idxs) else None
                    if i is not None:
                        existing = udf.loc[i].to_dict()
                        st.markdown("### ✏️ Edit User")
                        ec1, ec2, ec3 = st.columns(3)
                        with ec1:
                            new_role = st.selectbox("Role", ["User", "Admin"], index=0 if str(existing.get("Role", "User")).lower() != "admin" else 1, key="edit_role")
                        with ec2:
                            active_val = bool(normalize_active(pd.Series([existing.get("Active", True)])).iloc[0])
                            new_active = st.checkbox("Active", value=active_val, key="edit_active")
                        with ec3:
                            new_password = st.text_input("New Password (blank = unchanged)", type="password", key="edit_user_password")
                        st.markdown("**Permissions for non-admin users**")
                        try:
                            existing_perms = json.loads(existing.get("Permissions", "{}") or "{}")
                            if not isinstance(existing_perms, dict): existing_perms = {}
                        except Exception:
                            existing_perms = {}
                        dperm = default_permissions()
                        pc = st.columns(3)
                        new_perms = {}
                        for n, key in enumerate(dperm):
                            with pc[n % 3]:
                                new_perms[key] = st.checkbox(key, value=bool(existing_perms.get(key, dperm[key])), key=f"edit_perm_{key}", disabled=(new_role == "Admin"))
                        ec4, ec5, ec6 = st.columns(3)
                        with ec4:
                            save_existing = st.button("💾 Save User Settings", type="primary", use_container_width=True)
                        with ec5:
                            deactivate = st.button("⏹ Deactivate User", use_container_width=True)
                        with ec6:
                            remove_user = st.button("🗑 Permanently Remove", use_container_width=True)
                        if save_existing:
                            if new_password and len(new_password) < 8:
                                st.error("Password must be at least 8 characters.")
                            elif selected_user.lower() == str(current_user().get("Username", "")).lower() and new_active is False:
                                st.error("You cannot deactivate the account you are currently using.")
                            else:
                                udf.loc[i, "Role"] = new_role
                                udf.loc[i, "Active"] = bool(new_active)
                                udf.loc[i, "Permissions"] = json.dumps(admin_permissions() if new_role == "Admin" else new_perms)
                                if new_password:
                                    h, salt = hash_password(new_password); udf.loc[i, "Password Hash"] = h; udf.loc[i, "Salt"] = salt
                                save_users(udf); audit("UPDATE_USER", "User Management", details=f"User={selected_user}; Role={new_role}; Active={new_active}")
                                st.success("User settings updated."); st.rerun()
                        if deactivate:
                            if selected_user.lower() == str(current_user().get("Username", "")).lower():
                                st.error("You cannot deactivate the account you are currently using.")
                            else:
                                udf.loc[i, "Active"] = False
                                save_users(udf); audit("DEACTIVATE_USER", "User Management", details=f"User={selected_user}")
                                st.success("User deactivated."); st.rerun()
                        if remove_user:
                            # Never allow removal of the current session or the last administrator.
                            if selected_user.lower() == str(current_user().get("Username", "")).lower():
                                st.error("You cannot remove the account you are currently using.")
                            elif str(existing.get("Role", "")).lower() == "admin" and (udf["Role"].astype(str).str.lower() == "admin").sum() <= 1:
                                st.error("The last Administrator cannot be removed.")
                            else:
                                udf = udf.drop(index=i).reset_index(drop=True)
                                save_users(udf); audit("REMOVE_USER", "User Management", details=f"User={selected_user}")
                                st.success("User permanently removed."); st.rerun()

                st.divider()
                st.markdown("### 🔑 Reset Password")
                if not udf.empty:
                    reset_user = st.selectbox("User", udf["Username"].astype(str).tolist(), key="reset_user")
                    reset_pw = st.text_input("New Password", type="password", key="reset_pw")
                    if st.button("Reset Password", key="reset_password_btn"):
                        if len(reset_pw) < 8:
                            st.error("Password must be at least 8 characters.")
                        else:
                            h, salt = hash_password(reset_pw)
                            ridx = udf.index[udf["Username"].astype(str).str.lower() == reset_user.lower()]
                            if len(ridx):
                                udf.loc[ridx[0], "Password Hash"] = h; udf.loc[ridx[0], "Salt"] = salt
                                save_users(udf); audit("RESET_PASSWORD", "User Management", details=f"User={reset_user}"); st.success("Password reset successfully."); st.rerun()

                st.divider()
                st.markdown("### ➕ Create New User")
                with st.form("user_create_form"):
                    username = st.text_input("Username", key="create_username")
                    password = st.text_input("Password", type="password", key="create_password")
                    role = st.selectbox("Role", ["User", "Admin"], key="create_role")
                    active = st.checkbox("Active", value=True, key="create_active")
                    st.markdown("**Permissions for non-admin users**")
                    dperm = default_permissions(); perms = {}
                    pc = st.columns(3)
                    for n, key in enumerate(dperm):
                        with pc[n % 3]: perms[key] = st.checkbox(key, value=bool(dperm[key]), key=f"create_perm_{key}", disabled=(role == "Admin"))
                    create_user = st.form_submit_button("➕ Create User", type="primary")
                if create_user:
                    usernames = udf.get("Username", pd.Series(dtype=str)).astype(str).str.lower().tolist() if not udf.empty else []
                    if not username.strip(): st.error("Username required.")
                    elif username.strip().lower() in usernames: st.error("Username already exists.")
                    elif len(password) < 8: st.error("New user password must be at least 8 characters.")
                    else:
                        h, salt = hash_password(password)
                        row = {c: "" for c in ["Username", "Password Hash", "Salt", "Role", "Active", "Permissions", "Created At", "Last Login"]}
                        row.update({"Username": username.strip(), "Password Hash": h, "Salt": salt, "Role": role, "Active": active, "Permissions": json.dumps(admin_permissions() if role == "Admin" else perms), "Created At": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
                        udf = pd.concat([udf, pd.DataFrame([row])], ignore_index=True)
                        save_users(udf); audit("CREATE_USER", "User Management", details=username.strip()); st.success("User created."); st.rerun()
                st.warning("Administrators always have full access. Non-admin access is controlled by the permissions above. Deactivation is preferred when you want to stop access without losing the account history.")
    except Exception as e:
        logger.error(f"Master Control error: {e}\n{traceback.format_exc()}"); st.error(f"Error in Master Control: {e}")

elif menu == "Backup Center":
    st.title("💾 Backup Center")
    st.info("Verified backup includes Master, Ledger, Audit Log, bill sequence, migration manifest and all MonthlySales files.")
    state={}
    if os.path.exists(BACKUP_STATE_FILE):
        try: state=json.load(open(BACKUP_STATE_FILE,encoding="utf-8"))
        except: pass
    if state.get("last_verified"):
        st.success(f"Last verified backup: {state['last_verified']}")
    if st.button("📦 Create Verified Backup",type="primary",use_container_width=True):
        f=create_backup()
        if f: st.success(f"Backup created and verified: {os.path.basename(f)}")
        else: st.error("Backup creation/verification failed. Check logs.")
    st.divider(); st.subheader("Automatic Backup")
    auto=st.checkbox("Enable automatic daily verified backup",value=str(get_setting("Auto Backup Enabled","TRUE")).upper() in ("TRUE","YES","1"))
    retention=st.number_input("Keep latest backups",min_value=1,max_value=100,value=max(1,int(get_setting("Backup Retention","10"))))
    if st.button("💾 Save Backup Settings"):
        save_setting_value("Auto Backup Enabled","TRUE" if auto else "FALSE"); save_setting_value("Backup Retention",str(int(retention))); audit("UPDATE_BACKUP_SETTINGS","Backup Center"); st.success("Backup settings saved"); st.rerun()
# ==========================================================
# FOOTER
# ==========================================================
st.divider()
st.caption(f"G.R. Traders | Logged in as {current_user().get('Username','')} | Developed by Rahul Singhal")