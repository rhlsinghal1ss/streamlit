"""Central, portable filesystem paths for the G.R. Traders application.

By default, business data is stored beside billing.py, so the complete
application folder can be moved or renamed without editing source code.

To intentionally keep data elsewhere, set BILLING_DATA_DIR before launching
Streamlit. All application modules import their paths from this file.
"""
from pathlib import Path
import os

# Location of the application source files (independent of the launch folder).
APP_DIR = Path(__file__).resolve().parent

# Optional override for users who intentionally keep data on a separate drive.
# Without the override, data travels with the application folder.
_configured_data_dir = os.environ.get("BILLING_DATA_DIR", "").strip()
BASE_DIR = Path(_configured_data_dir).expanduser() if _configured_data_dir else APP_DIR
BASE_DIR = BASE_DIR.resolve()

# Keep path constants as strings for compatibility with the existing v31 code.
APP_DIR = str(APP_DIR)
BASE_DIR = str(BASE_DIR)

LOG_DIR = os.path.join(APP_DIR, "logs")
BACKUP_DIR = os.path.join(BASE_DIR, "Backup")
MONTHLY_SALES_DIR = os.path.join(BASE_DIR, "MonthlySales")
PRINTED_BILLS_DIR = os.path.join(BASE_DIR, "Printed Bills")

MASTER_FILE = os.path.join(BASE_DIR, "Master.xlsx")
SALES_FILE = os.path.join(BASE_DIR, "SalesData.xlsx")  # legacy migration source
LEDGER_FILE = os.path.join(BASE_DIR, "Ledger.xlsx")
TARGET_FILE = os.path.join(BASE_DIR, "Targets.xlsx")
AUDIT_FILE = os.path.join(BASE_DIR, "AuditLog.xlsx")

BILL_SEQUENCE_FILE = os.path.join(BASE_DIR, "bill_sequence.txt")
MIGRATION_FLAG = os.path.join(BASE_DIR, "migrated.flag")
MIGRATION_MANIFEST = os.path.join(BASE_DIR, "migration_manifest.json")
PROFIT_MIGRATION_FLAG = os.path.join(BASE_DIR, "profit_migration.flag")
LEGACY_SALES_BACKUP = os.path.join(BASE_DIR, "SalesData_legacy_backup.xlsx")
BACKUP_STATE_FILE = os.path.join(BASE_DIR, "backup_state.json")
BILL_SEQUENCE_LOCK = os.path.join(BASE_DIR, "bill_sequence.lock")
FILE_WRITE_LOCK = os.path.join(BASE_DIR, "data_write.lock")
AUTH_SECRET_FILE = os.path.join(BASE_DIR, "auth_secret.key")
TARGET_LOCK = os.path.join(BASE_DIR, "targets_write.lock")
WHATSAPP_TEMPLATES_FILE = os.path.join(BASE_DIR, "WhatsAppTemplates.json")
WATERMARK_FILE = os.path.join(BASE_DIR, "watermark.png")

# Create only directories. Never create, replace, or migrate business workbooks
# here; the existing application initialization routines remain responsible.
for _directory in (LOG_DIR, BASE_DIR, BACKUP_DIR, MONTHLY_SALES_DIR, PRINTED_BILLS_DIR):
    os.makedirs(_directory, exist_ok=True)


def resolve_saved_pdf_directory(value):
    """Resolve a saved PDF directory and recover from a moved-folder path.

    Preserve a valid user-selected directory. If the saved directory no longer
    exists (commonly because it points to the old application location), use
    the portable Printed Bills folder instead.
    """
    candidate = str(value or "").strip()
    if candidate:
        try:
            expanded = Path(candidate).expanduser()
            if expanded.is_dir():
                return str(expanded.resolve())
        except (OSError, RuntimeError, ValueError):
            pass
    os.makedirs(PRINTED_BILLS_DIR, exist_ok=True)
    return PRINTED_BILLS_DIR
