G.R. TRADERS BILLING — v24 MIXED RETAIL + WHOLESALE

IMPORTANT
---------
This version keeps the existing retail billing workflow and adds wholesale lines inside the SAME bill.

DAILY BILLING
-------------
1. Normal product rows remain Retail.
2. Use '+ Add Wholesale Item' when a product on the same bill is sold at a wholesale price.
3. The same product is allowed twice when one line is Retail and the other is Wholesale.
4. Wholesale changes ONLY the selling price (PTR). PTD is always the product buying price and is taken automatically.
5. Duplicate Retail + Retail or Wholesale + Wholesale entries are blocked.
6. The bill preview is a data/amount preview, NOT a print preview.
7. Before saving, choose:
   - Print Full Bill: retail table includes zero-sale master products; wholesale table contains sold wholesale lines.
   - Print Sold Items Only: only sold retail and wholesale lines are printed.
8. After saving/reprinting, Print opens the bill directly in a new browser tab and starts the native print dialog. No intermediate application print preview is shown.

PRINT LAYOUT
------------
The printed bill keeps the existing layout. The retail sale table is first. If wholesale lines exist, a second table titled 'Wholesale Price Items' is placed immediately after the retail table.

DATA COMPATIBILITY
------------------
Historical sales without a Sale Type column are automatically treated as Retail.
Existing sales files are not deleted by this feature.

LAUNCH
------
streamlit run billing.py

RECOMMENDED INSTALL
-------------------
pip install -r requirements.txt

PDF
---
PDF is offered as a normal browser download. The application does not try to
write into the browser's download folder, because browsers control that
location. Configure the browser's download location if you want PDFs saved
automatically to a particular folder.

DO NOT
------
Do not manually modify MonthlySales or sales Excel files to add Sale Type. The application normalizes old data automatically.


LAN ACCESS
----------
For devices on the same local network, start Streamlit with:

    streamlit run billing.py --server.address 0.0.0.0

Then open:

    http://<BILLING-PC-IP>:8501

Recommended: create a DHCP reservation in your router for the billing PC.
For example, reserve 192.168.1.50 for that PC. Then every device can use:

    http://192.168.1.50:8501

DHCP reservation does not disable or interfere with Internet access.

PRINT
-----
The print selector is chosen once in Daily Billing/Reprint. After that, only
the selected print action is shown. The print document calls window.print()
once. There is no onafterprint or ESC handler, so ESC cancels the print dialog
without being used by the application to close the print tab.


V28 NOTES
- Daily Billing includes a ↻ Refresh Billing control. It reloads cached master data and balances without clearing entered product quantities/rates.
- Normal bill saves now write only to the matching month file under MonthlySales. The new month workbook is staged, read back for verification, then atomically replaces that month file.
- Bill numbering relies on the locked bill_sequence.txt allocator. Keep this file in the same data folder and include it in backups; do not edit it manually.
- Targets: Discount Amount now uses proportional line allocation to avoid multiplying a bill discount across product rows.\n
WHATSAPP PLACEHOLDER LIBRARY (v31)
The WhatsApp Sharing page now has a categorized Placeholder Library in the composer and Template Manager. Choose a category and placeholder to see its meaning and example. Use the copy icon on the code snippet to copy the token, or click Insert to add it to the message editor.

CSO placeholders (today_ and month_) refer to the selected CSO. Business placeholders (business_today_ and business_month_) aggregate all CSOs. Profit placeholders use the application's existing saved Actual Profit values from monthly sales data. Collection placeholders use the Ledger.xlsx Total Received field. Business outstanding is the sum of each CSO's latest recorded New Balance.

If a required source column or data is unavailable, the preview displays 'Not available'. A genuine day with no collection entries is shown as zero when the ledger exists. WhatsApp remains click-to-chat: review the message and press Send yourself.

PORTABLE FOLDER / MOVING THE APPLICATION
----------------------------------------
This version uses paths.py as the single source of filesystem locations.
By default, all business data is stored in the same folder as billing.py.
You can move or rename that complete folder (including its Excel files and
supporting data folders) without editing Python source code.

IMPORTANT: The source ZIP supplied for this update did not contain your live
business workbooks or data folders. Before launching this updated source in a
new location, copy your EXISTING data from the old billing data folder into
the new application folder. Preserve at minimum:
  - Master.xlsx, Ledger.xlsx, Targets.xlsx, AuditLog.xlsx
  - MonthlySales folder (all monthly sales workbooks)
  - bill_sequence.txt (preserves the next bill number)
  - auth_secret.key (preserves the authentication signing secret)
  - WhatsAppTemplates.json (preserves saved WhatsApp templates)
  - Backup folder, migration markers/manifests and backup_state.json
  - watermark.png, if used
Do not start the new copy before copying the existing data. If the workbooks
are absent, the application may initialize new empty workbooks.

The old absolute PDF Save Directory is automatically recovered to the new
folder's Printed Bills directory if that saved directory no longer exists.
A valid custom PDF directory is retained.

Optional separate data location:
Set the BILLING_DATA_DIR environment variable before starting Streamlit.
If it is not set, data is stored beside the application. The environment
variable must be configured consistently on every machine that runs the app.

Launch from any working directory with:
  streamlit run "FULL_PATH_TO_FOLDER\\billing.py" --server.address 0.0.0.0
