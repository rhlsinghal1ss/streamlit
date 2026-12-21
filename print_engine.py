import os
import re
from pathlib import Path
import html as html_lib


def pdf_bytes_from_html(html):
    """Convert printable HTML to PDF bytes with WeasyPrint.

    Returns bytes on success and None on failure. The caller can surface the
    exact failure without silently falling back to a browser download.
    """
    try:
        from weasyprint import HTML
        return HTML(string=html, base_url=str(Path(__file__).resolve().parent)).write_pdf()
    except Exception:
        return None


def pdf_error_from_html(html):
    try:
        from weasyprint import HTML
        HTML(string=html, base_url=str(Path(__file__).resolve().parent)).write_pdf()
        return None
    except Exception as e:
        return str(e)


def _safe_filename(name, default="bill.pdf"):
    name = str(name or default).strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name)
    if not name.lower().endswith('.pdf'):
        name += '.pdf'
    return name[:180]


def _clean_html(clean_html):
    return re.sub(r'<body[^>]*>', '<body>', clean_html, count=1, flags=re.I)


def _print_launcher_html(clean_html, button_label, height=62):
    """Render a single print launcher.

    The print document owns exactly one window.print() call. There is no
    onafterprint/onbeforeprint handler and no ESC handler, so cancelling the
    browser dialog does not close the print tab.
    """
    payload = clean_html.replace("\\", "\\\\").replace("`", "\\`").replace("${", "\\${")
    label = html_lib.escape(str(button_label))
    return f'''<!doctype html>
<html><head><meta charset="utf-8"><style>
body{{margin:0;background:transparent;font-family:Arial,sans-serif}}
button{{border:0;border-radius:9px;padding:10px 16px;font-weight:800;cursor:pointer;font-size:14px;background:linear-gradient(145deg,#2563eb,#1d4ed8);color:#fff;box-shadow:0 5px 10px rgba(37,99,235,.22)}}
</style></head><body>
<button type="button" onclick="printBill()">{label}</button>
<script>
let printing = false;
function printBill() {{
  if (printing) return;
  printing = true;
  const w = window.open('', '_blank');
  if (!w) {{
    printing = false;
    alert('Popup blocked. Please allow pop-ups for this site and try again.');
    return;
  }}
  const html = `{payload}`;
  w.document.open();
  w.document.write(html);
  w.document.close();

  // One and only one print call. No onafterprint and no key handlers:
  // pressing ESC only cancels the browser print dialog.
  const printOnce = () => {{
    try {{
      if (!w.__grPrinted) {{
        w.__grPrinted = true;
        w.focus();
        w.print();
      }}
    }} catch (e) {{}}
  }};
  if (w.document.readyState === 'complete') {{
    setTimeout(printOnce, 80);
  }} else {{
    w.addEventListener('load', printOnce, {{once:true}});
    setTimeout(printOnce, 1200);
  }}
}}
</script></body></html>'''

def render_print_actions(st, html, bill_no, pdf_save_dir=None, filename_template=None,
                        bill_date=None, sold_only_html=None, selected_mode="full"):
    """Show one print action for the already-selected format.

    The Daily Billing save flow already has the user's print-format choice, so
    showing two more controls here was confusing and could make both choices
    appear to behave identically.
    """
    clean = _clean_html(html)
    clean_sold = _clean_html(sold_only_html) if sold_only_html else clean
    selected = "sold_only" if str(selected_mode).lower() in ("sold_only", "print sold items only") else "full"
    selected_html = clean_sold if selected == "sold_only" else clean
    label = "📄 Print Sold Items Only" if selected == "sold_only" else "🧾 Print Full Bill"

    st.markdown("### 🖨 Print Bill")
    st.caption("Your selected print format is ready. Printing opens one browser tab and one native print dialog.")
    st.components.v1.html(
        _print_launcher_html(selected_html, label),
        height=62,
        scrolling=False
    )

    # PDF is a browser download only. The application does not pretend it can
    # choose the browser's download directory.
    pdf = pdf_bytes_from_html(selected_html)
    if pdf:
        date_text = str(bill_date or "bill-date").replace("/", "-").replace("\\", "-")
        filename = _safe_filename(f"Bill_{bill_no}_{date_text}.pdf", f"Bill_{bill_no}.pdf")
        st.download_button(
            "⬇ Download PDF",
            pdf,
            file_name=filename,
            mime="application/pdf",
            key=f"direct_pdf_{bill_no}_{selected}",
            use_container_width=True,
        )


def render_print_controls(st, html, bill_no, height=900, pdf_save_dir=None, filename_template=None, bill_date=None):
    render_print_actions(st, html, bill_no, pdf_save_dir, filename_template, bill_date)
