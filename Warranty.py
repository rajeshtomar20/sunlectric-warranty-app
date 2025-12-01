# ================= Sunlectric Warranty PDF Generator =================
# Usage:
#   - Run the file -> you'll get GUI pickers for:
#       1) Invoice PDF
#       2) Serials Excel/CSV
#   - Or call generate_warranty("your_invoice.pdf", "serials.xlsx") programmatically
#
# What it does:
# - Extracts buyer & shipping blocks from fixed rectangles on invoice PDF
# - If buyer block is empty -> uses shipping block for customer details
# - Output filename: "Warranty Letter - <InvoiceNo>.pdf"
# - Warranty no = Invoice no
# - Page 1: top-center logo + seller/buyer blocks. Later pages: no header, no top white gap
# - Annexure columns: Sr No | Item Name | Serial No. | Manufacturer (no Qty)
# - Footer message + Sunlectric address appended after the table
#import traceback, sys
import os
import re
import datetime
import pdfplumber
import pandas as pd
from dateutil.parser import parse as dateparse

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import (
    Paragraph, Table, TableStyle, Spacer,
    BaseDocTemplate, PageTemplate, Frame as RLFrame,
    Frame, KeepInFrame
)
from reportlab.lib.utils import ImageReader

# ========== FIXED SELLER DETAILS ==========
SELLER_NAME_FIXED = "Sunlectric Private Limited"
SELLER_ADDR_FIXED_LINES = [
    "Ground Floor, Gat No 530",
    "Vaishnavi Park, Wagholi",
    "Pune - 412207, Maharashtra, India",
    "GSTIN: 27ABFCS1990N1ZP",
]
SELLER_ADDR_FIXED = "\n".join(SELLER_ADDR_FIXED_LINES)

# ========== FIXED LOGO PATH (no need to pass each time) ==========
LOGO_PATH = LOGO_PATH = os.path.join(os.path.dirname(__file__), "logo.png")


# ========== RECTANGLES ON INVOICE PDF (top-left origin for pdfplumber) ==========
TEMPLATE_EXTRACT = {
    "page_index": 0,
    "boxes": {
        "buyer_block":   {"x0": 330, "y0": 130, "x1": 570, "y1": 260},
        "shipping_addr": {"x0":  20, "y0": 130, "x1": 310, "y1": 260},
        "invoice_no":    {"x0":  20, "y0": 260, "x1": 310, "y1": 300},
        "invoice_date":  {"x0":  20, "y0": 300, "x1": 105, "y1": 360},
    }
}

# ========== WHERE TO PRINT BLOCKS ON WARRANTY (same coordinates) ==========
PLACE_ON_WARRANTY = {
    "seller_block":   {"x0": 353, "y0": 130, "x1": 570, "y1": 260},
    "customer_block": {"x0":  53, "y0": 130, "x1": 310, "y1": 260},
}

# ========== TEXT STYLES ==========
styles = getSampleStyleSheet()
STYLE_BODY = ParagraphStyle(
    name="Body", parent=styles["Normal"], fontName="Helvetica",
    fontSize=10, leading=13, alignment=TA_LEFT
)
STYLE_H1_CENTER = ParagraphStyle(
    name="H1Center", parent=styles["Title"], fontName="Helvetica-Bold",
    fontSize=16, leading=18, alignment=TA_CENTER
)

# ================= Helpers =================

def _normalize(s: str) -> str:
    s = (s or "").replace("\r", "\n")
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n{2,}", "\n", s)
    return s.strip()

def _parse_date_maybe(s: str) -> datetime.date:
    try:
        return dateparse(s, dayfirst=True).date()
    except Exception:
        return datetime.date.today()

def _read_box_text(page, box):
    crop = page.crop((box["x0"], box["y0"], box["x1"], box["y1"]))
    return _normalize(crop.extract_text() or "")

def sanitize_filename(s: str) -> str:
    s = s or ""
    s = s.replace("\n", " ").replace("\r", " ")
    s = re.sub(r'[\\/*?:"<>|]', '', s)          # Windows-invalid
    s = re.sub(r"\s+", " ", s).strip()
    return (s[:160] if len(s) > 160 else s) or "Document"

def draw_paragraph_in_box(canvas, html_text, rect, style):
    """
    Draw wrapped paragraph into a rectangle defined with TOP-LEFT origin (pdfplumber style).
    Convert to ReportLab's bottom-left coordinates.
    """
    page_w, page_h = A4
    x0, y0, x1, y1 = rect["x0"], rect["y0"], rect["x1"], rect["y1"]
    frame = Frame(x0, page_h - y1, x1 - x0, y1 - y0, showBoundary=0)
    para = Paragraph(html_text or "", style)
    frame.addFromList([KeepInFrame(x1-x0, y1-y0, [para], hAlign='LEFT', vAlign='TOP')], canvas)

def extract_manufacturer(item_name: str) -> str:
    """
    Manufacturer is the first word AFTER the first closing bracket ']'.
    """
    s = str(item_name or "").strip()
    if "]" in s:
        after = s.split("]", 1)[1].strip()
        return (after.split()[0] if after else "").strip()
    return (s.split()[0] if s else "").strip()

# ================= Extraction from Invoice =================

def extract_from_invoice(invoice_pdf: str):
    """
    Extracts:
      - buyer_block_raw (as-is)
      - shipping_addr_raw (as-is)
      - parsed customer_name / customer_addr / customer_gstin (from buyer_block if available, else from shipping)
      - invoice_no, invoice_date
      - used_shipping_as_customer (True if buyer block empty)
    """
    with pdfplumber.open(invoice_pdf) as pdf:
        page = pdf.pages[TEMPLATE_EXTRACT["page_index"]]
        buyer_raw = _read_box_text(page, TEMPLATE_EXTRACT["boxes"]["buyer_block"])
        ship_raw  = _read_box_text(page, TEMPLATE_EXTRACT["boxes"]["shipping_addr"])
        invoice_no_txt   = _read_box_text(page, TEMPLATE_EXTRACT["boxes"]["invoice_no"])
        invoice_date_txt = _read_box_text(page, TEMPLATE_EXTRACT["boxes"]["invoice_date"])

    used_shipping_as_customer = False
    source_block = buyer_raw.strip()
    if not source_block:
        source_block = ship_raw.strip()
        used_shipping_as_customer = True

    lines = [ln.strip() for ln in source_block.splitlines() if ln.strip()]
    customer_name = lines[0] if lines else ""
    customer_addr = ", ".join(lines[1:]) if len(lines) > 1 else ""
    m = re.search(r"([0-9A-Z]{15})", source_block)
    customer_gstin = m.group(1) if m else ""

    return {
        "buyer_block_raw": buyer_raw,
        "shipping_addr_raw": ship_raw,
        "used_shipping_as_customer": used_shipping_as_customer,  # <-- explicit flag
        "customer_name": customer_name,
        "customer_addr": customer_addr,
        "customer_gstin": customer_gstin,
        "invoice_no": invoice_no_txt.strip(),
        "invoice_date": _parse_date_maybe(invoice_date_txt),
    }

# ================= Serials Table Reader =================

def read_serials_table(path: str):
    df = pd.read_excel(path) if path.lower().endswith((".xlsx", ".xls")) else pd.read_csv(path)
    # Find columns
    serial_col = next((c for c in df.columns if "serial" in c.lower()), None)
    item_col = next((c for c in df.columns if any(k in c.lower() for k in ["item", "product", "desc", "model", "name"])), None)
    if not serial_col or not item_col:
        raise ValueError("Missing required 'serial' or 'item/product/desc/model/name' column in serials file.")
    rows = []
    for _, r in df.iterrows():
        it = str(r[item_col]).strip()
        sn = str(r[serial_col]).strip()
        if it and sn and sn.lower() != "nan":
            rows.append({
                "item": it,
                "serial": sn,
                "manufacturer": extract_manufacturer(it)
            })
    if not rows:
        raise ValueError("No usable rows in the serials file.")
    return rows

# ================= Main PDF Generation =================

def generate_warranty(invoice_pdf: str, serials_path: str, output_dir: str | None = None):
    inv = extract_from_invoice(invoice_pdf)
    serial_rows = read_serials_table(serials_path)

    # Output filename strictly: "Warranty Letter - <InvoiceNo>.pdf"
    safe_inv  = sanitize_filename(inv["invoice_no"] or "Invoice")

    if output_dir is None:
        output_dir = os.path.join(os.path.expanduser("~"), "Desktop")

    os.makedirs(output_dir, exist_ok=True)
    out_path = os.path.join(output_dir, f"Warranty Letter - {safe_inv}.pdf")

    # Page geometry and frames
    page_w, page_h = A4
    left_margin, right_margin = 18*mm, 18*mm
    bottom_margin, top_margin_rest = 20*mm, 18*mm

    lower_y1 = max(PLACE_ON_WARRANTY["seller_block"]["y1"], PLACE_ON_WARRANTY["customer_block"]["y1"])
    body_start_y = lower_y1 + 36  # 0.5 inch below blocks

    # Frame for page 1 (starts below header blocks)
    frame1 = RLFrame(
        left_margin, bottom_margin,
        page_w - left_margin - right_margin,
        max(80, page_h - bottom_margin - body_start_y),
        showBoundary=0
    )
    # Frame for subsequent pages (full printable area; no reserved header space)
    frame2 = RLFrame(
        left_margin, bottom_margin,
        page_w - left_margin - right_margin,
        page_h - bottom_margin - top_margin_rest,
        showBoundary=0
    )

    def on_page_first(canvas, doc):
        # Logo (top center)
        if os.path.isfile(LOGO_PATH):
            try:
                img = ImageReader(LOGO_PATH)
                iw, ih = img.getSize()
                max_w = 100 * mm
                scale = min(1.0, max_w / float(iw))
                draw_w, draw_h = iw * scale, ih * scale
                canvas.drawImage(
                    img,
                    (page_w - draw_w) / 2.0,
                    page_h - draw_h - 15*mm,
                    width=draw_w, height=draw_h,
                    preserveAspectRatio=True, mask='auto'
                )
            except Exception as e:
                print(f"⚠️ Could not display logo: {e}")

        # Seller block
        seller_html = f"<b>{SELLER_NAME_FIXED}</b><br/>{SELLER_ADDR_FIXED.replace(chr(10), '<br/>')}"
        # NOTE: The above f-string had a mismatched quote in some edits; fix it:
        seller_html = f"<b>{SELLER_NAME_FIXED}</b><br/>{SELLER_ADDR_FIXED.replace(chr(10), '<br/>')}"
        draw_paragraph_in_box(canvas, seller_html, PLACE_ON_WARRANTY["seller_block"], STYLE_BODY)

        # Customer block (fallback to shipping if buyer empty) with bold first line
        if inv["used_shipping_as_customer"]:
            shipping_lines = inv["shipping_addr_raw"].splitlines()
            if shipping_lines:
                shipping_lines[0] = f"<b>{shipping_lines[0]}</b>"
            shipping_html = "<br/>".join(shipping_lines) if shipping_lines else ""
            draw_paragraph_in_box(canvas, shipping_html, PLACE_ON_WARRANTY["customer_block"], STYLE_BODY)
        else:
            buyer_text = "<br/>".join(
                filter(None, [
                    f"<b>{inv['customer_name']}</b>" if inv.get("customer_name") else "",
                    inv.get("customer_addr"),
                    f"GSTIN: {inv['customer_gstin']}" if inv.get("customer_gstin") else "",
                ])
            )
            draw_paragraph_in_box(canvas, buyer_text, PLACE_ON_WARRANTY["customer_block"], STYLE_BODY)

        # Switch to 'rest' template for later pages (no header)
        doc.handle_nextPageTemplate('rest')

    def on_page_rest(canvas, doc):
        pass  # no header on subsequent pages

    # Build Meta + Body + Annexure + Footer
    today = datetime.date.today()
    warranty_no = inv["invoice_no"]  # Warranty number = Invoice number

    meta = Table(
        [
            [Paragraph(f"<b>Warranty no:</b> {warranty_no}", STYLE_BODY),
             Paragraph(f"<b>Date:</b> {today.strftime('%d/%m/%Y')}", STYLE_BODY)],
            [Paragraph(f"<b>Invoice no:</b> {inv['invoice_no']}", STYLE_BODY),
             Paragraph(f"<b>Invoice date:</b> {inv['invoice_date'].strftime('%d/%m/%Y')}", STYLE_BODY)],
        ],
        colWidths=[85*mm, 85*mm]
    )
    meta.setStyle(TableStyle([("BOTTOMPADDING", (0,0), (-1,-1), 6)]))

    body_text = (
        "The products are guaranteed by the manufacturer in accordance with the stipulations outlined in their limited "
        "warranty documentation, wherein claims are addressed pursuant to their standard warranty terms and conditions. "
        f"The warranty commencement date shall be determined by the invoice date issued by {SELLER_NAME_FIXED}. "
        "The pertinent serial numbers of the products are enumerated in the attached annexure. "
        f"We hereby attest that {SELLER_NAME_FIXED} is duly authorized to furnish you with this warranty declaration "
        "on behalf of the product manufacturer, as evidenced by the invoice. In the event of disputes or claims, please "
        "notify us or visit the manufacturer's website to review their warranty stipulations. We thank you for your "
        "business and assure you of our support in facilitating warranty claims."
    )

    # Annexure table (Sr No | Item Name | Serial No. | Manufacturer)
    header = ["Sr No", "Item Name", "Serial No.", "Manufacturer"]
    rows = [[Paragraph(h, STYLE_BODY) for h in header]]
    for i, r in enumerate(serial_rows, start=1):
        rows.append([
            Paragraph(str(i), STYLE_BODY),
            Paragraph(r["item"], STYLE_BODY),
            Paragraph(r["serial"], STYLE_BODY),
            Paragraph(r["manufacturer"].upper(), STYLE_BODY),
        ])

    annex = Table(rows, colWidths=[12*mm, 85*mm, 40*mm, 30*mm], repeatRows=1, hAlign="LEFT")
    annex.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
        ("BACKGROUND", (0,0), (-1,0), colors.whitesmoke),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("ALIGN", (0,0), (0,-1), "CENTER"),   # Sr No
        ("ALIGN", (2,0), (3,-1), "CENTER"),   # Serial & Manufacturer
        ("LEFTPADDING",(0,0),(-1,-1),4),
        ("RIGHTPADDING",(0,0),(-1,-1),4),
        ("TOPPADDING",(0,0),(-1,-1),3),
        ("BOTTOMPADDING",(0,0),(-1,-1),3),
    ]))

    # Footer message + address (after annexure)
    thanks_para = Paragraph(
        "We sincerely thank you for doing business with us. "
        "We want to be long term partners in your solar journey.",
        STYLE_BODY
    )
    seller_addr_para = Paragraph(
        SELLER_NAME_FIXED + "<br/>" + SELLER_ADDR_FIXED.replace("\n", "<br/>"),
        STYLE_BODY
    )

    story = [
        meta, Spacer(1, 8),
        Paragraph("Warranty Letter", STYLE_H1_CENTER), Spacer(1, 6),
        Paragraph(body_text, STYLE_BODY), Spacer(1, 10),
        Paragraph("<b>Sr No</b>  <b>Annexure to warranty</b>", STYLE_BODY), Spacer(1, 6),
        annex, Spacer(1, 20),
        thanks_para, Spacer(1, 14),
        seller_addr_para
    ]

    # Assemble the PDF with two templates
    doc = BaseDocTemplate(out_path, pagesize=A4)
    doc.addPageTemplates([
        PageTemplate(id='first', frames=[frame1], onPage=on_page_first),
        PageTemplate(id='rest',  frames=[frame2], onPage=on_page_rest),
    ])
    doc.build(story)

    print(f"✅ Warranty PDF created: {out_path}")
    return out_path


# =========================== GUI (always visible) ===========================
def launch_gui():
    """
    Visible Tk window with Browse buttons and a Generate action.
    Leaves all extraction/creation logic untouched (uses generate_warranty as-is).
    """
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("Sunlectric Warranty PDF Generator")
    root.geometry("720x260")

    invoice_var = tk.StringVar()
    serials_var = tk.StringVar()
    status_var = tk.StringVar(value="Select an invoice PDF and a Serials file, then click Generate.")

    def browse_invoice():
        path = filedialog.askopenfilename(
            title="Select Invoice PDF",
            filetypes=[("PDF files", "*.pdf")],
        )
        if path:
            invoice_var.set(path)

    def browse_serials():
        path = filedialog.askopenfilename(
            title="Select Serials file (Excel/CSV)",
            filetypes=[
                ("Excel/CSV", "*.xlsx *.xls *.csv"),
                ("Excel", "*.xlsx *.xls"),
                ("CSV", "*.csv"),
            ],
        )
        if path:
            serials_var.set(path)

    def do_generate():
        inv = invoice_var.get().strip()
        ser = serials_var.get().strip()
        if not inv or not os.path.isfile(inv):
            messagebox.showerror("Missing invoice", "Please choose a valid Invoice PDF.")
            return
        if not ser or not os.path.isfile(ser):
            messagebox.showerror("Missing serials", "Please choose a valid Serials Excel/CSV.")
            return

        try:
            status_var.set("Generating…")
            root.update_idletasks()
            out_path = generate_warranty(inv, ser)  # uses your existing function unchanged
            messagebox.showinfo("Done", f"Warranty PDF created:\n{out_path}")
            status_var.set(f"Created: {out_path}")
        except Exception as e:
            status_var.set("Error.")
            messagebox.showerror("Error", f"Failed to create warranty PDF:\n{e}")

    pad = {"padx": 12, "pady": 8}

    # Row 1: Invoice
    tk.Label(root, text="Invoice PDF:").grid(row=0, column=0, sticky="w", **pad)
    tk.Entry(root, textvariable=invoice_var, width=70).grid(row=0, column=1, **pad)
    tk.Button(root, text="Browse…", command=browse_invoice).grid(row=0, column=2, **pad)

    # Row 2: Serials
    tk.Label(root, text="Serials (Excel/CSV):").grid(row=1, column=0, sticky="w", **pad)
    tk.Entry(root, textvariable=serials_var, width=70).grid(row=1, column=1, **pad)
    tk.Button(root, text="Browse…", command=browse_serials).grid(row=1, column=2, **pad)

    # Row 3: Generate button
    tk.Button(root, text="Generate Warranty PDF", command=do_generate, height=2).grid(
        row=2, column=0, columnspan=3, sticky="ew", **pad
    )

    # Row 4: Status
    tk.Label(root, textvariable=status_var, anchor="w").grid(
        row=3, column=0, columnspan=3, sticky="w", **pad
    )

    root.mainloop()


# ========== Run GUI if executed directly ==========
if __name__ == "__main__":
    try:
        launch_gui()
    except Exception as e:
        # If tkinter itself is missing or broken, give a clear console error.
        print(f"GUI failed to start: {e}")
        print("Tip: On Windows, Tkinter comes with Python.org installers. "
              "If you're using a minimal distribution, install 'tk' support.")
