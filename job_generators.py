"""
Job file generators: PDF checklist filling and roll tracker HTML.
Called from app.py during job creation.
"""
import os
import math
from datetime import datetime

# ── EPC helpers (duplicated here for module independence) ────────────────────
def _dec_to_bin(value, length):
    return bin(int(value))[2:].zfill(length)

def _bin_to_hex(binary_str):
    h = hex(int(binary_str, 2))[2:].upper()
    return h.zfill(len(binary_str) // 4)

def generate_epc(upc, serial_number):
    gs1   = "0" + upc[:6]
    item  = upc[6:11]
    bits  = "00110000" + "001" + "101" + _dec_to_bin(gs1, 24) + _dec_to_bin(item, 20) + _dec_to_bin(serial_number, 38)
    return _bin_to_hex(bits)

def short_epc(e):
    return e[-5:] if len(e) >= 5 else e


# ── Checklist PDF ─────────────────────────────────────────────────────────────
try:
    from config import CHECKLIST_PDF
except ImportError:
    CHECKLIST_PDF = r"Z:\Checklists & Spreadsheets\Encoding Checklist V4.1.pdf"

def fill_checklist_pdf(job_dir, job_data):
    """
    Copy and fill the encoding checklist PDF with job data.
    Saves filled copy to the job root folder (alongside Data/Print/Proof).

    PDF field keys: Customer, Part#, Ticket#, PO#, Inlay Type, Label Size,
                    Qty, Item, UPC Number, LPR, Rolls, Start, End
    Returns dict: {attempted, success, path, error}
    """
    result = {"attempted": False, "success": False, "path": None, "error": None}

    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError:
        result["error"] = "pypdf not installed — run: pip install pypdf"
        return result

    if not os.path.isfile(CHECKLIST_PDF):
        result["error"] = f"Checklist PDF not found at: {CHECKLIST_PDF}"
        return result

    result["attempted"] = True

    # Derive computed values
    quantity     = int(job_data.get("quantity") or 0)
    lpr          = int(job_data.get("lpr") or 0)
    start_serial = int(job_data.get("start_serial") or 0)
    overage_pct  = float(job_data.get("overage_pct") or 0)

    adj_qty = quantity
    if overage_pct > 0: adj_qty = int(round(adj_qty * (1 + overage_pct / 100.0)))

    num_rolls  = math.ceil(adj_qty / lpr) if lpr > 0 else 0
    end_serial = (start_serial + adj_qty - 1) if (start_serial and adj_qty) else 0

    field_values = {
        "Customer":   str(job_data.get("customer")    or ""),
        "Part#":      str(job_data.get("part_number") or ""),
        "Ticket#":    str(job_data.get("job_ticket")  or ""),
        "PO#":        str(job_data.get("po_number")   or ""),
        "Inlay Type": str(job_data.get("inlay_type")  or ""),
        "Label Size": str(job_data.get("label_size")  or ""),
        "Qty":        str(adj_qty)   if adj_qty   else "",
        "Item":       str(job_data.get("title")       or ""),
        "UPC Number": str(job_data.get("upc")         or ""),
        "LPR":        str(lpr)       if lpr        else "",
        "Rolls":      str(num_rolls) if num_rolls  else "",
        "Start":      str(start_serial) if start_serial else "",
        "End":        str(end_serial)   if end_serial   else "",
    }

    job_number = job_data.get("job_number", "")
    out_name = f"Encoding Checklist - {job_number}.pdf"
    out_path = os.path.join(job_dir, out_name)

    try:
        reader = PdfReader(CHECKLIST_PDF)
        writer = PdfWriter()
        writer.append(reader)

        # Check for AcroForm fillable fields
        raw_fields = reader.get_fields()
        if raw_fields:
            writer.update_page_form_field_values(
                writer.pages[0], field_values, auto_regenerate=False
            )
            with open(out_path, "wb") as f:
                writer.write(f)
            result["success"] = True
            result["path"]    = out_path
        else:
            result["error"] = (
                "Checklist PDF has no AcroForm fillable fields. "
                "Open the PDF in Adobe Acrobat and add form fields with the "
                "exact names listed (Customer, Part#, Ticket#, etc.), then replace the file."
            )
    except Exception as e:
        result["error"] = str(e)

    return result


# ── Roll Tracker / Quality Control HTML ──────────────────────────────────────
def generate_roll_tracker(job_dir, job_data):
    """
    Generate the Quality Control HTML sheet and save it to the job root folder
    (same level as Data/, Print/, Proof/).

    Format matches the standard QC sheet:
      - Header: QUALITY CONTROL
      - Job Information grid (3-col): all job fields
      - Roll Tracking table: Roll#, Quantity, Serial Range, Start EPC, End EPC

    Requires UPC, quantity, LPR, start_serial.
    Returns dict: {success, path, error}
    """
    result = {"success": False, "path": None, "error": None}

    upc          = (job_data.get("upc") or "").strip()
    quantity     = int(job_data.get("quantity") or 0)
    lpr          = int(job_data.get("lpr") or 0)
    start_serial = int(job_data.get("start_serial") or 0)
    job_ticket   = str(job_data.get("job_ticket") or "")
    job_number   = str(job_data.get("job_number") or "")
    customer     = str(job_data.get("customer") or "")
    po_number    = str(job_data.get("po_number") or "")
    part_number  = str(job_data.get("part_number") or "")
    inlay_type   = str(job_data.get("inlay_type") or "")
    label_size   = str(job_data.get("label_size") or "")
    due_date     = str(job_data.get("due_date") or "")
    title        = str(job_data.get("title") or "")
    overage_pct  = float(job_data.get("overage_pct") or 0)

    if not upc or not quantity or not lpr or not start_serial:
        result["error"] = "UPC, quantity, LPR, and start serial are required for QC sheet"
        return result

    try:
        # Apply overage
        base_qty = quantity
        adj_qty  = quantity
        if overage_pct > 0: adj_qty = int(round(adj_qty * (1 + overage_pct / 100.0)))

        # Build roll rows
        rolls        = []
        current_ser  = start_serial
        roll_num     = 1
        remaining    = adj_qty

        while remaining > 0:
            rc         = min(lpr, remaining)
            ser_start  = current_ser
            ser_end    = current_ser + rc - 1
            epc_start  = generate_epc(upc, ser_start)
            epc_end    = generate_epc(upc, ser_end)
            rolls.append({
                "roll_num":   roll_num,
                "quantity":   rc,
                "ser_start":  ser_start,
                "ser_end":    ser_end,
                "epc_start":  short_epc(epc_start),
                "epc_end":    short_epc(epc_end),
            })
            current_ser += rc
            remaining   -= rc
            roll_num    += 1

        num_rolls = len(rolls)

        # Build roll table rows
        roll_rows_html = ""
        for r in rolls:
            roll_rows_html += f"""
<tr>
  <td class="roll-number">{r['roll_num']}</td>
  <td class="quantity">{r['quantity']:,}</td>
  <td class="serial-range">{r['ser_start']:,} - {r['ser_end']:,}</td>
  <td class="epc">{r['epc_start']}</td>
  <td class="epc">{r['epc_end']}</td>
</tr>"""

        # Info grid rows
        info_items = [
            ("Customer",       customer),
            ("Job Ticket #:",  job_ticket),
            ("PO #:",          po_number),
            ("Part #:",        part_number),
            ("Item:",          title),
            ("Due Date:",      due_date),
            ("UPC Number:",    upc),
            ("Inlay Type:",    inlay_type),
            ("Label Size:",    label_size),
            ("Base Quantity:", f"{base_qty:,}"),
            ("Total Quantity:",f"{adj_qty:,}"),
            ("Labels Per Roll:",f"{lpr:,}"),
        ]
        info_html = ""
        for label, value in info_items:
            info_html += (
                f'<div class="info-item">'
                f'<span class="label">{label}</span>'
                f' <span class="value">{value}</span>'
                f'</div>\n'
            )

        # File name: {Customer}-{PartNumber}-{PO}-QualityControl.html
        # matches the naming convention of the uploaded reference file
        safe = lambda s: s.replace(" ", "_").replace("/", "-").replace("\\", "-")
        fname_parts = [customer, part_number or job_ticket, po_number or job_number]
        fname = "-".join(p for p in fname_parts if p) + "-QualityControl.html"

        html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Quality Control Sheet - {customer} - {job_ticket}</title>
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
body {{
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
    font-size: 12pt; line-height: 1.4; color: #333; background: white;
}}
.qc-sheet {{ width: 100%; max-width: none; margin: 0 auto; padding: 0.3in; background: white; }}
.header {{
    text-align: center; margin-bottom: 0.1in;
    border-bottom: 3px solid #333; padding-bottom: 0.1in;
}}
.header h1 {{ font-size: 24pt; font-weight: bold; color: #333; margin-bottom: 0.1in; }}
.job-info-section, .roll-tracking-section {{ margin-bottom: 0.3in; }}
h2 {{
    font-size: 16pt; font-weight: bold; color: #333;
    margin-bottom: 0.15in; border-bottom: 1px solid #ccc; padding-bottom: 0.05in;
}}
.info-grid {{
    display: grid; grid-template-columns: 1fr 1fr 1fr;
    gap: 0.1in; margin-bottom: 0.2in;
}}
.info-item {{ display: flex; padding: 0.05in 0; }}
.label {{ font-weight: bold; width: 1.5in; flex-shrink: 0; }}
.value {{ border-bottom: 1px dotted #999; flex-grow: 1; min-height: 1.2em; }}
.roll-table {{
    width: 100%; border-collapse: collapse;
    font-size: 11pt; margin-bottom: 0.2in;
}}
.roll-table th, .roll-table td {{
    border: 1px solid #333; padding: 0.08in;
    text-align: center; vertical-align: middle;
}}
.roll-table th {{ background-color: #f5f5f5; font-weight: bold; font-size: 10pt; }}
.roll-number {{ font-weight: bold; background-color: #fafafa; }}
.serial-range {{ font-family: 'Courier New', monospace; font-size: 10pt; }}
.epc {{ font-family: 'Courier New', monospace; font-size: 9pt; }}
@page {{ size: letter; margin: 0.5in; }}
@media print {{
    body {{ font-size: 11pt; }}
    .qc-sheet {{ max-width: none; margin: 0; padding: 0; }}
    .header h1 {{ font-size: 20pt; }}
    h2 {{ font-size: 14pt; }}
    .roll-table {{ font-size: 10pt; page-break-inside: avoid; }}
    .roll-table th {{ font-size: 9pt; }}
    .roll-tracking-section {{ page-break-inside: avoid; }}
}}
</style>
</head>
<body>
<div class="qc-sheet">

  <div class="header">
    <h1>QUALITY CONTROL</h1>
  </div>

  <div class="job-info-section">
    <h2>Job Information</h2>
    <div class="info-grid">
{info_html}    </div>
  </div>

  <div class="roll-tracking-section">
    <h2>Roll Tracking &amp; Quality Control</h2>
    <table class="roll-table">
      <thead>
        <tr>
          <th>Roll #</th>
          <th>Quantity</th>
          <th>Serial Range</th>
          <th>Start EPC</th>
          <th>End EPC</th>
        </tr>
      </thead>
      <tbody>{roll_rows_html}
      </tbody>
    </table>
  </div>

</div>
</body>
</html>"""

        # Save to job root folder — not inside Print/
        out_path = os.path.join(job_dir, fname)
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(html)

        result["success"] = True
        result["path"]    = out_path

    except Exception as e:
        result["error"] = str(e)

    return result
