import os
import io
from datetime import datetime
from flask import Flask, request, send_file, jsonify
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ─── Hagerstone Brand Colors ─────────────────────────────────────────────────
HEADER_DARK   = "1C2833"   # dark navy — title rows
HEADER_MID    = "2E4057"   # mid navy — section headers
ACCENT_GOLD   = "C9A84C"   # Hagerstone gold
WHITE         = "FFFFFF"
LIGHT_GRAY    = "F2F3F4"
MED_GRAY      = "D5D8DC"

# Confidence colors (light backgrounds, readable text)
HIGH_FILL     = "D5F5E3"   # light green  → high confidence
MED_FILL      = "FEF9E7"   # light yellow → medium confidence
LOW_FILL      = "FDEBD0"   # light orange → low confidence
TOTAL_FILL    = "EBF5FB"   # light blue   → totals row

# ─── Border Helper ────────────────────────────────────────────────────────────
def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def thick_bottom():
    thin = Side(style="thin", color="CCCCCC")
    thick = Side(style="medium", color="2E4057")
    return Border(left=thin, right=thin, top=thin, bottom=thick)

# ─── Cell Helpers ─────────────────────────────────────────────────────────────
def hdr(ws, cell_ref, value, bg=HEADER_DARK, fg=WHITE, bold=True, size=11, align="left", wrap=False):
    c = ws[cell_ref]
    c.value = value
    c.font = Font(name="Calibri", bold=bold, size=size, color=fg)
    c.fill = PatternFill(fill_type="solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = thin_border()
    return c

def cell(ws, cell_ref, value, bg=WHITE, bold=False, size=10, align="left", num_fmt=None):
    c = ws[cell_ref]
    c.value = value
    c.font = Font(name="Calibri", bold=bold, size=size, color="1C1C1C")
    c.fill = PatternFill(fill_type="solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    c.border = thin_border()
    if num_fmt:
        c.number_format = num_fmt
    return c

# ─── Sheet 1: BOQ Summary ─────────────────────────────────────────────────────
def build_summary_sheet(wb, data):
    ws = wb.active
    ws.title = "BOQ Summary"
    ws.sheet_view.showGridLines = False

    totals   = data.get("totals", {})
    meta_gen = data.get("generatedAt", datetime.now().isoformat())[:10]
    proj     = data.get("projectName", "Floor Plan BOQ")
    proc_by  = data.get("processedBy", "n8n BOQ Automation")

    # ── Title block ──
    ws.row_dimensions[1].height = 40
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 18
    ws.merge_cells("A1:G1")
    hdr(ws, "A1", "BILL OF QUANTITIES — PHASE 1", bg=HEADER_DARK, size=16, align="center")
    ws.merge_cells("A2:G2")
    hdr(ws, "A2", f"Project: {proj}", bg=HEADER_MID, size=12, align="left")
    ws.merge_cells("A3:D3")
    hdr(ws, "A3", f"Processed by: {proc_by}", bg=HEADER_MID, size=10, bold=False)
    ws.merge_cells("E3:G3")
    hdr(ws, "E3", f"Generated: {meta_gen}", bg=HEADER_MID, size=10, bold=False, align="right")

    # ── Spacer ──
    ws.row_dimensions[4].height = 10

    # ── Section header ──
    ws.row_dimensions[5].height = 26
    ws.merge_cells("A5:G5")
    hdr(ws, "A5", "QUANTITY SUMMARY", bg=ACCENT_GOLD, fg="1C1C1C", size=12, align="center")

    # ── Column headers ──
    ws.row_dimensions[6].height = 30
    for col, label in zip(["A","B","C","D","E"], ["Category","Total Quantity","Unit","Notes","Confidence Notes"]):
        hdr(ws, f"{col}6", label, bg=HEADER_MID, size=10, align="center")
    ws.merge_cells("E6:G6")

    # ── Data rows ──
    summary_rows = [
        ("Flooring",               totals.get("totalFlooringSqft", 0),      "sqft",  "Floor area per room"),
        ("Flooring (metric)",       totals.get("totalFlooringSqm", 0),       "sqm",   "Same area in sqm"),
        ("False Ceiling",           totals.get("totalCeilingSqft", 0),       "sqft",  "Equals floor area (flat ceiling assumed)"),
        ("Wall Area",               totals.get("totalWallAreaSqft", 0),      "sqft",  "Perimeter x 9ft ceiling height"),
        ("Wall Perimeter",          totals.get("totalPerimeterRft", 0),      "RFT",   "Running feet of walls"),
        ("High-Confidence Area",    totals.get("highConfidenceAreaSqft", 0), "sqft",  "Rooms with clearly annotated dims"),
    ]

    verify_ids = totals.get("roomsNeedingVerification", [])
    verify_count = len(verify_ids)

    for i, (cat, qty, unit, note) in enumerate(summary_rows):
        row = 7 + i
        ws.row_dimensions[row].height = 22
        cell(ws, f"A{row}", cat, bg=LIGHT_GRAY, bold=True, size=10)
        cell(ws, f"B{row}", round(float(qty or 0), 2), bg=WHITE, size=10, align="center", num_fmt="#,##0.00")
        cell(ws, f"C{row}", unit, bg=WHITE, size=10, align="center")
        ws.merge_cells(f"D{row}:G{row}")
        cell(ws, f"D{row}", note, bg=WHITE, size=10)

    # Verification note
    note_row = 7 + len(summary_rows) + 1
    ws.row_dimensions[note_row].height = 22
    ws.merge_cells(f"A{note_row}:G{note_row}")
    msg = f"⚠️  {verify_count} room(s) need manual dimension verification — see 'Needs Verification' sheet." if verify_count > 0 \
          else "✅  All rooms have high or medium confidence dimension readings."
    bg = LOW_FILL if verify_count > 0 else HIGH_FILL
    cell(ws, f"A{note_row}", msg, bg=bg, bold=True, size=10)

    # ── Column widths ──
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 18
    ws.column_dimensions["G"].width = 18

# ─── Sheet 2: Detailed BOQ ────────────────────────────────────────────────────
def build_detail_sheet(wb, data):
    ws = wb.create_sheet("Detailed BOQ")
    ws.sheet_view.showGridLines = False

    spaces = data.get("spaces", [])
    totals = data.get("totals", {})

    # ── Title ──
    ws.row_dimensions[1].height = 30
    ws.merge_cells("A1:L1")
    hdr(ws, "A1", "ROOM-WISE BOQ — PHASE 1 (FLOORING · CEILING · WALLS)", bg=HEADER_DARK, size=13, align="center")

    # ── Column headers ──
    ws.row_dimensions[2].height = 38
    detail_headers = [
        ("A", "S.No",          8),
        ("B", "Room / Space",  24),
        ("C", "Type",          14),
        ("D", "Length (mm)",   13),
        ("E", "Width (mm)",    13),
        ("F", "Annotation",    18),
        ("G", "Flooring\n(sqft)", 14),
        ("H", "Ceiling\n(sqft)",  14),
        ("I", "Wall Area\n(sqft)", 14),
        ("J", "Perimeter\n(RFT)",  13),
        ("K", "Confidence", 13),
        ("L", "Notes",       25),
    ]
    for col, label, width in detail_headers:
        hdr(ws, f"{col}2", label, bg=HEADER_MID, size=9, align="center", wrap=True)
        ws.column_dimensions[col].width = width

    # ── Data rows ──
    conf_fill = {"high": HIGH_FILL, "medium": MED_FILL, "low": LOW_FILL}

    for space in spaces:
        row = int(space.get("id", 1)) + 2
        ws.row_dimensions[row].height = 20
        conf  = str(space.get("confidence", "low")).lower()
        bg    = conf_fill.get(conf, WHITE)
        conf_label = conf.upper()

        cell(ws, f"A{row}", space.get("id", ""),         bg=bg, align="center", size=9)
        cell(ws, f"B{row}", space.get("name", ""),       bg=bg, bold=True, size=10)
        cell(ws, f"C{row}", space.get("type", ""),       bg=bg, size=9)
        cell(ws, f"D{row}", space.get("lengthMm", ""),   bg=bg, align="center", size=9)
        cell(ws, f"E{row}", space.get("widthMm", ""),    bg=bg, align="center", size=9)
        cell(ws, f"F{row}", space.get("rawAnnotation",""), bg=bg, size=9)
        cell(ws, f"G{row}", round(float(space.get("flooringQty",0) or 0), 2),  bg=bg, align="center", num_fmt="#,##0.00", size=9)
        cell(ws, f"H{row}", round(float(space.get("ceilingQty",0) or 0), 2),   bg=bg, align="center", num_fmt="#,##0.00", size=9)
        cell(ws, f"I{row}", round(float(space.get("wallAreaQty",0) or 0), 2),  bg=bg, align="center", num_fmt="#,##0.00", size=9)
        cell(ws, f"J{row}", round(float(space.get("perimeterRft",0) or 0), 2), bg=bg, align="center", num_fmt="#,##0.00", size=9)
        cell(ws, f"K{row}", conf_label, bg=bg, align="center", bold=True, size=9)
        cell(ws, f"L{row}", space.get("notes",""),       bg=bg, size=9)

    # ── Totals row ──
    total_row = len(spaces) + 3
    ws.row_dimensions[total_row].height = 24
    cell(ws, f"A{total_row}", "TOTAL", bg=TOTAL_FILL, bold=True, size=10)
    ws.merge_cells(f"A{total_row}:F{total_row}")
    for col, key in [("G","totalFlooringSqft"),("H","totalCeilingSqft"),("I","totalWallAreaSqft"),("J","totalPerimeterRft")]:
        val = round(float(totals.get(key, 0) or 0), 2)
        cell(ws, f"{col}{total_row}", val, bg=TOTAL_FILL, bold=True, align="center", num_fmt="#,##0.00", size=10)

    # ── Legend ──
    legend_row = total_row + 2
    ws.row_dimensions[legend_row].height = 18
    ws.merge_cells(f"A{legend_row}:L{legend_row}")
    hdr(ws, f"A{legend_row}", "LEGEND:", bg=HEADER_MID, size=9, bold=True)
    for i, (label, bg) in enumerate([("HIGH — Both dims clearly visible", HIGH_FILL), ("MEDIUM — One dim inferred", MED_FILL), ("LOW — No dims visible, verify manually", LOW_FILL)]):
        r = legend_row + 1 + i
        ws.row_dimensions[r].height = 16
        ws.merge_cells(f"A{r}:L{r}")
        cell(ws, f"A{r}", f"  {label}", bg=bg, size=9)

# ─── Sheet 3: Needs Verification ─────────────────────────────────────────────
def build_verification_sheet(wb, data):
    ws = wb.create_sheet("Needs Verification")
    ws.sheet_view.showGridLines = False

    spaces   = data.get("spaces", [])
    verify_ids = data.get("totals", {}).get("roomsNeedingVerification", [])

    ws.row_dimensions[1].height = 30
    ws.merge_cells("A1:F1")
    hdr(ws, "A1", "ROOMS REQUIRING MANUAL DIMENSION VERIFICATION", bg=HEADER_DARK, size=13, align="center")

    verify_spaces = [s for s in spaces if s.get("id") in verify_ids]

    if not verify_spaces:
        ws.row_dimensions[2].height = 28
        ws.merge_cells("A2:F2")
        cell(ws, "A2", "✅  All rooms have sufficient dimension data. No manual verification required.", bg=HIGH_FILL, bold=True, size=11)
    else:
        # Headers
        ws.row_dimensions[2].height = 28
        for col, label, width in [("A","S.No",8),("B","Room Name",22),("C","Confidence",13),("D","Issue",35),("E","Suggested Action",32),("F","Notes from Claude",30)]:
            hdr(ws, f"{col}2", label, bg=HEADER_MID, size=10, align="center")
            ws.column_dimensions[col].width = width

        for i, s in enumerate(verify_spaces):
            row = i + 3
            ws.row_dimensions[row].height = 22
            conf = str(s.get("confidence","low")).lower()
            issue = "Dimension annotations not clearly visible" if conf == "low" else "One or more dimensions inferred — verify"
            action = "Open AutoCAD drawing and manually note L×W in mm, update in BOQ"
            bg = LOW_FILL if conf == "low" else MED_FILL
            cell(ws, f"A{row}", s.get("id",""),      bg=bg, align="center", size=9)
            cell(ws, f"B{row}", s.get("name",""),    bg=bg, bold=True, size=10)
            cell(ws, f"C{row}", conf.upper(),         bg=bg, align="center", size=9)
            cell(ws, f"D{row}", issue,                bg=bg, size=9)
            cell(ws, f"E{row}", action,               bg=bg, size=9)
            cell(ws, f"F{row}", s.get("notes",""),   bg=bg, size=9)

# ─── Main Generator ───────────────────────────────────────────────────────────
def create_boq_excel(data):
    wb = openpyxl.Workbook()
    build_summary_sheet(wb, data)
    build_detail_sheet(wb, data)
    build_verification_sheet(wb, data)
    return wb

# ─── Flask Routes ─────────────────────────────────────────────────────────────
@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "BOQ Excel Generator Phase 1"}), 200

@app.route("/generate-boq-excel", methods=["POST"])
def generate_excel():
    try:
        data = request.get_json(force=True)
        if not data:
            return jsonify({"error": "No JSON body received"}), 400

        # Support both wrapped {excelPayload: {...}} and direct {...}
        payload = data.get("excelPayload", data)

        wb = create_boq_excel(payload)

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        proj = payload.get("projectName", "Layout") or "Layout"
        safe_name = "".join(c if c.isalnum() or c in " _-" else "_" for c in proj)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        filename  = f"BOQ_{safe_name}_{timestamp}.xlsx"

        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=filename
        )
    except Exception as e:
        import traceback
        print("ERROR:", traceback.format_exc())
        return jsonify({"error": str(e)}), 500

# ─── Run ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)