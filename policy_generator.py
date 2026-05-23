import json
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import date

# ── LOAD DATA ────────────────────────────────────────────────────

def load_json(filepath):
    with open(filepath, "r", encoding="utf-8") as f:
        return json.load(f)

# ── STYLING HELPERS ──────────────────────────────────────────────

def border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def header_cell(cell, text, bg="1F4E79", fg="FFFFFF", size=11):
    cell.value = text
    cell.font = Font(bold=True, color=fg, size=size)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center",
                                vertical="center",
                                wrap_text=True)
    cell.border = border()

def data_cell(cell, text, wrap=True, bold=False, color=None):
    cell.value = text
    cell.font = Font(bold=bold,
                     color=color if color else "000000")
    cell.alignment = Alignment(wrap_text=wrap,
                                vertical="top")
    cell.border = border()

# ── BUILD POLICY SHEET ───────────────────────────────────────────

def build_policy_sheet(wb, policy, org_name):
    """
    Creates one Excel sheet per policy.
    Each sheet has:
    - Policy header with metadata
    - ISO 27001 and BSI IT-Grundschutz control references
    - Requirements table with rationale and implementation
    """

    # Sheet name limited to 31 chars (Excel rule)
    sheet_name = policy["id"] + " " + policy["title"][:20]
    ws = wb.create_sheet(sheet_name)

    today = date.today()

    # ── POLICY HEADER ─────────────────────────────────────────────

    # Title bar
    ws.merge_cells("B2:H2")
    ws["B2"].value = policy["title"].upper()
    ws["B2"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["B2"].fill = PatternFill("solid", fgColor="1F4E79")
    ws["B2"].alignment = Alignment(horizontal="center",
                                    vertical="center")

    # Policy metadata
    meta = [
        ("Policy ID",        policy["id"]),
        ("Organisation",     org_name),
        ("Purpose",          policy["purpose"]),
        ("Scope",            policy["scope"]),
        ("Policy Owner",     policy["owner"]),
        ("Review Cycle",     policy["review_cycle"]),
        ("Effective Date",   today.strftime("%d %B %Y")),
        ("Next Review",      f"{today.year + 1}-{today.month:02d}-{today.day:02d}"),
        ("Version",          "1.0"),
        ("Status",           "Active"),
    ]

    GREY = PatternFill("solid", fgColor="F2F2F2")
    BLUE_LIGHT = PatternFill("solid", fgColor="D6E4F0")

    for i, (label, value) in enumerate(meta, start=3):
        label_cell = ws.cell(row=i, column=2)
        label_cell.value = label
        label_cell.font = Font(bold=True, size=10)
        label_cell.fill = BLUE_LIGHT
        label_cell.border = border()
        label_cell.alignment = Alignment(vertical="top")

        value_cell = ws.cell(row=i, column=3)
        value_cell.value = value
        value_cell.fill = GREY
        value_cell.border = border()
        value_cell.alignment = Alignment(wrap_text=True,
                                          vertical="top")
        ws.merge_cells(f"C{i}:H{i}")
        ws.row_dimensions[i].height = 30

    # ── CONTROL REFERENCES ────────────────────────────────────────

    ref_row = len(meta) + 4

    ws.cell(row=ref_row, column=2).value = "Control Framework References"
    ws.cell(row=ref_row, column=2).font = Font(bold=True,
                                                size=12,
                                                color="1F4E79")
    ws.merge_cells(f"B{ref_row}:H{ref_row}")

    ref_row += 1

    # ISO 27001 references
    header_cell(ws.cell(row=ref_row, column=2),
                "ISO 27001:2022 Controls", bg="2E75B6")
    ws.merge_cells(f"B{ref_row}:D{ref_row}")

    header_cell(ws.cell(row=ref_row, column=5),
                "BSI IT-Grundschutz Controls", bg="375623")
    ws.merge_cells(f"E{ref_row}:H{ref_row}")

    ref_row += 1

    iso_text = "  |  ".join(policy["iso_controls"])
    bsi_text = "  |  ".join(policy["bsi_controls"])

    iso_cell = ws.cell(row=ref_row, column=2)
    iso_cell.value = iso_text
    iso_cell.fill = PatternFill("solid", fgColor="E6F0FF")
    iso_cell.font = Font(bold=True, color="1F4E79")
    iso_cell.alignment = Alignment(horizontal="center",
                                    vertical="center")
    iso_cell.border = border()
    ws.merge_cells(f"B{ref_row}:D{ref_row}")

    bsi_cell = ws.cell(row=ref_row, column=5)
    bsi_cell.value = bsi_text
    bsi_cell.fill = PatternFill("solid", fgColor="E8F5E9")
    bsi_cell.font = Font(bold=True, color="375623")
    bsi_cell.alignment = Alignment(horizontal="center",
                                    vertical="center")
    bsi_cell.border = border()
    ws.merge_cells(f"E{ref_row}:H{ref_row}")

    ws.row_dimensions[ref_row].height = 25

    # ── REQUIREMENTS TABLE ────────────────────────────────────────

    req_row = ref_row + 2

    ws.cell(row=req_row, column=2).value = "Policy Requirements"
    ws.cell(row=req_row, column=2).font = Font(bold=True,
                                                size=12,
                                                color="1F4E79")
    ws.merge_cells(f"B{req_row}:H{req_row}")
    req_row += 1

    # Table headers
    req_headers = [
        "Req ID", "Requirement", "Rationale",
        "Implementation", "ISO Ref", "BSI Ref", "Priority"
    ]
    cols = [2, 3, 4, 5, 6, 7, 8]

    for col, h in zip(cols, req_headers):
        header_cell(ws.cell(row=req_row, column=col), h)

    ws.row_dimensions[req_row].height = 25
    req_row += 1

    # Priority colours
    priority_fills = {
        "Mandatory":    PatternFill("solid", fgColor="FFB3B3"),
        "Recommended":  PatternFill("solid", fgColor="FFE0A0"),
        "Optional":     PatternFill("solid", fgColor="B3FFB3"),
    }

    for req in policy["requirements"]:
        data_cell(ws.cell(row=req_row, column=2),
                  req["id"], bold=True)
        data_cell(ws.cell(row=req_row, column=3),
                  req["requirement"])
        data_cell(ws.cell(row=req_row, column=4),
                  req["rationale"])
        data_cell(ws.cell(row=req_row, column=5),
                  req["implementation"])
        data_cell(ws.cell(row=req_row, column=6),
                  req["iso_ref"])
        data_cell(ws.cell(row=req_row, column=7),
                  req["bsi_ref"])

        # Priority cell with colour
        pri_cell = ws.cell(row=req_row, column=8)
        pri_cell.value = req["priority"]
        pri_cell.fill = priority_fills.get(
            req["priority"],
            PatternFill("solid", fgColor="F2F2F2")
        )
        pri_cell.font = Font(bold=True)
        pri_cell.alignment = Alignment(horizontal="center",
                                        vertical="top")
        pri_cell.border = border()

        ws.row_dimensions[req_row].height = 60
        req_row += 1

    # ── COLUMN WIDTHS ─────────────────────────────────────────────
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 35
    ws.column_dimensions["D"].width = 30
    ws.column_dimensions["E"].width = 35
    ws.column_dimensions["F"].width = 12
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 14

    ws.freeze_panes = "B2"

# ── BUILD INDEX SHEET ────────────────────────────────────────────

def build_index_sheet(wb, policies_data):
    """
    Creates a cover sheet listing all policies
    with their IDs, owners, review dates and framework refs.
    This is what a real ISMS document register looks like.
    """
    ws = wb.active
    ws.title = "Policy Index"

    today = date.today()

    # Title
    ws.merge_cells("B2:I2")
    ws["B2"].value = f"ISMS Policy Register — {policies_data['organisation']}"
    ws["B2"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["B2"].fill = PatternFill("solid", fgColor="1F4E79")
    ws["B2"].alignment = Alignment(horizontal="center",
                                    vertical="center")
    ws.row_dimensions[2].height = 35

    ws["B3"].value = f"Generated: {today.strftime('%d %B %Y')}  |  Framework: ISO 27001:2022 + BSI IT-Grundschutz"
    ws["B3"].font = Font(italic=True, color="666666", size=10)
    ws.merge_cells("B3:I3")

    # Headers
    headers = [
        "Policy ID", "Policy Title", "Owner",
        "Review Cycle", "Effective Date", "Next Review",
        "ISO 27001 Controls", "BSI Controls", "Status"
    ]

    for i, h in enumerate(headers, 2):
        header_cell(ws.cell(row=5, column=i), h)

    ws.row_dimensions[5].height = 25

    # Policy rows
    status_fill = PatternFill("solid", fgColor="B3FFB3")

    for row_i, policy in enumerate(policies_data["policies"], start=6):
        next_year = f"{today.year + 1}-{today.month:02d}-{today.day:02d}"

        values = [
            policy["id"],
            policy["title"],
            policy["owner"],
            policy["review_cycle"],
            today.strftime("%d %B %Y"),
            next_year,
            ", ".join(policy["iso_controls"]),
            ", ".join(policy["bsi_controls"]),
            "Active"
        ]

        for col_i, val in enumerate(values, 2):
            cell = ws.cell(row=row_i, column=col_i)
            cell.value = val
            cell.border = border()
            cell.alignment = Alignment(wrap_text=True,
                                        vertical="top")

            if col_i == 10:  # Status column
                cell.fill = status_fill
                cell.font = Font(bold=True, color="375623")
                cell.alignment = Alignment(horizontal="center",
                                            vertical="top")

        ws.row_dimensions[row_i].height = 40

    # Column widths
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 30
    ws.column_dimensions["I"].width = 30
    ws.column_dimensions["J"].width = 12

# ── MAIN ─────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("Loading policy data...")
    policies_data = load_json("policies.json")

    print("Building ISMS Policy Register...")
    wb = openpyxl.Workbook()

    # Build index sheet first
    build_index_sheet(wb, policies_data)

    # Build one sheet per policy
    for policy in policies_data["policies"]:
        print(f"  Generating: {policy['id']} — {policy['title']}")
        build_policy_sheet(wb, policy, policies_data["organisation"])

    # Save
    today = date.today()
    filename = f"ISMS_Policy_Register_{today.strftime('%Y%m%d')}.xlsx"
    wb.save(filename)

    print(f"\nDone! Saved: {filename}")
    print(f"Sheets created: Policy Index + {len(policies_data['policies'])} policy sheets")
    print("\nPolicies generated:")
    for p in policies_data["policies"]:
        print(f"  {p['id']} — {p['title']}")