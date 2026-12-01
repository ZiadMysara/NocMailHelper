"""Generate synthetic demo Excel workbooks (data/tickets.xlsx and data/rules.xlsx)."""

import os
import zipfile
from xml.sax.saxutils import escape

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(BASE_DIR, "data")


def _col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def _write_minimal_xlsx(path: str, sheet_name: str, rows: list[list[str]]) -> None:
    """Write a valid single-sheet XLSX file using only the Python standard library."""
    os.makedirs(os.path.dirname(path), exist_ok=True)

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )

    row_xml_parts = []
    for r_idx, row in enumerate(rows, start=1):
        cells = []
        for c_idx, val in enumerate(row, start=1):
            if val == "" or val is None:
                continue
            ref = f"{_col_letter(c_idx)}{r_idx}"
            cells.append(
                f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>'
            )
        row_xml_parts.append(f'<row r="{r_idx}">{"".join(cells)}</row>')

    worksheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(row_xml_parts)}</sheetData>'
        "</worksheet>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/worksheets/sheet1.xml", worksheet)


def generate_all() -> None:
    tickets_rows = [
        ["Status", "Request ID", "Category", "Subject"],
        ["", "REQ-1001", "Network", "[REQ-1001] Packet Loss Investigation - Core Router 04"],
        ["", "REQ-1002", "Gateway", "[REQ-1002] Pending Vendor Confirmation - Gateway Timeout"],
        ["", "REQ-1003", "DNS", "[REQ-1003] Service Restored - Regional DNS"],
        ["", "REQ-1004", "Escalation", "[REQ-1004] High Priority Outage - Manual Handling Required"],
        ["D", "REQ-1005", "Access", "[REQ-1005] Previously Completed Ticket"],
    ]

    rules_headers = [
        "ID", "Name", "Contains", "NotContains", "From", "To", "CC", "ToOrCC",
        "StopRoleToOrCCOrFrom", "signature", "Text", "ReplacementSentence",
        "SendMailTo", "SendMailCC", "SendMailBCC", "LinkedRole",
    ]
    rules_rows = [
        rules_headers,
        [
            "1", "Partner Follow-Up Request", "update us on the below issue", "resolved",
            "vendor-support@partner-net.example", "", "", "",
            "vip-escalation@example.com", "FollowUp_Update",
            "Thank you for your message. Our operations team is actively investigating and will provide an update shortly.",
            "{{MESSAGE_PLACEHOLDER}}", "", "", "", "",
        ],
        [
            "2", "Awaiting Vendor Confirmation", "awaiting confirmation", "",
            "support-ops@example.com", "", "", "",
            "vip-escalation@example.com", "Escalation_Notice",
            "", "", "", "", "", "",
        ],
        [
            "3", "Service Restoration Audit Forward", "service restored", "",
            "alerts@monitoring.example", "", "", "",
            "", "Closure_Notice",
            "", "", "audit-log@example.com", "ops-leads@example.com", "", "",
        ],
    ]

    _write_minimal_xlsx(os.path.join(DATA_DIR, "tickets.xlsx"), "Tickets", tickets_rows)
    _write_minimal_xlsx(os.path.join(DATA_DIR, "rules.xlsx"), "EmailRoles", rules_rows)
    print("Generated synthetic data/tickets.xlsx and data/rules.xlsx")


if __name__ == "__main__":
    generate_all()
