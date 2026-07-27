#!/usr/bin/env python3
"""
generate_stp.py
================
Generate an ideal Software Test Plan (STP) Word document from JIRA ticket
details.

Usage
-----
1) From a config file (JSON):
       python generate_stp.py --config ticket.json --out MyTicket_STP.docx

2) Interactively (script prompts you for each field):
       python generate_stp.py --interactive --out MyTicket_STP.docx

3) Print a blank config template you can fill in:
       python generate_stp.py --make-template ticket.json

Dependencies
------------
    pip install python-docx --break-system-packages
"""

import argparse
import json
import sys
from datetime import date
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# --------------------------------------------------------------------------
# Config schema / template
# --------------------------------------------------------------------------

TEMPLATE = {
    "ticket_id": "PROJ-123",
    "summary": "Short one-line ticket summary",
    "issue_type": "Story",
    "priority": "High",
    "reporter": "Jane Doe",
    "assignee": "John Smith",
    "sprint": "Sprint 24",
    "fix_version": "v2.4.0",
    "components": ["Backend", "API"],
    "labels": ["regression", "api"],
    "description": (
        "Full description of the ticket / feature / bug as it appears in JIRA."
    ),
    "acceptance_criteria": [
        "Given <context>, when <action>, then <expected result>.",
        "Given <context>, when <action>, then <expected result>."
    ],
    "test_environment": "Staging (QA build), Chrome/Firefox latest, MySQL 8.0",
    "test_lead": "",
    "testers": [],
    "additional_notes": ""
}

ACCENT = RGBColor(0x1F, 0x4E, 0x79)   # dark blue used for headings/accents
GREY = RGBColor(0x59, 0x59, 0x59)


# --------------------------------------------------------------------------
# CLI helpers
# --------------------------------------------------------------------------

def prompt(msg, default=""):
    suffix = f" [{default}]" if default else ""
    val = input(f"{msg}{suffix}: ").strip()
    return val if val else default


def prompt_list(msg):
    print(f"{msg} (one per line, blank line to finish):")
    items = []
    while True:
        line = input("  - ").strip()
        if not line:
            break
        items.append(line)
    return items


def collect_interactive():
    data = {}
    print("\n=== JIRA Ticket Details ===\n")
    data["ticket_id"] = prompt("Ticket ID (e.g. PROJ-123)")
    data["summary"] = prompt("Summary")
    data["issue_type"] = prompt("Issue type (Story/Bug/Task)", "Story")
    data["priority"] = prompt("Priority", "Medium")
    data["reporter"] = prompt("Reporter")
    data["assignee"] = prompt("Assignee")
    data["sprint"] = prompt("Sprint")
    data["fix_version"] = prompt("Fix version")
    data["components"] = prompt("Components (comma separated)").split(",")
    data["components"] = [c.strip() for c in data["components"] if c.strip()]
    data["labels"] = prompt("Labels (comma separated)").split(",")
    data["labels"] = [l.strip() for l in data["labels"] if l.strip()]
    print("\nDescription (end with a blank line):")
    desc_lines = []
    while True:
        line = input()
        if not line:
            break
        desc_lines.append(line)
    data["description"] = "\n".join(desc_lines)
    data["acceptance_criteria"] = prompt_list("Acceptance criteria")
    data["test_environment"] = prompt("Test environment")
    data["test_lead"] = prompt("Test lead")
    data["testers"] = prompt("Testers (comma separated)").split(",")
    data["testers"] = [t.strip() for t in data["testers"] if t.strip()]
    data["additional_notes"] = prompt("Additional notes")
    return data


def load_config(path):
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    # fill any missing keys with template defaults so the rest of the
    # script never has to special-case a missing field
    merged = dict(TEMPLATE)
    merged.update(data)
    return merged


# --------------------------------------------------------------------------
# docx formatting helpers
# --------------------------------------------------------------------------

def set_cell_shading(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def style_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = ACCENT
    return h


def add_bottom_border(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "1F4E79")
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_labeled_row(table, label, value):
    row = table.add_row().cells
    row[0].text = label
    row[0].paragraphs[0].runs[0].bold = True
    row[1].text = str(value) if value else "-"
    return row


def add_bullets(doc, items, style="List Bullet"):
    if not items:
        doc.add_paragraph("None specified.", style="List Bullet")
        return
    for item in items:
        doc.add_paragraph(item, style=style)


def set_col_widths(table, widths_cm):
    table.autofit = False
    for row in table.rows:
        for cell, w in zip(row.cells, widths_cm):
            cell.width = Cm(w)


# --------------------------------------------------------------------------
# Section builders
# --------------------------------------------------------------------------

def build_title_page(doc, data):
    for _ in range(3):
        doc.add_paragraph()
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Software Test Plan")
    run.font.size = Pt(30)
    run.font.bold = True
    run.font.color.rgb = ACCENT

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run(f'{data["ticket_id"]} — {data["summary"]}')
    run.font.size = Pt(16)
    run.font.color.rgb = GREY

    for _ in range(6):
        doc.add_paragraph()

    meta_table = doc.add_table(rows=0, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(meta_table, [4, 8])
    add_labeled_row(meta_table, "Ticket ID", data["ticket_id"])
    add_labeled_row(meta_table, "Issue Type", data["issue_type"])
    add_labeled_row(meta_table, "Priority", data["priority"])
    add_labeled_row(meta_table, "Reporter", data["reporter"])
    add_labeled_row(meta_table, "Assignee", data["assignee"])
    add_labeled_row(meta_table, "Sprint", data["sprint"])
    add_labeled_row(meta_table, "Fix Version", data["fix_version"])
    add_labeled_row(meta_table, "Document Date", date.today().isoformat())
    add_labeled_row(meta_table, "Test Lead", data["test_lead"])

    doc.add_page_break()


def build_revision_history(doc):
    style_heading(doc, "Document Control", level=1)
    doc.add_paragraph("Revision History", style="Intense Quote")
    table = doc.add_table(rows=1, cols=4)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for i, h in enumerate(["Version", "Date", "Author", "Description"]):
        hdr[i].text = h
        hdr[i].paragraphs[0].runs[0].bold = True
        set_cell_shading(hdr[i], "1F4E79")
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    row = table.add_row().cells
    row[0].text = "1.0"
    row[1].text = date.today().isoformat()
    row[2].text = "Auto-generated"
    row[3].text = "Initial draft generated from JIRA ticket"
    doc.add_paragraph()


def build_introduction(doc, data):
    style_heading(doc, "1. Introduction", level=1)

    style_heading(doc, "1.1 Purpose", level=2)
    doc.add_paragraph(
        f'This Software Test Plan defines the testing approach, scope, resources '
        f'and schedule required to verify that ticket {data["ticket_id"]} '
        f'("{data["summary"]}") has been implemented correctly and meets its '
        f'acceptance criteria before release.'
    )

    style_heading(doc, "1.2 Ticket Description", level=2)
    for para in data["description"].split("\n") or [""]:
        if para.strip():
            doc.add_paragraph(para.strip())
    if not data["description"].strip():
        doc.add_paragraph("No description provided.")

    style_heading(doc, "1.3 Scope", level=2)
    doc.add_paragraph(
        "In scope: functionality directly related to the acceptance criteria "
        "and components listed below, along with directly affected integrations."
    )
    doc.add_paragraph("Components affected:", style="List Bullet")
    for c in data["components"] or ["Not specified"]:
        doc.add_paragraph(c, style="List Bullet 2")
    doc.add_paragraph(
        "Out of scope: unrelated modules, performance/load testing (unless "
        "explicitly listed in acceptance criteria), and third-party systems "
        "not directly touched by this change."
    )


def build_objectives(doc, data):
    style_heading(doc, "2. Test Objectives", level=1)
    doc.add_paragraph(
        "The primary objectives of this test cycle are to validate:"
    )
    if data["acceptance_criteria"]:
        for ac in data["acceptance_criteria"]:
            doc.add_paragraph(ac, style="List Bullet")
    else:
        doc.add_paragraph(
            "No acceptance criteria were provided in the ticket — objectives "
            "should be confirmed with the reporter before testing begins.",
            style="List Bullet",
        )
    doc.add_paragraph(
        "Additionally, verify that the change introduces no regressions in "
        "adjacent functionality within the affected components."
    )


def build_strategy(doc, data):
    style_heading(doc, "3. Test Approach / Strategy", level=1)

    levels = [
        ("Unit Testing", "Dev team validates individual functions/methods "
                           "touched by this change, run as part of CI."),
        ("Integration Testing", "Verify interaction between the changed "
                                 "component(s) and dependent services/modules."),
        ("Functional / System Testing", "Execute the test cases in Section 6 "
                                         "against the acceptance criteria."),
        ("Regression Testing", "Run the relevant regression suite for the "
                                "affected component(s) to confirm no "
                                "unrelated functionality has broken."),
        ("UAT (if applicable)", "Reporter/stakeholder sign-off once QA has "
                                 "completed functional testing."),
    ]
    table = doc.add_table(rows=1, cols=2)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    hdr[0].text, hdr[1].text = "Test Level", "Description"
    for c in hdr:
        c.paragraphs[0].runs[0].bold = True
        set_cell_shading(c, "1F4E79")
        c.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for level, desc in levels:
        row = table.add_row().cells
        row[0].text = level
        row[1].text = desc
    doc.add_paragraph()

    style_heading(doc, "3.1 Test Types", level=2)
    add_bullets(doc, [
        "Positive / happy-path testing",
        "Negative / boundary / edge-case testing",
        "Regression testing of affected components",
        "Cross-browser / cross-device testing (if UI-facing)",
        "API contract testing (if backend/API change)",
    ])


def build_environment(doc, data):
    style_heading(doc, "4. Test Environment", level=1)
    doc.add_paragraph(data["test_environment"] or "Not specified.")

    style_heading(doc, "4.1 Entry Criteria", level=2)
    add_bullets(doc, [
        f'Code for {data["ticket_id"]} merged and deployed to the test environment.',
        "Build is stable and smoke tests pass.",
        "Test cases in this document are reviewed and approved.",
        "Test data/environment is provisioned and accessible.",
    ])

    style_heading(doc, "4.2 Exit Criteria", level=2)
    add_bullets(doc, [
        "100% of test cases for this ticket executed.",
        "All acceptance criteria verified as met.",
        "No open High/Critical severity defects related to this ticket.",
        "Any Medium/Low defects triaged and explicitly deferred with sign-off.",
    ])


def build_test_cases(doc, data):
    style_heading(doc, "5. Test Cases", level=1)
    doc.add_paragraph(
        "The table below is seeded from the ticket's acceptance criteria. "
        "Expand each with detailed steps and test data before execution."
    )

    table = doc.add_table(rows=1, cols=6)
    table.style = "Light Grid Accent 1"
    headers = ["TC ID", "Title", "Preconditions", "Steps", "Expected Result", "Priority"]
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        hdr[i].paragraphs[0].runs[0].bold = True
        set_cell_shading(hdr[i], "1F4E79")
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    acs = data["acceptance_criteria"] or ["Verify core functionality described in the ticket."]
    for idx, ac in enumerate(acs, start=1):
        row = table.add_row().cells
        row[0].text = f'TC-{idx:02d}'
        row[1].text = f"Verify: {ac[:60]}{'...' if len(ac) > 60 else ''}"
        row[2].text = "System accessible; test user provisioned"
        row[3].text = "1. Set up preconditions\n2. Perform the action described\n3. Observe result"
        row[4].text = ac
        row[5].text = data["priority"] or "Medium"

    set_col_widths(table, [1.8, 3.2, 2.8, 3.5, 3.5, 1.7])
    doc.add_paragraph()
    doc.add_paragraph(
        "Negative-path note: for each positive test case above, add a "
        "corresponding negative/edge-case variant (invalid input, missing "
        "permissions, boundary values, concurrent access, etc.) as applicable.",
        style="Intense Quote",
    )


def build_roles(doc, data):
    style_heading(doc, "6. Roles & Responsibilities", level=1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    hdr[0].text, hdr[1].text = "Role", "Name"
    for c in hdr:
        c.paragraphs[0].runs[0].bold = True
        set_cell_shading(c, "1F4E79")
        c.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    add_labeled_row(table, "Test Lead", data["test_lead"])
    add_labeled_row(table, "Tester(s)", ", ".join(data["testers"]) if data["testers"] else "-")
    add_labeled_row(table, "Developer / Assignee", data["assignee"])
    add_labeled_row(table, "Reporter / Stakeholder", data["reporter"])


def build_risks(doc, data):
    style_heading(doc, "7. Risks & Mitigations", level=1)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for i, h in enumerate(["Risk", "Impact", "Mitigation"]):
        hdr[i].text = h
        hdr[i].paragraphs[0].runs[0].bold = True
        set_cell_shading(hdr[i], "1F4E79")
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    default_risks = [
        ("Acceptance criteria are incomplete or ambiguous", "Medium",
         "Clarify with reporter/PO before test execution begins."),
        ("Test environment unavailable or unstable", "High",
         "Confirm environment readiness as part of entry criteria."),
        ("Insufficient test data for edge cases", "Medium",
         "Prepare/seed test data ahead of execution."),
    ]
    for r in default_risks:
        row = table.add_row().cells
        for i, val in enumerate(r):
            row[i].text = val
    doc.add_paragraph()


def build_notes_and_signoff(doc, data):
    style_heading(doc, "8. Additional Notes", level=1)
    doc.add_paragraph(data["additional_notes"] or "None.")

    style_heading(doc, "9. Approval / Sign-off", level=1)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for i, h in enumerate(["Name", "Role", "Signature / Date"]):
        hdr[i].text = h
        hdr[i].paragraphs[0].runs[0].bold = True
        set_cell_shading(hdr[i], "1F4E79")
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for _ in range(3):
        table.add_row()


# --------------------------------------------------------------------------
# Main build
# --------------------------------------------------------------------------

def build_document(data, out_path):
    doc = Document()

    # base font
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    build_title_page(doc, data)
    build_revision_history(doc)
    build_introduction(doc, data)
    build_objectives(doc, data)
    build_strategy(doc, data)
    build_environment(doc, data)
    build_test_cases(doc, data)
    build_roles(doc, data)
    build_risks(doc, data)
    build_notes_and_signoff(doc, data)

    doc.save(out_path)
    return out_path


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Generate a Software Test Plan (.docx) from JIRA ticket details.")
    parser.add_argument("--config", help="Path to a JSON file with ticket details.")
    parser.add_argument("--interactive", action="store_true", help="Enter ticket details via prompts.")
    parser.add_argument("--make-template", metavar="PATH", help="Write a blank JSON config template to PATH and exit.")
    parser.add_argument("--out", default=None, help="Output .docx path (default: <TICKET_ID>_STP.docx)")
    args = parser.parse_args()

    if args.make_template:
        Path(args.make_template).write_text(json.dumps(TEMPLATE, indent=2), encoding="utf-8")
        print(f"Template written to {args.make_template}")
        return

    if args.config:
        data = load_config(args.config)
    elif args.interactive:
        data = collect_interactive()
    else:
        parser.print_help()
        print("\nError: provide --config <file.json>, --interactive, or --make-template <file.json>")
        sys.exit(1)

    if not data.get("ticket_id"):
        print("Error: ticket_id is required.")
        sys.exit(1)

    out_path = args.out or f'{data["ticket_id"]}_STP.docx'
    build_document(data, out_path)
    print(f"Software Test Plan generated: {out_path}")


if __name__ == "__main__":
    main()
