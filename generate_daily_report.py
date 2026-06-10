from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Title
title = doc.add_heading("Daily Report — Wednesday, June 10, 2026", level=0)
subtitle = doc.add_paragraph("Freedom Behavioral Hospital – Bunkie | Facilities/Compliance")
subtitle.runs[0].bold = True
subtitle.runs[0].font.size = Pt(12)

# Section 1: Schedule
doc.add_heading("1. Today's Schedule", level=1)
schedule = [
    ("8:00–8:30 AM", "Vehicle Daily Pre-Use Inspections (2 vehicles)", "—"),
    ("9:00–10:00 AM", "Daily Plant Rounds (Jotform)", "—"),
    ("9:00–10:00 AM", "Daily Inspections", "—"),
    ("9:00–10:00 AM", "Daily EOC Rounds", "Facility"),
    ("9:30–10:30 AM", "Wastewater Treatment Plant + Chlorine Dosing (30 tabs)", "—"),
    ("10:00–11:00 AM", "Monthly Safety Meeting", "Admin Bldg Conf Rm"),
    ("10:30–11:00 AM", "Town Hall Meeting", "Training Room"),
    ("11:00 AM–12:00 PM", "General Work Orders", "—"),
    ("12:00–12:30 PM", "Lunch", "—"),
    ("12:30–1:30 PM", "Fire / Life Safety Checks", "—"),
    ("1:30–2:30 PM", "Weekly Fire Pump Inspection", "Sprinkler Riser Rm"),
    ("2:30–3:00 PM", "Emergency Repairs (block)", "—"),
    ("3:00–4:00 PM", "Compliance Documentation", "Office"),
    ("3:00–4:00 PM", "Weekly/Monthly PM's (as scheduled)", "MS Teams"),
    ("4:00–4:30 PM", "Daily Standdown", "Conference"),
]

table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
hdr_cells = table.rows[0].cells
hdr_cells[0].text = "Time"
hdr_cells[1].text = "Item"
hdr_cells[2].text = "Location"
for cell in hdr_cells:
    for p in cell.paragraphs:
        for r in p.runs:
            r.bold = True

bold_items = {"Monthly Safety Meeting", "Fire / Life Safety Checks", "Weekly Fire Pump Inspection"}

for time_str, item, loc in schedule:
    row_cells = table.add_row().cells
    row_cells[0].text = time_str
    row_cells[1].text = item
    row_cells[2].text = loc
    if item in bold_items:
        for p in row_cells[1].paragraphs:
            for r in p.runs:
                r.bold = True

note = doc.add_paragraph()
note_run = note.add_run("Note: the 9:00 AM blocks (Plant Rounds/Inspections/EOC Rounds) overlap — likely the same morning sweep tracked across different forms.")
note_run.italic = True
note_run.font.size = Pt(9)

# Section 2: Open Tasks / Work Orders
doc.add_heading("2. Open Tasks / Work Orders (Prioritized)", level=1)
tasks = [
    "Wastewater discharge follow-up — this morning's WWTP entry notes \"high flow coming out discharge, rained ~1\" overnight\" + 30 chlorine tablets added. Confirm discharge is back within normal limits before end of shift (potential permit/effluent compliance issue).",
    "Daily Plant Rounds Jotform — last logged completion on file is 6/2/26; confirm today's round is submitted.",
    "General Work Orders (11–12) — review queue, triage anything tagged urgent/life-safety first.",
    "Emergency Repairs block (2:30–3:00) — no ticket detail attached; confirm scope before the slot.",
    "Compliance Documentation (3–4 PM) — close out today's fire pump and safety meeting paperwork in this block.",
]
for t in tasks:
    doc.add_paragraph(t, style="List Number")

email_note = doc.add_paragraph()
email_run = email_note.add_run("(Email-sourced work orders/hazard reports not included — Gmail connector unavailable.)")
email_run.italic = True
email_run.font.size = Pt(9)

# Section 3: Top 3 Risks
doc.add_heading("3. Top 3 Risks Today", level=1)
risks = [
    ("Fire/Life Safety Checks + Weekly Fire Pump Inspection (12:30–2:30)",
     "NFPA 25 weekly fire pump test + EC.02.03.05 life-safety rounds. Any deficiency is an immediate patient/life-safety and Joint Commission/CMS exposure — top priority if either turns up a finding."),
    ("WWTP high-flow discharge after rain event",
     "Regulatory/environmental exposure (potential permit exceedance) plus operational risk if plant capacity is strained; confirm resolution."),
    ("Unscoped \"Emergency Repairs\" block + General Work Orders backlog",
     "Operational disruption risk; re-rank above #2 if any item touches life-safety equipment (fire alarm, generator, nurse call)."),
]
for heading, body in risks:
    p = doc.add_paragraph(style="List Number")
    run = p.add_run(heading + " — ")
    run.bold = True
    p.add_run(body)

# Section 4: Recurring Compliance Items
doc.add_heading("Recurring Compliance Items Due This Week", level=1)
recurring = [
    ("Weekly Fire Pump Inspection (NFPA 25)", "due today."),
    ("Monthly Safety Meeting", "due today (monthly cadence)."),
    ("Weekly/Monthly PM's", "scheduled today; confirm monthly items aren't slipping."),
    ("Town Hall Meeting", "recurring weekly (last instance 6/3)."),
]
for heading, body in recurring:
    p = doc.add_paragraph(style="List Bullet")
    run = p.add_run(heading + " — ")
    run.bold = True
    p.add_run(body)

doc.save("/home/user/KBH-Legacy-Farms/Daily_Report_2026-06-10_FBH_Bunkie.docx")
print("done")
