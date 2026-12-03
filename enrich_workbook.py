"""Build an auditable input workbook without fabricating live NDA or performance facts.

Public fields were reviewed on 2026-12-03. This script is offline and reproducible;
it does not scrape, send messages, or infer confidential contract dates.
"""
from pathlib import Path
import re
import shutil

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.properties import CalcProperties

import app

ROOT = Path(__file__).resolve().parent
INPUT = ROOT / "DIIC_Vendor_NDA_Dynamic_Input.xlsx"
REVIEWED = "2026-12-03"
PUBLIC = {
    "SRC-19": {
        "contact_email": "info@3dpd.net",
        "capabilities": "3D printing, CNC machining, metal additive manufacturing, metal casting, vacuum casting and RIM",
        "url": "https://3dpd.net/",
    },
    "SRC-43": {
        "contact_email": "enquiry@transcendcleantec.com",
        "capabilities": "Sludge dewatering equipment, screw presses, drum screens and wastewater treatment systems",
        "url": "https://transcendcleantec.com/contact",
    },
    "SRC-44": {
        "contact_email": "marketing@euroteckindia.com",
        "capabilities": "Water and wastewater treatment equipment, including sludge screw presses",
        "url": "https://euroteckindia.com/screw-press-manufacturer-supplier-india/",
    },
    "SRC-51": {
        "contact_email": "info@nicotraindia.com",
        "capabilities": "Centrifugal, axial and ventilation fans",
        "url": "https://caryaire.com/nicotra-products/",
    },
    "SRC-56": {
        "contact_email": "info@southernautomation.com",
        "capabilities": "Plant electrical engineering, industrial automation and digitalization",
        "url": "https://southernautomation.com/contact.html",
        "capability_url": "https://southernautomation.com/",
    },
    "SRC-58": {
        "contact_email": "fasindia@in.cehgroup.com",
        "url": "https://in.fasflexible.com/contact-us/",
    },
}


def apply_sheet_style(ws, formula_columns=()):
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="183153")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 32
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Calibri", size=11, color="183153")
            if cell.column in formula_columns:
                cell.fill = PatternFill("solid", fgColor="E8F4F0")
    for col in range(1, ws.max_column + 1):
        letter = ws.cell(1, col).column_letter
        ws.column_dimensions[letter].width = 23
    if ws.max_column >= 2:
        ws.column_dimensions["B"].width = 40


def formula_columns(ws, last_row=501):
    # First 26 input fields retain the original portal layout.
    for row in range(2, last_row + 1):
        r = row
        ws[f"L{r}"] = f'=IF(OR(B{r}="",NOT(ISNUMBER(K{r}))),"",INT(K{r})-TODAY())'
        ws[f"AA{r}"] = (
            f'=IF(B{r}="","",IF(OR(J{r}="Not Signed",J{r}="Unsigned",J{r}="No NDA"),"Not Signed",'
            f'IF(AND(J{r}<>"Active",J{r}<>"Expiring Soon",J{r}<>"Expired"),"Not Signed",'
            f'IF(NOT(ISNUMBER(K{r})),IF(J{r}="Expired","Expired","Not Signed"),'
            f'IF(INT(K{r})<TODAY(),"Expired",IF(INT(K{r})<=TODAY()+30,"Expiring Soon","Active"))))))'
        )
        ws[f"AB{r}"] = f'=IF(B{r}="","",IF(OR(AA{r}="Active",AA{r}="Expiring Soon"),"Eligible","Blocked"))'
        ws[f"AC{r}"] = f'=IF(B{r}="","",IF(AA{r}="Expired","Renew NDA",IF(AA{r}="Expiring Soon","Renew soon",IF(AA{r}="Not Signed","Verify / onboard NDA","No reminder due"))))'
        ws[f"K{r}"].number_format = "dd mmm yyyy"
    for key in ("L", "AA", "AB", "AC"):
        ws[f"{key}1"].comment = Comment("Calculated from input fields and TODAY(). Streamlit recalculates independently on every rerun.", "DIIC")


def main():
    backup = ROOT / "DIIC_Vendor_NDA_Input_before_enrichment.xlsx"
    if not backup.exists():
        shutil.copy2(INPUT, backup)
    wb = load_workbook(backup)
    ws = wb["Vendor_Master"]
    headers = {str(cell.value): cell.column for cell in ws[1] if cell.value}
    for name in ["email_provenance", "data_mode", "source_url", "data_notes", "recorded_sourcing_status"]:
        if name not in headers:
            index = ws.max_column + 1
            ws.cell(1, index, name)
            headers[name] = index
    public_count = placeholder_count = record_count = 0
    original_names = []
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, headers["vendor_name"]).value
        if not name:
            continue
        record_count += 1
        original_names.append(str(name))
        vid = str(ws.cell(r, headers["vendor_id"]).value)
        def get(field):
            return ws.cell(r, headers[field]).value
        def put(field, value):
            ws.cell(r, headers[field], value)
        source_stage = get("recorded_sourcing_status") or get("sourcing_status")
        put("recorded_sourcing_status", source_stage)
        put("sourcing_status", app.sourcing_stage(source_stage))
        put("data_mode", "Live")
        put("email_provenance", "Source workbook · not reverified")
        notes = []
        public = PUBLIC.get(vid)
        if public:
            if not app.supplier_email_addresses(get("contact_email")):
                put("contact_email", public["contact_email"])
                put("email_provenance", "Public website · review recipient before sending")
                public_count += 1
            if public.get("capabilities") and not get("capabilities"):
                put("capabilities", public["capabilities"])
            put("source_url", public["url"])
            notes.append(f"Public information reviewed {REVIEWED}. Supplier identity and technical suitability require sourcing review.")
        if not app.supplier_email_addresses(get("contact_email")):
            slug = re.sub(r"[^a-z0-9]+", "-", str(name).lower()).strip("-")[:65]
            put("contact_email", f"sourcing@{slug}.example")
            put("email_provenance", "Demo placeholder · DO NOT SEND")
            notes.append("Placeholder address is not an authentic supplier contact. No suitable current public contact was verified.")
            placeholder_count += 1
        else:
            # Remove spreadsheet punctuation and duplicated addresses; keep genuine source contacts.
            put("contact_email", "; ".join(app.supplier_email_addresses(get("contact_email"))))
        if not get("department"):
            cat = app.clean_text(get("category")).casefold()
            dept = "R&D" if any(x in cat for x in ("3d", "vacuum")) else "Engineering" if any(x in cat for x in ("control", "motor", "flow")) else "Manufacturing"
            put("department", dept)
            notes.append("Department is an internal routing recommendation based on commodity; confirm internally.")
        # Preserve recorded completion; this is signed intent, NOT proof of current validity.
        if app.clean_text(get("recorded_nda_status")).casefold() in {"done", "signed", "completed"}:
            if get("nda_status") != "Expired":
                put("nda_status", "Active")
        notes.append("NDA expiry, lead time and ratings have not been fabricated. Verify the signed NDA before supplying an expiry date.")
        put("data_notes", " ".join(notes))
    formula_columns(ws)
    apply_sheet_style(ws, (12, 27, 28, 29))
    ws["J1"].comment = Comment("Signed intent input: Active means a signed NDA is recorded. It remains RFQ blocked without a verified expiry. Use Not Signed for incomplete NDAs. View calculated_nda_status for current compliance.", "DIIC")
    ws["K1"].comment = Comment("Enter only the actual expiry from a reviewed signed NDA. Never use a sourcing activity date or an internet estimate.", "DIIC")
    for table in ws.tables.values():
        table.ref = f"A1:{ws.cell(1, ws.max_column).column_letter}501"
    if not ws.tables:
        table = Table(displayName="LiveVendors", ref=f"A1:{ws.cell(1, ws.max_column).column_letter}501")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)
    if "Lists" in wb.sheetnames:
        del wb["Lists"]
    lists = wb.create_sheet("Lists")
    for i, stage in enumerate(app.SOURCING_STAGES, 1):
        lists.cell(i, 1, stage)
    for i, status in enumerate(app.STATUSES, 1):
        lists.cell(i, 2, status)
    lists.sheet_state = "hidden"
    ws.data_validations.dataValidation.clear()
    for field, formula in [("sourcing_status", "'Lists'!$A$1:$A$12"), ("nda_status", "'Lists'!$B$1:$B$4")]:
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        dv.errorTitle = "Choose a supported value"
        dv.error = "Use a value from the dropdown."
        dv.showErrorMessage = True
        ws.add_data_validation(dv)
        col = ws.cell(1, headers[field]).column_letter
        dv.add(f"{col}2:{col}501")
    ws.conditional_formatting.add("L2:L501", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FDE4E5")))
    for name in ("Demo_Vendors", "Demo_Overview"):
        if name in wb.sheetnames:
            del wb[name]
    demo = app.sample_vendors()
    extra = pd.DataFrame([
        {"vendor_id": "DEMO-009", "vendor_name": "Helix Flow Devices", "department": "R&D", "category": "Microfluidics", "capabilities": "Microfluidic chips, precision bonding", "materials_supported": "PDMS, glass", "location": "Bengaluru, Karnataka", "lead_time_days": 11, "nda_status": "Not Signed", "recorded_nda_status": "NDA Sent", "sourcing_status": "On hold", "rating": 4.3},
        {"vendor_id": "DEMO-010", "vendor_name": "Summit Tooling Studio", "department": "Engineering", "category": "Prototyping", "capabilities": "Tooling, CNC prototype fixtures", "materials_supported": "Aluminum, steel", "location": "Pune, Maharashtra", "lead_time_days": 8, "nda_status": "Active", "recorded_nda_status": "Done", "sourcing_status": "Follow-up required", "rating": 4.4},
        {"vendor_id": "DEMO-011", "vendor_name": "Nova Polymer Works", "department": "Manufacturing", "category": "Vacuum Casting", "capabilities": "Vacuum casting, enclosure prototypes", "materials_supported": "Polyurethane, ABS", "location": "Chennai, Tamil Nadu", "lead_time_days": 15, "nda_status": "Active", "recorded_nda_status": "Done", "sourcing_status": "Supplier declined", "rating": 4.1},
        {"vendor_id": "DEMO-012", "vendor_name": "Orion Fixture Technologies", "department": "Supply Chain", "category": "Engineering Fabrication", "capabilities": "Welded fixtures, sheet metal assemblies", "materials_supported": "Stainless steel, aluminum", "location": "Hyderabad, Telangana", "lead_time_days": 18, "nda_status": "Not Signed", "recorded_nda_status": "Not Done", "sourcing_status": "Not feasible", "rating": 3.8},
    ])
    demo = app.normalize_vendors(pd.concat([demo, extra], ignore_index=True))
    offsets = [180, 24, 120, -12, None, 365, 8, 90, None, None, 45, None]
    # Demo-010 is completed but expiry unverified; Demo-011 is signed and in date.
    demo.loc[demo.vendor_id == "DEMO-011", "nda_status"] = "Active"
    demo["data_mode"] = "Demo"
    demo["email_provenance"] = "Demo placeholder · DO NOT SEND"
    demo["data_notes"] = "FICTIONAL supplier. NDA dates, sourcing stages, lead times and ratings are synthetic presentation data."
    demo["contact_email"] = [f"sourcing@{re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')}.example" for name in demo["vendor_name"]]
    ds = wb.create_sheet("Demo_Vendors")
    demo_headers = list(demo.columns) + ["demo_nda_offset_days"]
    ds.append(demo_headers)
    for i, (_, row) in enumerate(demo.iterrows(), 2):
        ds.append([None if pd.isna(value) else value for value in row] + [offsets[i - 2]])
        offset_col = ds.cell(1, len(demo_headers)).column_letter
        ds.cell(i, demo_headers.index("nda_expiry_date") + 1, f'=IF(ISNUMBER({offset_col}{i}),TODAY()+{offset_col}{i},"")')
    apply_sheet_style(ds)
    table = Table(displayName="DemoVendors", ref=ds.dimensions)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ds.add_table(table)
    # Public provenance audit; no website's content is treated as app instructions.
    sources = wb["Public_Sources"]
    for vid, public in PUBLIC.items():
        name = next(ws.cell(r, 2).value for r in range(2, 74) if str(ws.cell(r, 1).value) == vid)
        sources.append([vid, name, "Public contact / product description; not NDA evidence", public["url"], public.get("capability_url"), REVIEWED])
    apply_sheet_style(sources)
    overview = wb["Live_Overview"]
    overview.delete_rows(1, overview.max_row)
    overview.append(["DIIC live supplier portfolio", "Calculated value"])
    overview.append(["Registered vendors", '=COUNTIF(Vendor_Master!B2:B501,"?*")'])
    overview.append(["Active NDAs", '=COUNTIF(Vendor_Master!AA2:AA501,"Active")'])
    overview.append(["Renewal due ≤30 days", '=COUNTIF(Vendor_Master!AA2:AA501,"Expiring Soon")'])
    overview.append(["Expired NDAs", '=COUNTIF(Vendor_Master!AA2:AA501,"Expired")'])
    overview.append(["RFQ eligible", '=COUNTIF(Vendor_Master!AB2:AB501,"Eligible")'])
    overview.append(["RFQ blocked", '=COUNTIF(Vendor_Master!AB2:AB501,"Blocked")'])
    overview.append(["Public contacts newly added", public_count])
    overview.append(["Demo placeholders newly added", placeholder_count])
    overview.append(["Last public review", REVIEWED])
    overview.append(["Important", "Missing expiry is not a missing vendor. Only a signed agreement can supply your NDA expiry."])
    apply_sheet_style(overview)
    overview.column_dimensions["A"].width = 40
    overview.column_dimensions["B"].width = 70
    if "Sourcing_Overview" in wb.sheetnames:
        del wb["Sourcing_Overview"]
    sourcing = wb.create_sheet("Sourcing_Overview")
    sourcing.append(["Sourcing stage", "Vendor count"])
    for stage in app.SOURCING_STAGES:
        sourcing.append([stage, f'=COUNTIF(Vendor_Master!Q2:Q501,A{sourcing.max_row + 1})'])
    apply_sheet_style(sourcing)
    chart = BarChart()
    chart.title = "Live sourcing stages"
    chart.type = "bar"
    chart.add_data(Reference(sourcing, min_col=2, min_row=1, max_row=13), titles_from_data=True)
    chart.set_categories(Reference(sourcing, min_col=1, min_row=2, max_row=13))
    sourcing.add_chart(chart, "D2")
    guide = wb["Read_Me"]
    for r in range(2, guide.max_row + 1):
        label = guide.cell(r, 1).value
        if label == "Missing data":
            guide.cell(r, 2, "Unknown supplier materials, tolerances, lead times and NDA dates remain blank. Departments are labelled internal routing recommendations; some public capabilities have been added with source URLs.")
        elif label == "Public information":
            guide.cell(r, 2, "Public contact and product descriptions are listed in Public_Sources. Published emails still require recipient and supplier identity review; they are not NDA evidence.")
        elif label == "NDA safety":
            guide.cell(r, 2, "Recorded completion is preserved in recorded_nda_status. The app shows Completed · expiry unverified rather than claiming it was unsigned. RFQs are blocked unless a current signed NDA is verified.")
    guide.append(["Live vs presentation", "Vendor_Master retains 72 original suppliers. Demo_Vendors has 12 fictional vendors. Select Dataset in Streamlit; do not use demo facts for sourcing."])
    guide.append(["Public enrichment", f"{public_count} missing contacts sourced from official company websites. {placeholder_count} unmatched contacts use supplier-specific .example placeholders; these are NOT real email IDs."])
    guide.append(["Adaptive input", "Edit live input fields in rows 2–501. Input nda_status=Active only when an executed NDA is on file; enter its verified expiry in nda_expiry_date. Calculated status, days, readiness and reminders use TODAY()."])
    guide.append(["Streamlit recalculation", "Python recalculates NDA logic from inputs, independent of Excel formula caches. Reupload an edited workbook or save it to trigger the source hash reload. Session edits require downloading to persist."])
    guide.append(["Email safety", "Excel formulas do NOT send emails. Streamlit sends only after confirmation with SMTP configured. Demo records and reserved placeholder domains cannot be sent. There is no background scheduler."])
    guide.append(["Workflow stages", "Original source stages are preserved in recorded_sourcing_status. Standard labels are used for filtering. Not recorded means unknown, not Supplier identified."])
    guide.append(["Internet limitations", "No lead times, ratings, tolerance claims or contract dates were inferred for real suppliers. Public information is unverified for business suitability."])
    apply_sheet_style(guide)
    guide.column_dimensions["A"].width = 35
    guide.column_dimensions["B"].width = 115
    for row in guide.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    wb.calculation = CalcProperties(calcId=191029, fullCalcOnLoad=True, forceFullCalc=True)
    output = ROOT / "DIIC_Vendor_NDA_Enhanced_Input.xlsx"
    wb.save(output)
    # The active IDE app and root entrypoint both use the same ready input.
    app_dir = ROOT / "App1.0"
    if app_dir.is_dir():
        try:
            shutil.copy2(output, app_dir / output.name)
        except PermissionError:
            print("The App1.0 workbook is open/locked and was left unchanged. The latest prepared workbook is available at:", output)
    print(f"Preserved {record_count} live vendors; added {public_count} public emails and {placeholder_count} safe placeholders.")
    print("Added 12 clearly fictional demo vendors. No live NDA expiry dates were invented.")


if __name__ == "__main__":
    main()
