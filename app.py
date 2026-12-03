"""DIIC vendor discovery and NDA compliance portal.

Run with: python app.py (automatically starts Streamlit)
Or with: python -m streamlit run app.py
Workbook data and newly onboarded vendors remain in the current browser session only.
Emails are sent only after an explicit action with configured SMTP credentials.
The matcher does not call an external AI service.
"""
from __future__ import annotations

import hashlib
import os
import re
import smtplib
import ssl
import subprocess
import sys
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

WORKBOOK = Path("Hackathon_ID25_DIIC_Vendor_NDA_Data.xlsx")
SOURCING_WORKBOOK = Path("FILES_FOLDER/Sourcing Dashboard.xlsx")
DYNAMIC_WORKBOOK = Path("DIIC_Vendor_NDA_Dynamic_Input.xlsx")
ENHANCED_WORKBOOK = Path("DIIC_Vendor_NDA_Enhanced_Input.xlsx")
APP_DIR = Path(__file__).resolve().parent
COLUMNS = ["vendor_id", "vendor_name", "department", "category", "capabilities",
           "materials_supported", "tolerance_or_spec", "location", "lead_time_days",
           "nda_status", "nda_expiry_date", "days_to_expiry", "rating", "contact_person", "contact_email",
           "recorded_nda_status", "sourcing_status", "next_steps", "contact_phone",
           "address", "industry_type", "quote_count", "sourcing_rating_10",
           "remarks", "ongoing_projects", "quote_cost", "email_provenance", "data_mode",
           "source_url", "data_notes", "recorded_sourcing_status"]
STATUSES = ["Active", "Expiring Soon", "Expired", "Not Signed"]
SOURCING_STAGES = ["Not recorded", "Supplier identified", "RFQ sent", "Awaiting quotation",
                   "Quotation received", "Commercial review", "Negotiation", "Approved",
                   "Follow-up required", "On hold", "Supplier declined", "Not feasible"]
SAMPLE_REQUESTS = [
    "Transparent acrylic flow-visualization manifold with ±0.05 mm tolerance for CFD testing",
    "CNC machined aluminum enclosure for an electronics prototype",
    "Biocompatible microfluidic chip with rapid prototype turnaround",
    "NABL calibration of pressure gauges and temperature sensors",
    "3D printed nylon functional brackets for a manufacturing fixture",
]


def sample_vendors() -> pd.DataFrame:
    """Illustrative vendors; names and contact details are not verified suppliers."""
    today = date.today()
    rows = [
        ("DEMO-001", "Aster Precision Works", "Engineering", "CNC Machining", "CNC milling, turning, transparent flow manifold", "Acrylic, aluminum, stainless steel", "±0.05 mm", "Bengaluru, Karnataka", 10, "Active", today + timedelta(days=180), 4.7),
        ("DEMO-002", "Indigo Additive Labs", "R&D", "3D Printing", "SLS, SLA, functional prototype brackets", "Nylon, resin, ABS", "±0.15 mm", "Bengaluru, Karnataka", 5, "Active", today + timedelta(days=24), 4.5),
        ("DEMO-003", "Prism Microfluidics", "R&D", "Microfluidics", "Microfluidic chips, flow visualization, bonding", "PDMS, acrylic, glass", "±0.05 mm", "Bengaluru, Karnataka", 14, "Active", today + timedelta(days=120), 4.8),
        ("DEMO-004", "Vector Calibration Services", "Manufacturing", "NABL Calibration", "NABL calibration, pressure gauges, temperature sensors", "Pressure, temperature instruments", "ISO/IEC 17025; verify scope", "Bengaluru, Karnataka", 7, "Active", today - timedelta(days=12), 4.3),
        ("DEMO-005", "Deccan Prototype Studio", "Engineering", "Prototyping", "Rapid prototyping, enclosures, assembly", "Aluminum, acrylic, ABS", "±0.10 mm", "Pune, Maharashtra", 9, "Not Signed", None, 4.2),
        ("DEMO-006", "Meridian Machining", "Manufacturing", "CNC Machining", "Precision milling, turning, manufacturing fixtures", "Steel, aluminum, brass", "±0.02 mm", "Bengaluru, Karnataka", 12, "Active", today + timedelta(days=365), 4.6),
        ("DEMO-007", "Layercraft India", "Supply Chain", "3D Printing", "FDM, SLS, tooling and rapid prototypes", "Nylon, PLA, ABS", "±0.20 mm", "Hyderabad, Telangana", 6, "Active", today + timedelta(days=8), 4.1),
        ("DEMO-008", "Coral Metrology Labs", "Supply Chain", "NABL Calibration", "NABL calibration, dimensional and electrical instruments", "Gauges, electrical instruments", "ISO/IEC 17025; verify scope", "Chennai, Tamil Nadu", 8, "Active", today + timedelta(days=90), 4.4),
    ]
    columns = COLUMNS[:11] + ["rating"]
    df = pd.DataFrame(rows, columns=columns)
    df["contact_person"] = "Demo contact"
    df["contact_email"] = [f"sourcing@{re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')}.example" for name in df["vendor_name"]]
    df["email_provenance"] = "Demo placeholder"
    df["data_mode"] = "Demo"
    df["sourcing_status"] = ["Quotation received", "Awaiting quotation", "Commercial review",
                             "Follow-up required", "Supplier identified", "Approved", "RFQ sent", "Negotiation"]
    df["recorded_nda_status"] = ["Done", "Done", "Done", "Done", "Not Done", "Done", "Done", "Done"]
    return df


def clean_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def parse_date(value: object) -> date | None:
    if value is None or pd.isna(value) or clean_text(value) == "":
        return None
    try:
        # Excel serial values are sometimes exported as numbers rather than date cells.
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            parsed = pd.Timestamp("1899-12-30") + pd.to_timedelta(value, unit="D")
        else:
            parsed = pd.to_datetime(value, errors="coerce", dayfirst=False)
        return None if pd.isna(parsed) else parsed.date()
    except (ValueError, TypeError, OverflowError):
        return None


def compliance_status(status: object, expiry: object, today: date | None = None) -> tuple[str, int | None]:
    """Fail closed if no valid date exists; a date today remains valid through today."""
    today = today or datetime.today().date()
    original = clean_text(status).casefold().replace("_", " ").replace("-", " ")
    expiry_date = parse_date(expiry)
    days = (expiry_date - today).days if expiry_date else None
    if original in {"not signed", "unsigned", "no nda", "not available", "none"}:
        return "Not Signed", days
    if original not in {"active", "expiring soon", "expired"}:
        return "Not Signed", days
    if expiry_date is None:
        return ("Expired" if original == "expired" else "Not Signed"), None
    if days < 0:
        return "Expired", days
    if days <= 30:
        return "Expiring Soon", days
    return "Active", days


def display_nda_status(vendor: pd.Series) -> str:
    """Describe NDA progress without treating a source label as proof of validity."""
    status, _ = compliance_status(vendor.get("nda_status"), vendor.get("nda_expiry_date"))
    if status == "Active":
        return "Active"
    if status == "Expiring Soon":
        return "Expiring soon"
    if status == "Expired":
        return "Expired"
    source = re.sub(r"[\s_-]+", " ", clean_text(vendor.get("recorded_nda_status")).casefold())
    if source in {"done", "completed", "complete", "signed", "active"}:
        return "Completed · expiry unverified"
    if source in {"sent", "nda sent", "sent to supplier"}:
        return "Sent to supplier"
    if source in {"not done", "no", "not completed", "not initiated", "not signed", "unsigned"}:
        return "Not completed"
    return "Verification required"


def rfq_access(vendor: pd.Series) -> str:
    status, _ = compliance_status(vendor.get("nda_status"), vendor.get("nda_expiry_date"))
    return "Eligible" if status in {"Active", "Expiring Soon"} else "Blocked"


def sourcing_stage(value: object) -> str:
    text = re.sub(r"[^a-z0-9]+", " ", clean_text(value).casefold()).strip()
    aliases = {re.sub(r"[^a-z0-9]+", " ", s.casefold()).strip(): s for s in SOURCING_STAGES}
    if text in aliases:
        return aliases[text]
    if "not feasible" in text:
        return "Not feasible"
    if "regret" in text or "declin" in text:
        return "Supplier declined"
    if "no response" in text:
        return "Follow-up required"
    if "quote received" in text or "received quote" in text:
        return "Commercial review" if "high cost" in text else "Quotation received"
    if any(term in text for term in ("yet to receive", "waiting for", "awaiting")):
        return "Awaiting quotation"
    return clean_text(value) or "Not recorded"


DISPLAY_COLUMNS = {
    "vendor_name": "Vendor", "vendor_id": "Vendor ID", "department": "Department",
    "category": "Category", "capabilities": "Capabilities", "materials_supported": "Materials",
    "tolerance_or_spec": "Tolerance / specification", "location": "Location",
    "lead_time_days": "Lead time (days)", "nda_expiry_date": "NDA expiry",
    "days_to_expiry": "Days to expiry", "rating": "Rating (out of 5)",
    "contact_person": "Contact person", "contact_email": "Contact email",
    "sourcing_status": "Sourcing status", "next_steps": "Next steps",
    "contact_phone": "Contact phone", "address": "Address", "industry_type": "Industry",
    "quote_count": "Quotes received", "sourcing_rating_10": "Sourcing rating (out of 10)",
    "remarks": "Remarks", "ongoing_projects": "Ongoing projects", "quote_cost": "Quote cost",
    "email_provenance": "Email source", "data_mode": "Record type", "source_url": "Public source",
    "data_notes": "Data notes",
}


def display_vendors(df: pd.DataFrame, *, priority: bool = False) -> pd.DataFrame:
    """Build a human-readable view; never alter the underlying workbook schema."""
    fields = (["vendor_name", "vendor_id", "nda_expiry_date", "days_to_expiry", "contact_email"]
              if priority else list(DISPLAY_COLUMNS))
    view = df[fields].rename(columns=DISPLAY_COLUMNS).copy()
    view.insert(2, "NDA status", [display_nda_status(row) for _, row in df.iterrows()])
    view.insert(3, "RFQ access", [rfq_access(row) for _, row in df.iterrows()])
    return view


def normalize_vendors(data: pd.DataFrame, today: date | None = None) -> pd.DataFrame:
    df = data.copy()
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    if "vendor_name" not in df.columns:
        raise ValueError("Vendor_Master must include a vendor_name column.")
    for col in COLUMNS:
        if col not in df.columns:
            df[col] = None
    df = df[COLUMNS].copy()
    df["vendor_name"] = df["vendor_name"].map(clean_text)
    df = df[df["vendor_name"] != ""].reset_index(drop=True)
    for col in ["vendor_id", "department", "category", "capabilities", "materials_supported", "tolerance_or_spec", "location", "contact_person", "contact_email",
                "recorded_nda_status", "sourcing_status", "next_steps", "contact_phone",
                "address", "industry_type", "remarks", "ongoing_projects", "quote_cost",
                "email_provenance", "data_mode", "source_url", "data_notes", "recorded_sourcing_status"]:
        df[col] = df[col].map(clean_text)
    df["recorded_sourcing_status"] = df["recorded_sourcing_status"].where(df["recorded_sourcing_status"] != "", df["sourcing_status"])
    df["sourcing_status"] = df["sourcing_status"].map(sourcing_stage)
    df["data_mode"] = df["data_mode"].replace("", "Live")
    df["email_provenance"] = df["email_provenance"].replace("", "Source workbook · not reverified")
    # IDs must remain unique for unambiguous actions, including malformed workbooks.
    seen = set()
    for idx in df.index:
        base = df.at[idx, "vendor_id"] or f"VENDOR-{idx + 1:04d}"
        candidate, suffix = base, 2
        while candidate.casefold() in seen:
            candidate = f"{base}-{suffix}"
            suffix += 1
        df.at[idx, "vendor_id"] = candidate
        seen.add(candidate.casefold())
    df["nda_expiry_date"] = df["nda_expiry_date"].map(parse_date)
    results = [compliance_status(s, d, today) for s, d in zip(df["nda_status"], df["nda_expiry_date"])]
    df["nda_status"] = [x[0] for x in results]
    df["days_to_expiry"] = pd.array([x[1] for x in results], dtype="Int64")
    df["lead_time_days"] = pd.to_numeric(df["lead_time_days"], errors="coerce").where(lambda s: s >= 0)
    df["rating"] = pd.to_numeric(df["rating"], errors="coerce").where(lambda s: s.between(0, 5))
    df["sourcing_rating_10"] = pd.to_numeric(df["sourcing_rating_10"], errors="coerce").where(lambda s: s.between(0, 10))
    df["quote_count"] = pd.to_numeric(df["quote_count"], errors="coerce").where(lambda s: s >= 0)
    return df


def adapt_sourcing_vendors(data: pd.DataFrame) -> pd.DataFrame:
    """Map the sourcing workbook's fields without treating its activity date as NDA expiry."""
    source = data.copy()
    source.columns = [re.sub(r"\s+", " ", str(c)).strip().lower() for c in source.columns]
    # Excel can contain near-duplicate headers such as "Contact No" and
    # "Contact No ". Preserve both phone values instead of selecting a DataFrame.
    phone_columns = source.loc[:, source.columns == "contact no"]
    def phone_text(value: object) -> str:
        if isinstance(value, float) and pd.notna(value) and value.is_integer():
            return str(int(value))
        return clean_text(value)
    phones = phone_columns.apply(
        lambda row: " / ".join(dict.fromkeys(phone_text(v) for v in row if phone_text(v))),
        axis=1,
    )
    source = source.loc[:, ~source.columns.duplicated()].copy()

    def col(name: str) -> pd.Series:
        return source[name] if name in source.columns else pd.Series(None, index=source.index, dtype="object")

    mapped = pd.DataFrame(index=source.index)
    mapped["vendor_name"] = col("vendor_name")
    mapped["vendor_id"] = col("sl#").map(lambda x: f"SRC-{clean_text(x)}" if clean_text(x) else "")
    mapped["category"] = col("commodity")
    mapped["location"] = pd.Series(
        [", ".join(part for part in (clean_text(city), clean_text(state), clean_text(country)) if part)
         for city, state, country in zip(col("city"), col("state"), col("country"))],
        index=source.index,
    )
    for target, original in {
        "contact_person": "contact person", "contact_email": "email id",
        "address": "adress",
        "industry_type": "industry type", "recorded_nda_status": "nda status",
        "sourcing_status": "status", "next_steps": "nex steps",
        "quote_count": "no of quote recived", "sourcing_rating_10": "supplier evaluation ratings 1 to 10",
        "remarks": "reamrks", "ongoing_projects": "ongoing projects", "quote_cost": "cost.1",
    }.items():
        mapped[target] = col(original)
    mapped["contact_phone"] = phones
    score = pd.to_numeric(mapped["sourcing_rating_10"], errors="coerce")
    mapped["rating"] = score.where(score.between(0, 10)) / 2
    # "Done" indicates an NDA was recorded, not that it is currently valid.
    # Only a dedicated expiry column can establish current validity.
    recorded = mapped["recorded_nda_status"].map(lambda x: clean_text(x).casefold())
    mapped["nda_status"] = recorded.map(lambda s: "Active" if s in {"done", "signed", "active"} else "Not Signed")
    mapped["nda_expiry_date"] = col("nda expiry date") if "nda expiry date" in source.columns else col("nda_expiry_date")
    return mapped


def read_workbook(content: bytes, presentation: bool = False) -> tuple[pd.DataFrame, list[str]]:
    with pd.ExcelFile(BytesIO(content), engine="openpyxl") as book:
        if "Vendor_Master" not in book.sheet_names:
            raise ValueError("Workbook must contain a sheet named Vendor_Master.")
        sheet = "Demo_Vendors" if presentation and "Demo_Vendors" in book.sheet_names else "Vendor_Master"
        if presentation and sheet != "Demo_Vendors":
            raise ValueError("This workbook has no Demo_Vendors sheet. Select Live supplier records.")
        raw = pd.read_excel(book, sheet_name=sheet)
        if presentation:
            # Demo date offsets are intentionally isolated from real supplier records.
            raw["data_mode"] = "Demo"
            offsets = pd.to_numeric(raw.get("demo_nda_offset_days"), errors="coerce")
            if isinstance(offsets, pd.Series):
                raw["nda_expiry_date"] = [datetime.today().date() + timedelta(days=int(n)) if pd.notna(n) else None for n in offsets]
        headers = {re.sub(r"\s+", " ", str(c)).strip().lower() for c in raw.columns}
        is_sourcing = "commodity" in headers and ("nda status" in headers or "sl#" in headers)
        df = normalize_vendors(adapt_sourcing_vendors(raw) if is_sourcing else raw)
        if df.empty:
            raise ValueError("Vendor_Master contains no vendors with a name.")
        requests = []
        if "Sample_PoC_Requests" in book.sheet_names:
            sample = pd.read_excel(book, sheet_name="Sample_PoC_Requests")
            # Prefer a request-like column; otherwise use the first text column.
            request_cols = [c for c in sample.columns if any(x in str(c).lower() for x in ("request", "requirement", "description", "query"))]
            if not request_cols:
                request_cols = list(sample.select_dtypes(include=["object", "string"]).columns[:1])
            if request_cols:
                requests = [clean_text(v) for v in sample[request_cols[0]] if clean_text(v)]
        return df, list(dict.fromkeys(requests))


def ai_semantic_match(query: str, df: pd.DataFrame) -> pd.DataFrame:
    """Deterministic lexical/rating baseline. Replace scoring here with an internal LLM.

    This ranks discovery candidates only; compliance is always checked independently.
    """
    stop = {"a", "an", "and", "are", "for", "from", "in", "of", "on", "or", "the", "to", "with", "mm", "an", "need", "using"}
    def tokens(text: str) -> set[str]:
        return {w for w in re.findall(r"[a-z0-9]+", text.lower()) if len(w) > 1 and w not in stop}
    terms = tokens(query)
    out = df.copy()
    scores = []
    for _, row in out.iterrows():
        searchable = " ".join(clean_text(row.get(k)) for k in ["vendor_name", "department", "category", "capabilities", "materials_supported", "tolerance_or_spec", "location"])
        overlap = len(terms & tokens(searchable)) / len(terms) if terms else 0
        rating = row.get("rating")
        rating_score = float(rating) / 5 if pd.notna(rating) else 0
        scores.append(round(100 * (0.85 * overlap + 0.15 * rating_score)))
    out["match_score"] = scores
    return out.sort_values(["match_score", "vendor_name"], ascending=[False, True], kind="stable")


def draft_email(vendor: pd.Series, requirement: str = "") -> tuple[str, str]:
    """Recheck compliance at the email-generation boundary, never trust the UI."""
    status, days = compliance_status(vendor.get("nda_status"), vendor.get("nda_expiry_date"))
    name = clean_text(vendor.get("vendor_name")) or "Vendor"
    contact = clean_text(vendor.get("contact_person")) or "Team"
    email = clean_text(vendor.get("contact_email")) or "[vendor email]"
    expiry = parse_date(vendor.get("nda_expiry_date"))
    expiry_text = expiry.isoformat() if expiry else "Not available"
    if status in ("Active", "Expiring Soon"):
        subject = f"RFQ: Engineering / PoC requirement — {name}"
        body = (f"To: {email}\nSubject: {subject}\n\nDear {contact},\n\n"
                f"Please provide a quotation for the following requirement:\n{requirement.strip() or '[Describe the engineering requirement, quantity, drawings and acceptance criteria.]'}\n\n"
                "Please include pricing, lead time, applicable tolerances, material options and quotation validity. "
                "We will share controlled technical information only in accordance with the NDA and internal policy.\n\n"
                "Thank you,\n[Your name / team]")
        return "RFQ Email", body
    action = "renewal" if status == "Expired" else "verification or onboarding"
    subject = f"Action required: NDA {action} — {name}"
    body = (f"To: [Sourcing team email]\nSubject: {subject}\n\nDear Sourcing Team,\n\n"
            f"Please initiate NDA {action} for {name} "
            f"(vendor ID: {clean_text(vendor.get('vendor_id'))}).\n"
            f"NDA status: {display_nda_status(vendor)}\nRFQ access: Blocked\n"
            f"Expiry date: {expiry_text}\nVendor contact: {contact} ({email})\n\n"
            f"Business requirement: {requirement.strip() or '[Describe the proposed engagement.]'}\n\n"
            "Please confirm completion before an RFQ or confidential information is shared.\n\nThank you,\n[Your name / team]")
    return "NDA Escalation Email", body


def supplier_email_addresses(value: object) -> list[str]:
    """Extract candidate addresses from the supplier's recorded contact field."""
    text = clean_text(value)
    found = re.findall(r"[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)
    return list(dict.fromkeys(found))


def is_demo_address(address: str) -> bool:
    domain = address.rsplit("@", 1)[-1].casefold().strip(".")
    return (domain in {"example.com", "example.net", "example.org"}
            or domain.endswith((".example", ".invalid", ".test", ".localhost"))
            or domain in {"example", "invalid", "test", "localhost"})


def supplier_message(vendor: pd.Series, kind: str, requirement: str = "") -> tuple[str, str]:
    """Create an outbound message; RFQ generation always fails closed."""
    name = clean_text(vendor.get("vendor_name")) or "Supplier"
    contact = clean_text(vendor.get("contact_person")) or "Supplier team"
    status, _ = compliance_status(vendor.get("nda_status"), vendor.get("nda_expiry_date"))
    if kind == "NDA reminder":
        return (
            f"NDA verification or renewal request — {name}",
            f"Dear {contact},\n\nPlease confirm the status and expiry date of our NDA. "
            "If renewal or onboarding is needed, please coordinate with our sourcing team "
            "before any confidential information is shared.\n\nThank you,\nDIIC team",
        )
    if kind not in {"RFQ request", "RFQ follow-up"}:
        raise ValueError("Choose a supported message type.")
    if status not in {"Active", "Expiring Soon"}:
        raise ValueError("RFQ sending is blocked until the NDA is verified and current.")
    if not requirement.strip():
        raise ValueError("Enter the RFQ requirement before sending.")
    if kind == "RFQ request":
        return (
            f"Request for quotation — {name}",
            f"Dear {contact},\n\nPlease provide a quotation for:\n{requirement.strip()}\n\n"
            "Please include pricing, lead time, applicable specifications and quotation validity.\n\nThank you,\nDIIC team",
        )
    return (
        f"RFQ follow-up — {name}",
        f"Dear {contact},\n\nPlease provide an update on our quotation request concerning:\n"
        f"{requirement.strip()}\n\nPlease share the expected response date and quotation when available.\n\n"
        "Thank you,\nDIIC team",
    )


def send_supplier_message(vendor: pd.Series, kind: str, recipient: str, requirement: str, confirmed: bool) -> None:
    """Send only after confirmation, with a fresh compliance check and TLS."""
    if confirmed is not True:
        raise ValueError("Confirm the recipient and message before sending.")
    if recipient not in supplier_email_addresses(vendor.get("contact_email")):
        raise ValueError("Choose an email address recorded for the selected supplier.")
    if is_demo_address(recipient) or clean_text(vendor.get("data_mode")).casefold() == "demo":
        raise ValueError("Live sending is disabled for demo records and placeholder email addresses.")
    subject, body = supplier_message(vendor, kind, requirement)
    host = os.environ.get("DIIC_SMTP_HOST", "").strip()
    username = os.environ.get("DIIC_SMTP_USER", "").strip()
    password = os.environ.get("DIIC_SMTP_PASSWORD", "")
    sender = os.environ.get("DIIC_SMTP_FROM", "").strip()
    if not all((host, username, password, sender)):
        raise ValueError("Email is not configured. Ask your administrator to set the DIIC_SMTP environment variables.")
    if supplier_email_addresses(sender) != [sender]:
        raise ValueError("The configured sender must be a single email address.")
    try:
        port = int(os.environ.get("DIIC_SMTP_PORT", "587"))
    except ValueError as exc:
        raise ValueError("DIIC_SMTP_PORT must be 465 or 587.") from exc
    if port not in {465, 587}:
        raise ValueError("DIIC_SMTP_PORT must be 465 or 587 for encrypted SMTP.")
    message = EmailMessage()
    message["From"] = sender
    message["To"] = recipient
    message["Subject"] = subject.replace("\r", " ").replace("\n", " ")
    message.set_content(body)
    context = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(host, port, timeout=20, context=context) as client:
            client.login(username, password)
            client.send_message(message)
    else:
        with smtplib.SMTP(host, port, timeout=20) as client:
            client.ehlo()
            client.starttls(context=context)
            client.ehlo()
            client.login(username, password)
            client.send_message(message)


def workbook_export(df: pd.DataFrame, requests: list[str]) -> bytes:
    """Export session records, escaping formula-like cells in untrusted text."""
    output = BytesIO()
    safe = df.copy()
    for column in safe.select_dtypes(include=["object", "string"]).columns:
        safe[column] = safe[column].map(
            lambda value: "'" + value if isinstance(value, str) and value.startswith("=") else value
        )
    safe_requests = ["'" + value if value.startswith("=") else value for value in requests]
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        safe.to_excel(writer, sheet_name="Vendor_Master", index=False)
        pd.DataFrame({"request": safe_requests}).to_excel(writer, sheet_name="Sample_PoC_Requests", index=False)
        writer.sheets["Vendor_Master"].freeze_panes = "C2"
        writer.sheets["Vendor_Master"].auto_filter.ref = writer.sheets["Vendor_Master"].dimensions
    return output.getvalue()


def update_verified_nda(df: pd.DataFrame, vendor_id: str, expiry: object, confirmed: bool) -> pd.DataFrame:
    """Apply a manually attested signed NDA; status is derived from its expiry."""
    expiry_date = parse_date(expiry)
    if confirmed is not True or expiry_date is None:
        raise ValueError("Confirm the signed NDA and provide its verified expiry date.")
    matches = df["vendor_id"] == vendor_id
    if matches.sum() != 1:
        raise ValueError("Select a valid, unique vendor.")
    result = df.copy()
    result.loc[matches, "nda_status"] = "Active"
    result.loc[matches, "nda_expiry_date"] = expiry_date
    return normalize_vendors(result)


def fmt(value: object, fallback: str = "Not specified") -> str:
    return fallback if value is None or pd.isna(value) or clean_text(value) == "" else clean_text(value)


def display_email(vendor: pd.Series, requirement: str, key: str) -> None:
    label, text = draft_email(vendor, requirement)
    if label == "NDA Escalation Email":
        st.error("RFQ blocked: a currently valid NDA cannot be verified from the available data.")
    else:
        status, _ = compliance_status(vendor.get("nda_status"), vendor.get("nda_expiry_date"))
        if status == "Expiring Soon":
            st.warning("NDA is expiring soon. Confirm validity through the planned engagement.")
    draft_key = f"{key}-{hashlib.sha256(text.encode()).hexdigest()[:12]}"
    st.text_area(f"{label} · copy and paste", value=text, height=260, key=draft_key)
    st.caption("Draft only. Sending is available separately after review when SMTP is configured.")


def find_local_workbook() -> Path | None:
    """Resolve next to the script first, independent of the terminal working directory."""
    candidates = [APP_DIR / ENHANCED_WORKBOOK, APP_DIR / DYNAMIC_WORKBOOK, APP_DIR / WORKBOOK, APP_DIR / SOURCING_WORKBOOK,
                  APP_DIR.parent / ENHANCED_WORKBOOK,
                  APP_DIR.parent / DYNAMIC_WORKBOOK, APP_DIR.parent / SOURCING_WORKBOOK,
                  DYNAMIC_WORKBOOK, WORKBOOK, SOURCING_WORKBOOK]
    return next((p for p in candidates if p.is_file()), None)


def initialize_source(uploaded, presentation: bool = False) -> None:
    """Reload only when source changes; onboarding survives normal Streamlit reruns."""
    try:
        if uploaded is not None:
            content = uploaded.getvalue()
            source = f"upload:{hashlib.sha256(content).hexdigest()}"
            label = f"Uploaded workbook: {uploaded.name}"
        elif (path := find_local_workbook()) is not None:
            content = path.read_bytes()
            source = f"file:{hashlib.sha256(content).hexdigest()}"
            label = f"Local workbook: {path}"
        else:
            content, source, label = None, "sample", "Illustrative sample data"
        source += ":demo" if presentation else ":live"
        if st.session_state.get("source_key") != source:
            df, requests = read_workbook(content, presentation) if content is not None else (normalize_vendors(sample_vendors()), [])
            st.session_state.vendors = df
            st.session_state.sample_requests = requests
            st.session_state.source_key = source
            st.session_state.source_label = label
            st.session_state.pop("matcher_action", None)
        st.session_state.pop("source_error", None)
    except Exception as exc:
        # Invalid workbooks must not replace an existing session's working data.
        st.session_state.source_error = f"Could not load workbook: {exc}"
        if "vendors" not in st.session_state:
            st.session_state.vendors = normalize_vendors(sample_vendors())
            st.session_state.sample_requests = []
            st.session_state.source_key = "sample:live"
            st.session_state.source_label = "Illustrative sample data"


def style_status(value: object) -> str:
    colors = {
        "Active": ("#DDF3E8", "#075438"),
        "Eligible": ("#DDF3E8", "#075438"),
        "Expiring soon": ("#FFF0D2", "#704000"),
        "Completed · expiry unverified": ("#FFF0D2", "#704000"),
        "Sent to supplier": ("#E3EEFF", "#174279"),
        "Verification required": ("#FFF0D2", "#704000"),
        "Expired": ("#FDE4E5", "#8B2028"),
        "Not completed": ("#FDE4E5", "#8B2028"),
        "Blocked": ("#FDE4E5", "#8B2028"),
    }
    if str(value) not in colors:
        return ""
    background, text = colors[str(value)]
    return f"background-color: {background}; color: {text}; font-weight: 700"


FILTER_KEYS = ["filter_search", "filter_department", "filter_category", "filter_location",
               "filter_sourcing", "filter_nda"]


def reset_filters() -> None:
    for key in FILTER_KEYS:
        st.session_state[key] = "" if key == "filter_search" else "All"


def filter_vendors(df: pd.DataFrame, search: str = "", **filters: str) -> pd.DataFrame:
    result = df.copy()
    if search.strip():
        fields = ["vendor_id", "vendor_name", "department", "category", "capabilities",
                  "materials_supported", "location", "contact_person", "contact_email"]
        mask = result[fields].apply(lambda col: col.str.contains(search.strip(), case=False, regex=False, na=False)).any(axis=1)
        result = result[mask]
    for column, value in filters.items():
        if value == "All":
            continue
        if column == "nda_status":
            labels = pd.Series([display_nda_status(row) for _, row in result.iterrows()], index=result.index, dtype="object")
            result = result[labels == value]
        else:
            result = result[result[column] == value]
    return result


def plot_card(title: str, caption: str, figure, alt: str, key: str) -> None:
    with st.container(border=True):
        st.markdown(f"**{title}**")
        st.caption(caption)
        figure.update_layout(
            height=330, margin=dict(l=12, r=12, t=20, b=12),
            paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
            legend_title_text="", font=dict(size=12),
        )
        st.plotly_chart(figure, key=key, width="stretch", alt=alt,
                        config={"displaylogo": False})


def analytics_data(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Chart datasets are computed from current records, not invented historical trends."""
    labels = [display_nda_status(row) for _, row in df.iterrows()]
    work = df.assign(
        **{"NDA status": labels, "RFQ access": [rfq_access(row) for _, row in df.iterrows()]},
        Category=df["category"].replace("", "Unspecified"),
        City=df["location"].map(lambda x: clean_text(x).split(",")[0] or "Not recorded"),
    )
    status = work.groupby("NDA status", as_index=False).size().rename(columns={"size": "Vendors"})
    top = work["Category"].value_counts().head(12).index
    work["Category"] = work["Category"].where(work["Category"].isin(top), "Other categories")
    coverage = work.groupby(["Category", "RFQ access"], as_index=False).size().rename(columns={"size": "Vendors"})
    stages = work.groupby("sourcing_status", as_index=False).size().rename(columns={"sourcing_status": "Sourcing stage", "size": "Vendors"}).sort_values("Vendors")
    regions = work.groupby(["City", "RFQ access"], as_index=False).size().rename(columns={"size": "Vendors"})
    bins = ["Expired", "0–30 days", "31–90 days", "91–180 days", "181+ days", "Expiry unknown"]
    def bucket(value):
        if pd.isna(value):
            return "Expiry unknown"
        return "Expired" if value < 0 else "0–30 days" if value <= 30 else "31–90 days" if value <= 90 else "91–180 days" if value <= 180 else "181+ days"
    expiry_counts = work["days_to_expiry"].map(bucket).value_counts()
    expiry = pd.DataFrame({"Expiry horizon": bins, "Vendors": [int(expiry_counts.get(b, 0)) for b in bins]})
    performance = work[work["lead_time_days"].notna() & work["rating"].notna()].rename(
        columns={"vendor_name": "Vendor", "lead_time_days": "Lead time (days)", "rating": "Rating (out of 5)"})
    return dict(status=status, coverage=coverage, stages=stages, regions=regions, expiry=expiry, performance=performance)


def render_analytics(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("No vendors match these filters. Clear filters to restore the portfolio charts.")
        return
    charts = analytics_data(df)
    colors = {"Active": "#13896C", "Expiring soon": "#DA9B23", "Expired": "#D65364",
              "Completed · expiry unverified": "#7B70D6", "Sent to supplier": "#3F83D3",
              "Not completed": "#D65364", "Verification required": "#DA9B23"}
    access_colors = {"Eligible": "#13896C", "Blocked": "#D65364"}
    left, right = st.columns(2)
    with left:
        fig = px.pie(charts["status"], names="NDA status", values="Vendors", hole=0.7,
                     color="NDA status", color_discrete_map=colors)
        fig.update_traces(textposition="inside", textinfo="value", hovertemplate="%{label}: %{value} vendors (%{percent})<extra></extra>")
        fig.add_annotation(text=f"<b>{len(df)}</b><br>vendors", x=0.5, y=0.5, showarrow=False, font=dict(size=22))
        fig.update_layout(legend=dict(orientation="h", y=-0.1))
        plot_card("NDA progress", "Completion and verification are distinct from RFQ access.", fig, "Vendor counts by NDA progress and verification status", "chart_nda")
    with right:
        fig = px.bar(charts["coverage"], x="Vendors", y="Category", color="RFQ access",
                     orientation="h", color_discrete_map=access_colors, text="Vendors")
        fig.update_layout(yaxis=dict(categoryorder="total ascending"), xaxis=dict(dtick=1))
        plot_card("Capability coverage & RFQ readiness", "Top 12 categories; remaining vendors are grouped as Other categories.", fig, "RFQ eligible and blocked vendors by manufacturing capability", "chart_coverage")
    left, right = st.columns(2)
    with left:
        fig = px.bar(charts["stages"], x="Vendors", y="Sourcing stage", orientation="h", text="Vendors",
                     color_discrete_sequence=["#4F7FD8"])
        fig.update_layout(xaxis=dict(dtick=1), yaxis_title=None)
        plot_card("Sourcing pipeline", "Current stage counts, not a historical conversion funnel.", fig, "Current supplier counts at each sourcing stage", "chart_sourcing")
    with right:
        fig = px.bar(charts["expiry"], x="Expiry horizon", y="Vendors", text="Vendors",
                     color_discrete_sequence=["#7B70D6"])
        fig.update_layout(xaxis_title=None, yaxis=dict(dtick=1))
        plot_card("NDA expiry horizon", "Date-based planning; unknown expiry remains visible.", fig, "NDA expiry counts from expired through more than 180 days, including unknown dates", "chart_expiry")
    with st.expander("Supplier footprint & performance", icon=":material/query_stats:"):
        left, right = st.columns(2)
        with left:
            region = charts["regions"]
            # Keep the regional chart legible without silently dropping vendors.
            top_cities = df["location"].map(lambda x: clean_text(x).split(",")[0] or "Not recorded").value_counts().head(10).index
            region = region.assign(City=region["City"].where(region["City"].isin(top_cities), "Other cities")).groupby(["City", "RFQ access"], as_index=False)["Vendors"].sum()
            fig = px.bar(region, x="Vendors", y="City", color="RFQ access", orientation="h",
                         color_discrete_map=access_colors, text="Vendors")
            fig.update_layout(yaxis=dict(categoryorder="total ascending"), xaxis=dict(dtick=1))
            plot_card("Supplier footprint", "Top 10 cities; remaining locations are grouped.", fig, "RFQ readiness by supplier city", "chart_regions")
        with right:
            performance = charts["performance"]
            if performance.empty:
                st.info("Performance chart unavailable: add verified lead times and internal ratings to the workbook. No values have been invented.")
            else:
                fig = px.scatter(performance, x="Lead time (days)", y="Rating (out of 5)",
                                 color="RFQ access", color_discrete_map=access_colors, hover_name="Vendor")
                fig.update_traces(marker=dict(size=12, opacity=0.85))
                fig.update_layout(yaxis=dict(range=[0, 5.2]))
                plot_card("Lead time vs. supplier rating", f"{len(performance)} of {len(df)} records have both fields. Demo values are illustrative.", fig, "Supplier lead time versus internal rating, with RFQ eligibility", "chart_performance")


def main() -> None:
    st.set_page_config(page_title="DIIC Vendor & NDA Portal", page_icon=":material/hub:", layout="wide")
    st.badge("DIIC  /  SUPPLIER INTELLIGENCE", icon=":material/hub:", color="blue")
    st.title("Supplier intelligence command center")
    st.caption("Engineering · R&D · Manufacturing · Supply Chain | Capability, sourcing and NDA readiness in one view.")
    with st.sidebar:
        st.header("Data workspace", icon=":material/database:")
        mode = st.selectbox("Dataset", ["Live supplier records", "Presentation demo"], key="dataset_mode",
                            on_change=reset_filters, help="Demo records are illustrative. Live NDA validity is never inferred from public sources.")
        uploaded = st.file_uploader("Upload an updated workbook", type=["xlsx"], on_change=reset_filters,
                                    help="Supports the sourcing dashboard or the portal's Vendor_Master format.")
        initialize_source(uploaded, presentation=mode == "Presentation demo")
        st.caption(st.session_state.source_label)
        local_input = find_local_workbook()
        if local_input and local_input.name == ENHANCED_WORKBOOK.name:
            st.download_button(
                "Download enriched input workbook", data=local_input.read_bytes(),
                file_name=ENHANCED_WORKBOOK.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:",
                help="Downloads the prepared input, including live, demo, audit and formula sheets. Session edits use the separate updated-workbook download.",
            )
        if st.session_state.get("source_error"):
            st.error(st.session_state.source_error)
        if st.session_state.source_key.startswith("sample"):
            st.warning("No input workbook loaded: showing 8 illustrative fallback vendors. This is not your sourcing portfolio.")
        st.caption("Changing the workbook replaces this session's vendor table, including newly onboarded vendors. Data is not saved across sessions.")
        st.divider()
        st.caption("NDA status is recalculated daily. An NDA expiring today is treated as valid through today and marked Expiring Soon. Missing/invalid dates fail closed.")
    # Recalculate every rerun so midnight and updated records cannot leave stale status.
    st.session_state.vendors = normalize_vendors(st.session_state.vendors)
    df = st.session_state.vendors
    if (df["data_mode"].str.casefold() == "demo").any():
        st.info("PRESENTATION DEMO · NDA dates, ratings and sourcing stages are synthetic. Placeholder emails cannot be sent. Switch Dataset to Live supplier records for your actual portfolio.", icon=":material/science:")
    with st.container(border=True):
        st.markdown("**Portfolio filters**")
        a, b, c = st.columns([2, 1, 1])
        search = a.text_input("Search", placeholder="Name, capability, material…", key="filter_search")
        def options(column: str) -> list[str]:
            values = sorted(x for x in df[column].unique() if x)
            return ["All"] + values
        department = b.selectbox("Department", options("department"), key="filter_department")
        category = c.selectbox("Category", options("category"), key="filter_category")
        a, b, c = st.columns(3)
        location = a.selectbox("Location", options("location"), key="filter_location")
        stage_options = list(dict.fromkeys(SOURCING_STAGES + options("sourcing_status")[1:]))
        sourcing_status = b.selectbox("Sourcing status", ["All"] + stage_options, key="filter_sourcing",
                                     help="Shows current workflow stages. A stage with zero records returns an empty view; it does not create supplier activity.")
        nda_options = sorted({display_nda_status(row) for _, row in df.iterrows()})
        nda = c.selectbox("NDA status", ["All"] + nda_options, key="filter_nda")
        st.button("Clear all filters", icon=":material/filter_alt_off:", key="clear_filters", on_click=reset_filters)
    filtered = filter_vendors(df, search, department=department, category=category, location=location,
                              sourcing_status=sourcing_status, nda_status=nda)
    active_filters = [f"{name}: {value}" for name, value in
                      [("Search", search), ("Department", department), ("Category", category),
                       ("Location", location), ("Sourcing stage", sourcing_status), ("NDA", nda)]
                      if value and value != "All"]
    st.caption(f"Loaded portfolio: {len(df)} vendors · Matching current filters: {len(filtered)} · "
               + (" | ".join(active_filters) if active_filters else "No filters applied"))
    counts = filtered["nda_status"].value_counts()
    st.subheader("Portfolio at a glance", icon=":material/dashboard:")
    cols = st.columns(4)
    metrics = [("Vendors in view", len(filtered), ":material/groups:"),
               ("Active NDAs", counts.get("Active", 0), ":material/verified:"),
               ("Renewal due ≤30 days", counts.get("Expiring Soon", 0), ":material/schedule:"),
               ("RFQ blocked", counts.get("Expired", 0) + counts.get("Not Signed", 0), ":material/gpp_maybe:")]
    for col, (label, number, icon) in zip(cols, metrics):
        col.metric(label, int(number), icon=icon, border=True)
    eligible = int(counts.get("Active", 0) + counts.get("Expiring Soon", 0))
    share = eligible / len(filtered) if len(filtered) else 0
    st.progress(share, text=f"RFQ readiness: {eligible} eligible / {len(filtered)} matching vendors ({share:.0%})")
    unverified = int(filtered["nda_expiry_date"].isna().sum())
    if unverified:
        st.warning(
            f"Expiry verification required for {unverified} vendor record{'s' if unverified != 1 else ''}. "
            "This is a missing date, not a missing vendor row. Confirm the signed agreement in NDA Alerts & Onboarding; public sources cannot establish your NDA expiry.",
            icon=":material/fact_check:",
        )
    st.caption("Compliance is a workflow guardrail, not a substitute for reviewing the signed NDA, scope and internal policies.")
    st.subheader("Portfolio overview", icon=":material/analytics:")
    render_analytics(filtered)
    with st.expander("Data quality & field definitions", icon=":material/fact_check:"):
        st.caption("Blank lead times and ratings remain unknown. Email presence does not establish authenticity or deliverability.")
        quality = pd.DataFrame({
            "Field": ["NDA expiry", "Email address", "Lead time", "Internal rating", "Capabilities"],
            "Available records": [int(filtered["nda_expiry_date"].notna().sum()),
                                  sum(bool(supplier_email_addresses(x)) for x in filtered["contact_email"]),
                                  int(filtered["lead_time_days"].notna().sum()),
                                  int(filtered["rating"].notna().sum()),
                                  int(filtered["capabilities"].ne("").sum())],
        })
        quality["Missing records"] = len(filtered) - quality["Available records"]
        st.table(quality, hide_index=True, alt="Availability of key supplier fields in the current filtered view")
        st.caption("Completed = source records an executed NDA; Expiry unverified = date still needs review. "
                   "RFQ access requires a current NDA. Sourcing stage is a separate commercial workflow.")

    matcher, directory, alerts = st.tabs(["AI PoC Vendor Matcher", "Vendor Directory & Actions", "NDA Alerts & Onboarding"])
    with matcher:
        st.subheader("Find a vendor for your PoC")
        st.caption("Keyword and rating-based discovery; scores do not verify technical fit or NDA compliance. An internal AI endpoint can replace the scoring hook.")
        choices = list(dict.fromkeys(st.session_state.sample_requests + SAMPLE_REQUESTS))
        selected = st.selectbox("Sample engineering request", ["Select a sample request"] + choices)
        custom = st.text_area("Or describe your engineering requirement", placeholder="Material, manufacturing process, tolerance, application…", key="match_query")
        query = custom.strip() or (selected if selected != "Select a sample request" else "")
        if not query:
            st.info("Select a sample or enter a requirement to rank vendors.")
        else:
            ranked = ai_semantic_match(query, filtered)
            if ranked.empty:
                st.info("No vendors match the portfolio filters. Clear them to run vendor matching.")
            shown = st.slider("Number of ranked vendors to show", 1, len(ranked), min(10, len(ranked))) if len(ranked) > 1 else len(ranked)
            st.caption(f"Showing {shown} of {len(ranked)} ranked vendors · higher scores indicate greater keyword overlap and rating.")
            for _, vendor in ranked.head(shown).iterrows():
                with st.container(border=True):
                    a, b = st.columns([4, 1])
                    with a:
                        st.subheader(vendor["vendor_name"])
                        st.caption(fmt(vendor["category"]))
                        label = display_nda_status(vendor)
                        badge_color = {"Active": "green", "Expiring soon": "orange", "Expired": "red",
                                       "Not completed": "red", "Sent to supplier": "blue"}.get(label, "orange")
                        st.badge(label, color=badge_color)
                        st.caption(f"RFQ access: {rfq_access(vendor)}")
                        st.caption(f"{fmt(vendor['location'])} · Lead time: {fmt(vendor['lead_time_days'])} days · Tolerance / spec: {fmt(vendor['tolerance_or_spec'])}")
                        st.write(f"Capabilities: {fmt(vendor['capabilities'])} | Materials: {fmt(vendor['materials_supported'])}")
                    with b:
                        st.metric("Match score", f"{int(vendor['match_score'])}%")
                        action = "Draft RFQ email" if rfq_access(vendor) == "Eligible" else "Request NDA action"
                        if st.button(action, key=f"match-{vendor['vendor_id']}", width="stretch"):
                            st.session_state.matcher_action = vendor["vendor_id"]
            chosen = st.session_state.get("matcher_action")
            matches = filtered[filtered["vendor_id"] == chosen]
            if not matches.empty:
                st.markdown(f"### Action draft · {matches.iloc[0]['vendor_name']}")
                display_email(matches.iloc[0], query, f"matcher-email-{chosen}-{hashlib.sha256(query.encode()).hexdigest()[:10]}")

    with directory:
        st.subheader("Searchable vendor directory")
        st.caption(f"Showing {len(filtered)} matching vendor{'s' if len(filtered) != 1 else ''} from {len(df)} loaded records. "
                   "Filters above apply to the KPIs, charts, matcher and directory.")
        sort = st.selectbox("Sort vendors by", ["Vendor name", "Lead time: shortest first", "Rating: highest first", "NDA expiry: earliest first"], key="vendor_sort")
        sorts = {"Vendor name": ("vendor_name", True), "Lead time: shortest first": ("lead_time_days", True),
                 "Rating: highest first": ("rating", False), "NDA expiry: earliest first": ("nda_expiry_date", True)}
        sort_col, ascending = sorts[sort]
        filtered = filtered.sort_values(sort_col, ascending=ascending, na_position="last", kind="stable")
        directory_view = display_vendors(filtered)
        if not st.toggle("Show extended sourcing details", value=False, key="extended_details"):
            directory_view = directory_view[["Vendor", "Vendor ID", "NDA status", "RFQ access", "Department",
                                             "Category", "Location", "Sourcing status", "Lead time (days)",
                                             "NDA expiry", "Days to expiry", "Rating (out of 5)",
                                             "Contact email", "Email source"]]
        st.dataframe(
            directory_view.style.map(style_status, subset=["NDA status", "RFQ access"]),
            column_config={
                "Vendor": st.column_config.TextColumn(pinned=True, width=240),
                "NDA expiry": st.column_config.DateColumn(format="DD MMM YYYY"),
                "Lead time (days)": st.column_config.NumberColumn(format="%d"),
                "Days to expiry": st.column_config.NumberColumn(format="%d"),
                "Rating (out of 5)": st.column_config.NumberColumn(format="%.1f"),
            },
            width="stretch", hide_index=True, alt="Filtered vendor directory with NDA status, RFQ access and email provenance",
        )
        st.download_button("Download filtered CSV", filtered.to_csv(index=False).encode("utf-8-sig"), "diic_filtered_vendors.csv", "text/csv", help="Downloads original field names and source values for data integration.")
        st.markdown("### Action generator")
        if filtered.empty:
            st.info("No vendors match the selected filters.")
        else:
            ids = filtered["vendor_id"].tolist()
            labels = {r["vendor_id"]: f"{r['vendor_name']} ({r['vendor_id']})" for _, r in filtered.iterrows()}
            vendor_id = st.selectbox("Select a vendor", ids, format_func=lambda x: labels[x])
            requirement = st.text_area("Requirement for the draft", placeholder="Describe the scope or PoC…", key="directory_requirement")
            vendor = filtered.loc[filtered["vendor_id"] == vendor_id].iloc[0]
            st.caption(f"NDA status: {display_nda_status(vendor)} · RFQ access: {rfq_access(vendor)}")
            display_email(vendor, requirement, f"directory-email-{vendor_id}-{hashlib.sha256(requirement.encode()).hexdigest()[:10]}")
            with st.expander("Send a supplier email", icon=":material/mail:"):
                st.caption("Messages are sent only when you confirm and click Send. No automatic or scheduled emails are sent.")
                recorded_addresses = supplier_email_addresses(vendor["contact_email"])
                addresses = [address for address in recorded_addresses if not is_demo_address(address)]
                if clean_text(vendor["data_mode"]).casefold() == "demo":
                    addresses = []
                if recorded_addresses and not addresses:
                    st.info("Demo email shown for presentation only. Live sending is disabled.")
                if not addresses:
                    st.warning("No usable supplier email is recorded for this vendor.")
                else:
                    kind = st.selectbox("Message type", ["NDA reminder", "RFQ request", "RFQ follow-up"], key=f"mail_kind_{vendor_id}")
                    recipient = st.selectbox("Supplier recipient", addresses, index=None, placeholder="Select and verify an address", key=f"mail_to_{vendor_id}")
                    try:
                        subject, body = supplier_message(vendor, kind, requirement)
                        st.text_area("Supplier email preview", value=f"Subject: {subject}\n\n{body}", height=220,
                                     key=f"mail_preview_{vendor_id}_{kind}_{hashlib.sha256(requirement.encode()).hexdigest()[:10]}")
                    except ValueError as exc:
                        st.warning(str(exc))
                    with st.form(f"send_supplier_{vendor_id}"):
                        confirmed_send = st.checkbox("I reviewed the message and verified the recipient.", key=f"confirm_mail_{vendor_id}")
                        send_clicked = st.form_submit_button("Send supplier email", icon=":material/send:")
                    if send_clicked:
                        try:
                            send_supplier_message(vendor, kind, recipient or "", requirement, confirmed_send)
                            st.success("Message accepted by the mail server. Delivery is not guaranteed.")
                        except ValueError as exc:
                            st.error(str(exc))
                        except (OSError, smtplib.SMTPException):
                            st.error("Email could not be sent. Ask your administrator to check the SMTP configuration and server.")

    with alerts:
        st.subheader("Verify an existing NDA", icon=":material/fact_check:")
        st.caption(
            "First check the signed NDA and its expiry date. The portal does not verify documents "
            "or authorize changes; updates apply only to this browser session."
        )
        choices = df["vendor_id"].tolist()
        names = {r["vendor_id"]: f"{r['vendor_name']} ({r['vendor_id']})" for _, r in df.iterrows()}
        verify_id = st.selectbox("Vendor to verify", choices, format_func=lambda x: names[x], key="verify_vendor")
        verify_vendor = df.loc[df["vendor_id"] == verify_id].iloc[0]
        st.caption(
            f"NDA status: {display_nda_status(verify_vendor)} · "
            f"RFQ access: {rfq_access(verify_vendor)} · "
            f"Expiry: {fmt(verify_vendor['nda_expiry_date'])}"
        )
        nonce = st.session_state.get("nda_form_nonce", 0)
        with st.form("verify_existing_nda"):
            expiry = st.date_input(
                "Verified NDA expiry date", value=None, min_value=date(1900, 1, 1),
                max_value=date(2100, 12, 31), key=f"verified_expiry_{verify_id}_{nonce}",
                help="Enter the expiry date from the signed NDA, not the sourcing activity date.",
            )
            confirmed = st.checkbox(
                "I have checked the signed NDA and verified this expiry date.",
                key=f"verified_confirmation_{verify_id}_{nonce}",
            )
            update_clicked = st.form_submit_button("Update NDA record", type="primary", icon=":material/save:")
        if update_clicked:
            try:
                st.session_state.vendors = update_verified_nda(df, verify_id, expiry, confirmed)
                st.session_state.nda_update_notice = f"NDA record updated for {verify_vendor['vendor_name']}. Download the workbook to keep your changes."
                st.session_state.nda_form_nonce = nonce + 1
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))
        if st.session_state.get("nda_update_notice"):
            st.success(st.session_state.pop("nda_update_notice"))
        st.download_button(
            "Download updated vendor workbook",
            data=workbook_export(df, st.session_state.sample_requests),
            file_name="DIIC_updated_vendors.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            icon=":material/download:",
            help="Exports the current session's vendor table and PoC samples; original source workbook sheets are not included.",
        )
        st.caption("Download and retain this file, then upload it again in a future session. The original workbook is not changed.")
        st.divider()
        st.subheader("Priority NDA alerts · current filters")
        priority = filtered[filtered["nda_status"].isin(["Expired", "Not Signed", "Expiring Soon"])].copy()
        priority["_priority"] = priority["nda_status"].map({"Expired": 0, "Not Signed": 1, "Expiring Soon": 2})
        priority = priority.sort_values(["_priority", "days_to_expiry", "vendor_name"], na_position="last").drop(columns="_priority")
        if priority.empty:
            st.success("No NDA alerts at this time.")
        else:
            st.caption("Prioritized by expiry and verification needs. RFQ access is shown separately from NDA progress.")
            alert_view = display_vendors(priority, priority=True)
            st.dataframe(alert_view.style.map(style_status, subset=["NDA status", "RFQ access"]), width="stretch", hide_index=True, alt="Vendors requiring NDA verification or renewal, sorted by urgency")
        if st.button("Send Batch Renewal Reminder", disabled=priority.empty, help="Simulates a reminder; no messages are sent."):
            st.success(f"Simulation complete: {len(priority)} vendor(s) queued for sourcing review. No emails were sent.")
        st.divider()
        st.subheader("Register a new vendor")
        st.caption("New records are kept in this session only. A valid expiry date is required for a signed NDA.")
        with st.form("onboard_vendor", clear_on_submit=False):
            a, b, c = st.columns(3)
            name = a.text_input("Vendor name *")
            department_new = b.text_input("Department *", placeholder="Engineering")
            category_new = c.text_input("Category *", placeholder="CNC Machining")
            capabilities = a.text_area("Capabilities *")
            materials = b.text_area("Materials supported")
            location_new = c.text_input("Location *", placeholder="Bengaluru, Karnataka")
            lead = a.number_input("Lead time (days)", min_value=0, max_value=3650, value=10)
            status_new = b.selectbox(
                "NDA status", STATUSES, index=3,
                format_func=lambda value: {"Expiring Soon": "Expiring soon", "Not Signed": "Not completed"}.get(value, value),
            )
            expiry_new = c.date_input("NDA expiry date", value=None, help="Required for signed NDAs. Status is determined from the date.")
            contact_person = a.text_input("Contact person")
            email = b.text_input("Contact email *")
            tolerance = c.text_input("Tolerance / specification")
            rating = a.number_input("Rating (0–5; optional)", min_value=0.0, max_value=5.0, value=None, step=0.1)
            sourcing_new = b.selectbox("Initial sourcing stage", SOURCING_STAGES, index=1)
            submitted = st.form_submit_button("Register vendor", type="primary")
        if submitted:
            errors = []
            if not all(x.strip() for x in [name, department_new, category_new, capabilities, location_new, email]):
                errors.append("Complete all required fields marked with *.")
            if email.strip() and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email.strip()):
                errors.append("Enter a valid contact email address.")
            if status_new != "Not Signed" and expiry_new is None:
                errors.append("Provide an expiry date for a signed NDA.")
            if status_new == "Not Signed" and expiry_new is not None:
                errors.append("Remove the expiry date for an unsigned NDA.")
            if errors:
                for error in errors:
                    st.error(error)
            else:
                # The normalizer ensures uniqueness even if a generated ID happens to collide.
                row = {"vendor_id": f"VENDOR-{len(df) + 1:04d}", "vendor_name": name, "department": department_new,
                       "category": category_new, "capabilities": capabilities, "materials_supported": materials,
                       "tolerance_or_spec": tolerance, "location": location_new, "lead_time_days": lead,
                       "nda_status": status_new, "nda_expiry_date": expiry_new, "rating": rating,
                       "contact_person": contact_person, "contact_email": email, "sourcing_status": sourcing_new,
                       "email_provenance": "Manually entered · verify before sending",
                       "data_mode": "Demo" if mode == "Presentation demo" else "Live"}
                st.session_state.vendors = normalize_vendors(pd.concat([df, pd.DataFrame([row])], ignore_index=True))
                st.session_state.onboarding_notice = f"{name.strip()} registered for this session. NDA status is calculated from the expiry date."
                st.rerun()
    if st.session_state.get("onboarding_notice"):
        st.toast(st.session_state.pop("onboarding_notice"), icon="✅")


def launch_streamlit() -> int:
    """Start the server with this Python interpreter when run from an IDE/terminal."""
    script = Path(__file__).resolve()
    command = [sys.executable, "-m", "streamlit", "run", str(script), *sys.argv[1:]]
    print("Starting the DIIC portal with Streamlit. Keep this terminal open.", flush=True)
    print("Use the Local URL printed below. Press Ctrl+C to stop the server.", flush=True)
    try:
        return subprocess.run(command, cwd=str(script.parent), check=False).returncode
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    from streamlit.runtime.scriptrunner import get_script_run_ctx

    if get_script_run_ctx(suppress_warning=True) is None:
        # Plain Python has no browser/session context. Launch the proper runtime
        # instead of executing widgets in bare mode or hiding their warnings.
        raise SystemExit(launch_streamlit())
    main()

