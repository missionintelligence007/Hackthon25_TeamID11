# DIIC supplier intelligence command center

## Files to use

- `app.py` — dashboard entrypoint.
- `DIIC_Vendor_NDA_Enhanced_Input.xlsx` — prepared, auditable input workbook.
- `.streamlit/config.toml` — coordinated light/dark dashboard theme.
- `requirements.txt` — runtime dependencies.
- `EMAIL_SETUP.md` — administrator SMTP configuration guidance.

The updated app and workbook also exist in `F:\Hackathon_6.0\App1.0`.
The previous `App1.0/DIIC_Vendor_NDA_Dynamic_Input.xlsx` was open/locked
when preparing the update. It was not overwritten. The app prioritizes the new
**Enhanced** workbook automatically, so you do not need to rename it.

## Start

```powershell
cd "F:\Hackathon_6.0\App1.0"
python -m streamlit run app.py
```

Alternatively, `python app.py` starts the proper Streamlit runtime.
After extracting the ZIP, run the same command inside its `DIIC_Portal` folder.
If required, install the dependencies with `python -m pip install -r requirements.txt`.

## Understand the data

**Live supplier records** is the default dataset:

- All 72 named suppliers from the original sourcing data are retained.
- Six previously missing contacts were found on public supplier websites.
- Three unmatched contacts have supplier-specific `.example` placeholders,
  labelled **Demo placeholder · DO NOT SEND**.
- Original contact details and sourcing statuses are retained or normalized
  for presentation, with source statuses preserved in a separate audit field.
- Live NDA expiry dates are still unknown. No dates, ratings or lead times
  were fabricated for real suppliers.
- Departments populated during enrichment are *internal routing suggestions*
  based on commodity, not supplier-verified facts.

**Presentation demo**, selected in the sidebar:

- Loads 12 explicitly fictional suppliers with synthetic workflow stages,
  ratings, lead times and date offsets.
- Demonstrates active, expiring, expired, incomplete and unverified NDAs.
- Demo dates move with today's date; they do not affect live suppliers.
- All demo email addresses are reserved placeholders; live sending is blocked.
- Switching datasets replaces session data. Download any session edits first.

The warning about "1 vendor" referred to a missing *expiry date*, not a missing
supplier row. The earlier eight-record screen was the embedded fallback data:
the previous app did not automatically load the dynamic workbook filename.

## Interactive dashboard

The portfolio filters apply to KPI cards, the readiness bar, charts, matching
and the directory. The screen states both the **loaded portfolio count** and
the **matching record count**, and lists active filters.

Use **Clear all filters** to restore the full view.
The sourcing selector lists all supported stages; selecting a stage with no
records returns a clearly empty view, not invented activity.

Charts:

1. NDA progress and expiry verification.
2. Capability coverage split by RFQ eligibility.
3. Current sourcing-stage counts.
4. NDA expiry horizon, including unknown dates.
5. Supplier footprint by city.
6. Lead time versus internal rating, where both values exist.

The live dataset does not have enough lead-time information for chart 6:
an explicit data-availability message is shown instead.
These are current-state analyses, not fabricated historical trends or a
conversion funnel. Top category/city groups retain totals via "Other" groups.

## Edit the input Excel

Edit `Vendor_Master` input fields in rows 2–501.

- `recorded_nda_status`: original sourcing completion record.
- `nda_status`: signed intent; use `Active` only when an executed NDA is on file.
- `nda_expiry_date`: actual verified expiry from that signed agreement.
- `sourcing_status`: current workflow stage, selected from the Excel dropdown.
- `contact_email`: supplier address; replace placeholders with verified contacts.
- `email_provenance`: keep the source/verification note accurate.
- `lead_time_days` and `rating`: enter verified or internally assessed values.

The green formula columns calculate days remaining, NDA validity, RFQ access
and recommended reminders using `TODAY()`. Excel is configured to recalculate
on opening. It does not send emails.

Streamlit independently computes NDA logic from input fields, so it does not
depend on Excel's formula caches. Save the **Enhanced** input workbook to reload
its changed source hash, or upload an edited copy through the sidebar.
For rows beyond 501, extend the Excel table and copy its formulas.

Changes made in Streamlit remain session-only. Use **Download updated vendor
workbook** to retain session edits. That export includes current vendor data
and sample requests, not the entire original audit/template workbook.

## Email guardrails

Emails are never sent automatically or on Excel edits.
SMTP requires administrator configuration and a reviewed, explicit send.
RFQ messages and follow-ups are blocked if NDA validity cannot be verified.
Reserved placeholder domains and all demo records are blocked from sending,
even when a demo NDA appears active.

Public contact publication does not guarantee deliverability or validate a
supplier's identity, capabilities, NDA or qualification. Review these before
real sourcing communications.

## Tests

```powershell
python -m unittest -v test_app
python test_ui.py
```

The SMTP unit test is mocked. Neither test sends real messages.
