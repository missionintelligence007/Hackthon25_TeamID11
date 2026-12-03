# Hackthon25_TeamID11
2026 Hackathon Task

> The supplier workbooks and original input files are not included in this
> repository. Without them, the app uses illustrative sample data, and
> workbook-specific tests require the original input files.

# DIIC Vendor & NDA Intelligence Portal — team package

## Start the app

Extract the ZIP and open a terminal in the extracted `DIIC_Portal` folder.
Install Python 3.11 or newer, then run:

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Open the local URL shown in the terminal. Keep the terminal open while using
the app. To stop it, press Ctrl+C.

## Recommended workbook

`DIIC_Vendor_NDA_Enhanced_Input.xlsx` is the ready-to-use input. The app loads
it automatically when it is next to `app.py`. You can also upload another
workbook with the sidebar uploader.

- `Vendor_Master` contains the 72 named supplier records from the source.
- `Demo_Vendors` contains 12 fictional records for the presentation mode.
- `Public_Sources` and `Source_Vendor_Master` provide provenance and reference
  data. Public information requires confirmation before business use.
- Formula columns calculate NDA status, days remaining, RFQ readiness and
  reminder actions. Excel does not send emails.
- Three supplier-specific `.example` email addresses are demo placeholders,
  not supplier contacts. Replace them with verified contacts before use.

The workbook contains original supplier and contact information. Share it only
with people authorized to receive that data.

## Choose a dataset

In the sidebar, choose **Live supplier records** for actual input data or
**Presentation demo** for fictional records and illustrative dates.
The live records do not contain verified NDA expiry dates. RFQ drafting and
sending remain blocked until a signed NDA and its expiry are verified.
Demo records and placeholder addresses cannot be used for live email sending.

Portfolio filters affect the KPIs, charts, matcher and directory. Use
**Clear all filters** to return to the full view.

## Update data

Edit and save the Enhanced workbook, or upload an edited copy. For a signed
NDA, set `nda_status` to `Active` and enter the real, verified
`nda_expiry_date`; the portal recalculates the current status from that date.
Never use the source sourcing-activity date as an NDA expiry date.

Changes made within Streamlit are session-only. Use **Download updated vendor
workbook** in the NDA tab to retain session changes. That export contains
session vendor data and sample requests, not all the original template and
audit sheets.

## Other files

- `FILES_FOLDER/` — original project inputs and methodology.
- `DIIC_Vendor_NDA_Input_before_enrichment.xlsx` — prior dynamic input backup.
- `DIIC_Vendor_NDA_Dynamic_Input.xlsx` and `DIIC_Vendor_NDA_Ready_Input.xlsx` —
  previous input versions, included for reference. The app prioritizes the
  Enhanced input while all files remain in this folder.
- `enrich_workbook.py` — offline workbook preparation script.
- `EMAIL_SETUP.md` — optional SMTP configuration and safety limitations.
- `DASHBOARD_README.md` — detailed workflow and data definitions.
- `test_app.py` and `test_ui.py` — automated checks for the included snapshot.
- `.streamlit/config.toml` — dashboard theme.

## Email and deployment

The app does not send email automatically when Excel changes. Sending requires
configured SMTP and explicit review and confirmation. No credentials are
included in this package; do not add credentials to a shared ZIP.

This demonstration has no authentication, durable audit log, scheduling or
delivery tracking. Do not expose it to untrusted users or use it for
unattended production email. See `EMAIL_SETUP.md`.

## Checks

For the included, unmodified workbook snapshot:

```powershell
python -m unittest -v test_app
python test_ui.py
```

The SMTP test uses a mock; the checks do not send real email. Some assertions
expect the included 72-live-record and 12-demo-record snapshot and will need
updating if you change the underlying data.
