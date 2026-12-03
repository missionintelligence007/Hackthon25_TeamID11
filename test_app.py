"""Core guardrail tests, runnable without Streamlit installed."""
import sys
import types
import unittest
from unittest.mock import patch
import os
from datetime import date, timedelta
from io import BytesIO
from openpyxl import load_workbook

try:
    import streamlit  # noqa: F401
except ImportError:
    stub = types.ModuleType("streamlit")
    stub.set_page_config = lambda **kwargs: None
    sys.modules["streamlit"] = stub

import pandas as pd
import app


class PortalTests(unittest.TestCase):
    def test_enriched_input_and_isolated_demo(self):
        content = (app.APP_DIR / app.ENHANCED_WORKBOOK).read_bytes()
        live, _ = app.read_workbook(content)
        demo, _ = app.read_workbook(content, presentation=True)
        self.assertEqual(len(live), 72)
        self.assertEqual(len(demo), 12)
        self.assertTrue(live["nda_expiry_date"].isna().all())
        self.assertEqual(set(live["data_mode"]), {"Live"})
        self.assertEqual(set(demo["data_mode"]), {"Demo"})
        self.assertTrue(all(app.supplier_email_addresses(v) for v in live["contact_email"]))
        self.assertEqual(sum(any(app.is_demo_address(a) for a in app.supplier_email_addresses(v))
                             for v in live["contact_email"]), 3)
        self.assertEqual(int((live["nda_status"] == "Active").sum()), 0)
        self.assertGreater(int((demo["nda_status"] == "Active").sum()), 0)
        self.assertEqual(app.find_local_workbook().name, app.ENHANCED_WORKBOOK.name)
        # Public fields survive export; demo information does not turn into live records.
        restored, _ = app.read_workbook(app.workbook_export(live, []))
        self.assertEqual(restored["email_provenance"].tolist(), live["email_provenance"].tolist())
        self.assertEqual(restored["nda_status"].tolist(), live["nda_status"].tolist())
        book = load_workbook(BytesIO(content))
        ws = book["Vendor_Master"]
        # No disk write, no real contract attestation: exercise adaptive input mechanics.
        ws["K3"] = date.today() + timedelta(days=60)
        stream = BytesIO()
        book.save(stream)
        book.close()
        changed, _ = app.read_workbook(stream.getvalue())
        row = changed.loc[changed.vendor_id == "SRC-2"].iloc[0]
        self.assertEqual(row["nda_status"], "Active")
        self.assertEqual(row["days_to_expiry"], 60)

    def test_filters_chart_totals_and_reserved_email_guard(self):
        df = app.normalize_vendors(app.sample_vendors())
        self.assertEqual(app.sourcing_stage("No-Response after NDA"), "Follow-up required")
        self.assertEqual(app.sourcing_stage("Received Quote-(High Cost)"), "Commercial review")
        self.assertEqual(app.sourcing_stage(None), "Not recorded")
        one = app.filter_vendors(df, department="Supply Chain", category="NABL Calibration")
        self.assertEqual(len(one), 1)
        empty = app.filter_vendors(df, search="no-match-987654", nda_status="Active")
        self.assertTrue(empty.empty)
        for chart in ("status", "coverage", "stages", "regions", "expiry"):
            self.assertEqual(int(app.analytics_data(df)[chart]["Vendors"].sum()), len(df))
        vendor = df.iloc[0].copy()
        with patch.object(app.smtplib, "SMTP") as smtp:
            with self.assertRaisesRegex(ValueError, "Live sending is disabled"):
                app.send_supplier_message(vendor, "NDA reminder", vendor["contact_email"], "", True)
            smtp.assert_not_called()
        vendor["data_mode"] = "Live"
        with self.assertRaisesRegex(ValueError, "Live sending is disabled"):
            app.send_supplier_message(vendor, "NDA reminder", vendor["contact_email"], "", True)

    def test_professional_nda_labels_and_eligibility(self):
        cases = [
            ("Done", None, "Completed · expiry unverified"),
            (" NDA  SENT ", None, "Sent to supplier"),
            ("Sent", None, "Sent to supplier"),
            ("Not Done", None, "Not completed"),
            ("", None, "Verification required"),
            ("Unknown", None, "Verification required"),
            ("Done", date.today() + timedelta(days=60), "Active"),
            ("Done", date.today() + timedelta(days=10), "Expiring soon"),
            ("Done", date.today() - timedelta(days=1), "Expired"),
        ]
        raw = pd.DataFrame({"vendor_name": [f"Vendor {i}" for i in range(len(cases))],
                            "Commodity": ["Machining"] * len(cases),
                            "NDA Status": [item[0] for item in cases],
                            "NDA Expiry Date": [item[1] for item in cases]})
        df = app.normalize_vendors(app.adapt_sourcing_vendors(raw))
        self.assertEqual([app.display_nda_status(row) for _, row in df.iterrows()],
                         [item[2] for item in cases])
        self.assertEqual([app.rfq_access(row) for _, row in df.iterrows()],
                         ["Blocked"] * 6 + ["Eligible", "Eligible", "Blocked"])
        completed = df.iloc[0]
        self.assertEqual(app.draft_email(completed)[0], "NDA Escalation Email")
        self.assertIn("Completed · expiry unverified", app.draft_email(completed)[1])
        with self.assertRaises(ValueError):
            app.supplier_message(completed, "RFQ request", "Prototype")
        view = app.display_vendors(df, priority=True)
        self.assertEqual(view.loc[0, "NDA status"], "Completed · expiry unverified")
        self.assertEqual(view.loc[0, "RFQ access"], "Blocked")
        self.assertNotIn("nda_status", view.columns)
        self.assertNotIn("recorded_nda_status", view.columns)
        self.assertEqual(df.loc[0, "recorded_nda_status"], "Done")
        self.assertEqual(list(app.display_vendors(df.iloc[0:0], priority=True).columns),
                         list(view.columns))

    def test_supplier_mail_guardrail_and_tls(self):
        df = app.normalize_vendors(app.sample_vendors())
        blocked = df.loc[df.vendor_id == "DEMO-005"].iloc[0].copy()
        blocked["contact_email"] = "supplier@fixture-supplier.co.in"
        with self.assertRaises(ValueError):
            app.supplier_message(blocked, "RFQ request", "prototype")
        with self.assertRaises(ValueError):
            app.send_supplier_message(blocked, "RFQ follow-up", "supplier@fixture-supplier.co.in", "prototype", True)
        with self.assertRaises(ValueError):
            app.send_supplier_message(blocked, "NDA reminder", "stranger@example.com", "", True)
        with self.assertRaises(ValueError):
            app.send_supplier_message(blocked, "NDA reminder", "supplier@fixture-supplier.co.in", "", False)
        active = app.update_verified_nda(df, "DEMO-005", date.today() + timedelta(days=90), True)
        vendor = active.loc[active.vendor_id == "DEMO-005"].iloc[0].copy()
        vendor["contact_email"] = "supplier@fixture-supplier.co.in"
        vendor["data_mode"] = "Live"
        config = {"DIIC_SMTP_HOST": "smtp.example.com", "DIIC_SMTP_PORT": "587",
                  "DIIC_SMTP_USER": "demo", "DIIC_SMTP_PASSWORD": "secret", "DIIC_SMTP_FROM": "sender@example.com"}
        with patch.dict(os.environ, config), patch.object(app.smtplib, "SMTP") as smtp:
            app.send_supplier_message(vendor, "RFQ request", "supplier@fixture-supplier.co.in", "prototype", True)
            client = smtp.return_value.__enter__.return_value
            client.starttls.assert_called_once()
            client.send_message.assert_called_once()
            message = client.send_message.call_args.args[0]
            self.assertEqual(message["To"], "supplier@fixture-supplier.co.in")
        with self.assertRaises(ValueError):
            app.supplier_message(vendor, "RFQ request", "")

    def test_verified_nda_update_and_workbook_roundtrip(self):
        df = app.normalize_vendors(app.sample_vendors())
        vendor_id = "DEMO-005"
        expiry = date.today() + timedelta(days=90)
        with self.assertRaises(ValueError):
            app.update_verified_nda(df, vendor_id, expiry, False)
        with self.assertRaises(ValueError):
            app.update_verified_nda(df, vendor_id, None, True)
        with self.assertRaises(ValueError):
            app.update_verified_nda(df, "unknown", expiry, True)
        self.assertEqual(df.loc[df.vendor_id == vendor_id, "nda_status"].iloc[0], "Not Signed")
        updated = app.update_verified_nda(df, vendor_id, expiry, True)
        row = updated.loc[updated.vendor_id == vendor_id].iloc[0]
        self.assertEqual(row["nda_status"], "Active")
        self.assertEqual(app.draft_email(row)[0], "RFQ Email")
        restored, requests = app.read_workbook(app.workbook_export(updated, ["CNC prototype"]))
        self.assertEqual(requests, ["CNC prototype"])
        self.assertEqual(restored.loc[restored.vendor_id == vendor_id, "nda_expiry_date"].iloc[0], expiry)
        self.assertEqual(restored.loc[restored.vendor_id == vendor_id, "nda_status"].iloc[0], "Active")
        expired = app.update_verified_nda(df, vendor_id, date.today() - timedelta(days=1), True)
        self.assertEqual(app.draft_email(expired.loc[expired.vendor_id == vendor_id].iloc[0])[0], "NDA Escalation Email")

    def test_sourcing_workbook_mapping_and_nda_guardrail(self):
        raw = pd.DataFrame({
            "SL#": [1, 2, 3],
            "Commodity": ["Control Panel", "Casting", "Machining"],
            "vendor_name": ["A", "B", "C"],
            "NDA Status": ["Done", "Done", "Not Done"],
            "Date": [date.today() + timedelta(days=100)] * 3,
            "NDA Expiry Date": [None, date.today() + timedelta(days=60), date.today() + timedelta(days=60)],
            "City": ["Bengaluru"] * 3, "State": ["Karnataka"] * 3, "Country": ["India"] * 3,
            "Status": ["Quote Received", "Sent", "Open"],
            "Supplier Evaluation  Ratings 1 to 10": [8, "-", 12],
            "Contact No ": ["123", "", ""], "Contact No": ["456", "", ""],
        })
        stream = BytesIO()
        with pd.ExcelWriter(stream, engine="openpyxl") as writer:
            raw.to_excel(writer, sheet_name="Vendor_Master", index=False)
        df, _ = app.read_workbook(stream.getvalue())
        self.assertEqual(df.nda_status.tolist(), ["Not Signed", "Active", "Not Signed"])
        self.assertEqual(df.iloc[0].recorded_nda_status, "Done")
        self.assertEqual(df.iloc[0].contact_phone, "123 / 456")
        self.assertEqual(df.iloc[0].location, "Bengaluru, Karnataka, India")
        self.assertEqual(df.iloc[0].category, "Control Panel")
        self.assertEqual(df.iloc[0].rating, 4)
        self.assertTrue(pd.isna(df.iloc[2].rating))
        self.assertEqual(app.draft_email(df.iloc[0])[0], "NDA Escalation Email")
        self.assertEqual(app.draft_email(df.iloc[1])[0], "RFQ Email")
        self.assertEqual(app.normalize_vendors(df).iloc[0].recorded_nda_status, "Done")

    def test_plain_python_launcher(self):
        with patch.object(app.subprocess, "run") as run, \
             patch.object(app.sys, "argv", ["app.py", "--server.headless=true"]):
            run.return_value.returncode = 0
            self.assertEqual(app.launch_streamlit(), 0)
            command = run.call_args.args[0]
            self.assertEqual(command[:4], [sys.executable, "-m", "streamlit", "run"])
            self.assertTrue(command[4].endswith("app.py"))
            self.assertEqual(command[5], "--server.headless=true")
            self.assertEqual(run.call_args.kwargs["cwd"], str(app.Path(app.__file__).resolve().parent))

    def test_compliance_boundaries(self):
        today = date(2026, 12, 3)
        for delta, expected in [(-1, "Expired"), (0, "Expiring Soon"), (1, "Expiring Soon"),
                                (30, "Expiring Soon"), (31, "Active")]:
            self.assertEqual(app.compliance_status("Active", today + timedelta(days=delta), today), (expected, delta))
        self.assertEqual(app.compliance_status("Not Signed", today + timedelta(days=90), today)[0], "Not Signed")
        self.assertEqual(app.compliance_status("Active", "invalid", today)[0], "Not Signed")
        self.assertEqual(app.compliance_status("", today + timedelta(days=90), today)[0], "Not Signed")

    def test_email_guardrail(self):
        for status, expiry, expected in [("Active", date.today() + timedelta(days=31), "RFQ Email"),
                                          ("Active", date.today() + timedelta(days=30), "RFQ Email"),
                                          ("Active", date.today() - timedelta(days=1), "NDA Escalation Email"),
                                          ("Not Signed", date.today() + timedelta(days=100), "NDA Escalation Email"),
                                          ("Active", None, "NDA Escalation Email")]:
            v = pd.Series({"vendor_name": "Test", "nda_status": status, "nda_expiry_date": expiry})
            self.assertEqual(app.draft_email(v)[0], expected)

    def test_normalization_and_unique_ids(self):
        df = app.normalize_vendors(pd.DataFrame([
            {"vendor_id": "1", "vendor_name": "One", "nda_status": "Active", "nda_expiry_date": date.today() + timedelta(days=5), "days_to_expiry": 999},
            {"vendor_id": "1", "vendor_name": "Two", "nda_status": "Not Signed"},
        ]))
        self.assertEqual(df["vendor_id"].tolist(), ["1", "1-2"])
        self.assertEqual(df.iloc[0]["days_to_expiry"], 5)
        self.assertEqual(df.iloc[0]["nda_status"], "Expiring Soon")
        self.assertEqual(len(app.sample_vendors()), 8)

    def test_workbook_and_matching(self):
        stream = BytesIO()
        with pd.ExcelWriter(stream, engine="openpyxl") as writer:
            app.sample_vendors().to_excel(writer, sheet_name="Vendor_Master", index=False)
            pd.DataFrame({"request": ["CNC aluminum enclosure"]}).to_excel(writer, sheet_name="Sample_PoC_Requests", index=False)
        df, requests = app.read_workbook(stream.getvalue())
        self.assertEqual(len(df), 8)
        self.assertEqual(requests, ["CNC aluminum enclosure"])
        ranked = app.ai_semantic_match(requests[0], df)
        self.assertEqual(len(ranked), 8)
        self.assertGreaterEqual(ranked.iloc[0]["match_score"], ranked.iloc[-1]["match_score"])
        with self.assertRaises(ValueError):
            app.normalize_vendors(pd.DataFrame({"other": ["x"]}))


if __name__ == "__main__":
    unittest.main()
