from streamlit.testing.v1 import AppTest
from datetime import date, timedelta
at = AppTest.from_file('app.py', default_timeout=30).run()
assert not at.exception, [x.message for x in at.exception]
print('Initial metrics:', [(m.label, m.value) for m in at.metric])
initial_count = int(at.metric[0].value)
vendors = at.session_state["vendors"]
directory_view = at.dataframe[0].value
assert "NDA status" in directory_view.columns and "RFQ access" in directory_view.columns
assert "nda_status" not in directory_view.columns and "recorded_nda_status" not in directory_view.columns
done = vendors[vendors["recorded_nda_status"].str.strip().str.casefold().eq("done") & vendors["nda_expiry_date"].isna()]
if not done.empty:
    row = directory_view.loc[directory_view["Vendor ID"] == done.iloc[0]["vendor_id"]].iloc[0]
    assert row["NDA status"] == "Completed · expiry unverified"
    assert row["RFQ access"] == "Blocked"
    alert_view = at.dataframe[1].value
    assert "NDA status" in alert_view.columns and "recorded_nda_status" not in alert_view.columns
    status_filter = next(w for w in at.selectbox if w.label == 'NDA status')
    status_filter.select('Completed · expiry unverified').run()
    assert not at.exception
    assert all(at.dataframe[0].value["NDA status"] == 'Completed · expiry unverified')
    next(w for w in at.text_input if w.label == 'Search').set_value('no matching vendor 147369').run()
    assert not at.exception and at.dataframe[0].value.empty
    next(w for w in at.text_input if w.label == 'Search').set_value('').run()
    next(w for w in at.selectbox if w.label == 'NDA status').select('All').run()
first_category = vendors.iloc[0]["category"]
if first_category:
    next(w for w in at.text_input if w.label == 'Search').set_value(first_category).run()
    assert not at.exception, [x.message for x in at.exception]
    assert len(at.dataframe[0].value) >= 1
    next(w for w in at.text_input if w.label == 'Search').set_value('').run()
    assert not at.exception, [x.message for x in at.exception]
blocked_id = vendors.loc[vendors["nda_status"].isin(["Expired", "Not Signed"]), "vendor_id"].iloc[0]
next(w for w in at.selectbox if w.label == 'Select a vendor').select(blocked_id).run()
assert any('RFQ blocked' in e.value for e in at.error)
print('Blocked vendor produces escalation draft')
next(w for w in at.selectbox if w.label == 'Vendor to verify').select(blocked_id).run()
next(w for w in at.date_input if w.label == 'Verified NDA expiry date').set_value(date.today() + timedelta(days=90))
next(w for w in at.button if w.label == 'Update NDA record').click().run()
assert any('Confirm the signed NDA' in e.value for e in at.error)
assert at.session_state["vendors"].loc[lambda d: d.vendor_id == blocked_id, "nda_status"].iloc[0] != "Active"
next(w for w in at.date_input if w.label == 'Verified NDA expiry date').set_value(date.today() + timedelta(days=90))
next(w for w in at.checkbox if w.label.startswith('I have checked')).check()
next(w for w in at.button if w.label == 'Update NDA record').click().run()
assert not at.exception, [x.message for x in at.exception]
assert at.session_state["vendors"].loc[lambda d: d.vendor_id == blocked_id, "nda_status"].iloc[0] == "Active"
assert any('RFQ Email' in t.label for t in at.text_area)
print('Verified NDA updates status and enables an RFQ draft')
for label, value in [('Vendor name *', 'New Demo Vendor'), ('Department *', 'Engineering'), ('Category *', 'Prototyping'), ('Location *', 'Bengaluru'), ('Contact email *', 'demo@example.com')]:
    next(w for w in at.text_input if w.label == label).set_value(value)
next(w for w in at.text_area if w.label == 'Capabilities *').set_value('Rapid prototyping')
next(w for w in at.button if w.label == 'Register vendor').click().run()
assert not at.exception, [x.message for x in at.exception]
print('After onboarding:', [(m.label, m.value) for m in at.metric])
assert int(at.metric[0].value) == initial_count + 1
next(w for w in at.selectbox if w.label == 'Dataset').select('Presentation demo').run()
assert not at.exception, [x.message for x in at.exception]
assert int(at.metric[0].value) == 12
assert len(at.get('plotly_chart')) == 6
next(w for w in at.selectbox if w.label == 'Department').select('Supply Chain').run()
assert int(at.metric[0].value) < 12
next(w for w in at.button if w.label == 'Clear all filters').click().run()
assert not at.exception and int(at.metric[0].value) == 12
next(w for w in at.selectbox if w.label == 'Sourcing status').select('RFQ sent').run()
assert not at.exception
assert all(at.dataframe[0].value["Sourcing status"] == 'RFQ sent')
next(w for w in at.button if w.label == 'Clear all filters').click().run()
next(w for w in at.selectbox if w.label == 'Dataset').select('Live supplier records').run()
assert not at.exception and int(at.metric[0].value) == initial_count
print('Demo isolation, six charts, shared filters and filter reset verified')
