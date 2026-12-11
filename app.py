import hmac
import os
import tempfile

import pandas as pd
import streamlit as st

import processing as p

st.set_page_config(page_title="Prescription Capture", page_icon="🏥", layout="wide")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def login():
    if st.session_state.get("ok"):
        return
    st.title("Nawaloka Prescription Capture")
    try:
        secret = st.secrets["password"]
    except Exception:
        st.error('No password is set. Add password = "..." to the app secrets (see README).')
        st.stop()
    with st.form("login"):
        pw = st.text_input("Password", type="password")
        if st.form_submit_button("Sign in"):
            if hmac.compare_digest(pw.encode(), str(secret).encode()):
                st.session_state.ok = True
                st.rerun()
            st.error("Wrong password. Try again.")
    st.stop()


def show(df):
    t = df.copy()
    for c in t.columns:
        if c in ("Percentage", "Gap %", "Rate"):
            t[c] = t[c].map(lambda v: "" if pd.isna(v) else f"{v:.0%}")
        elif pd.api.types.is_datetime64_any_dtype(t[c]):
            t[c] = t[c].dt.strftime("%d/%m/%Y")
        elif t[c].dtype == object:
            t[c] = t[c].astype("string")
    st.dataframe(t, hide_index=True, width="stretch")


def bars(df, name, value, title):
    st.subheader(title)
    st.bar_chart(df.nlargest(15, value), x=name, y=value, horizontal=True, sort=f"-{value}", color="#1B7F5A")


def process(tx, ca, re_, rx, sens, hospital_no, period):
    raw, name, _ = p.prepare({"Transaction": tx.getvalue(), "Cancellation": ca.getvalue(),
                              "Refund": re_.getvalue()}, hospital_no)
    clean = p.build_clean_df(raw)
    cap, unm, stats, dup, rows = p.match_prescriptions(rx.getvalue(), raw["Transaction"])
    csv_rows = p.csv_rows_by_date(rx.getvalue())
    if period:
        raw, cap, unm = p.filter_period(raw, cap, unm, *period)
        dup = p.filter_dates(dup, *period)
        csv_rows = p.filter_series_dates(csv_rows, *period)
        rows = p.filter_dates(rows, *period, col="Prescription Date")
        clean = p.build_clean_df(raw)
        stats = p.count_stats(int(csv_rows.sum()), cap, dup, unm)
    dates = p.day_dates(clean)
    if not len(dates):
        raise ValueError("No bookings, cancellations or refunds in that period.")
    return dict(raw=raw, name=name, clean=clean, cap=cap, unm=unm, stats=stats, dup=dup, rows=rows,
                csv_rows=csv_rows, d1=dates.min(), d2=dates.max(),
                sens=p.load_sensitivity(sens.getvalue()) if sens else None)


login()
st.sidebar.title("🏥 Prescription Capture")
page = st.sidebar.radio("Menu", ["Dashboard", "Doctors", "Specialities", "Channels",
                                 "Prescription check", "Master Excel"])
with st.sidebar.expander("Upload files", expanded="r" not in st.session_state):
    tx = st.file_uploader("Transaction report", type="xlsx")
    ca = st.file_uploader("Cancellation report", type="xlsx")
    re_ = st.file_uploader("Refund report", type="xlsx")
    rx = st.file_uploader("Prescriptions", type="csv")
    sens = st.file_uploader("Sensitivity workbook (do-not-collect list)", type="xlsx")
    hospital_no = st.number_input("Hospital number", min_value=1, value=15, step=1)
    period = None
    if st.checkbox("Limit to a period"):
        picked = st.date_input("From and to", value=[])
        period = picked if len(picked) == 2 else "incomplete"
    if st.button("Run", type="primary", width="stretch"):
        st.session_state.pop("r", None)
        if not all([tx, ca, re_, rx]):
            st.error("Upload the three reports and the prescriptions CSV.")
        elif period == "incomplete":
            st.error("Pick both the From and To dates.")
        else:
            try:
                st.session_state.r = process(tx, ca, re_, rx, sens, int(hospital_no), period)
            except Exception as e:
                st.error(f"Could not process the files: {e}")
if st.sidebar.button("Sign out"):
    st.session_state.clear()
    st.rerun()

r = st.session_state.get("r")
st.title(page)
if page != "Master Excel" and not r:
    st.info("Upload the files in the left menu, then press Run.")
    st.stop()
if r:
    st.caption(f"{r['name']} | {p.period_label(r['d1'], r['d2'])}")

chosen, extra = [], None
if r and r["sens"]:
    sd = r["sens"]
    chosen = st.sidebar.multiselect("Do not collect", sorted(set(sd.values())), p.default_non_applicable(sd))
    k, summary, na_detail, unmatched_spec = p.capture_summary(r["clean"], r["cap"], sd, chosen, r["name"])
    doc_app, left_out = p.doctor_applicable(r["clean"], r["cap"], sd, chosen)
    k["report_date"] = r["d2"]
    extra = dict(summary=summary, na_detail=na_detail, unmatched_spec=unmatched_spec, doc_app=doc_app)

if page == "Dashboard":
    if not extra:
        st.warning("Upload the sensitivity workbook and press Run to see the dashboard.")
    else:
        cols = st.columns(5)
        for col, (label, value) in zip(cols, [("Total channels", f"{k['total']:,}"), ("Applicable", f"{k['applicable']:,}"),
                                              ("Captured", f"{k['captured']:,}"), ("Capture rate", f"{k['pct']:.1%}"),
                                              ("Not collected", f"{k['gap']:,}")]):
            col.metric(label, value, border=True)
        if k["captured_in_non_app"]:
            st.error(f"{k['captured_in_non_app']:,} prescription(s) were captured from do-not-collect channels.")
        top_n = st.selectbox("Doctors per table", [10, 20, 30, 50], index=1)
        png = p.management_png(k, doc_app, r["name"], left_out, top_n=top_n, period=p.period_label(r["d1"], r["d2"]))
        st.image(png)
        st.download_button("Download dashboard image", png,
                           p.dated_name("Prescription_Capture_Dashboard", "png", r["d1"], r["d2"]), "image/png")
        with st.expander("Do-not-collect list"):
            show(na_detail)
            if len(unmatched_spec):
                st.write("Entries with no channel in these files")
                show(unmatched_spec)

elif page in ("Doctors", "Specialities"):
    fn, name = (p.doctor_capture, "Doctor Name") if page == "Doctors" else (p.speciality_capture, "Speciality")
    t, rng = fn(r["clean"], r["cap"])
    t["Not captured"] = (t["Actual Count"] - t["Captured Channel Count"]).clip(lower=0)
    bars(t, name, "Not captured", "Most channels not captured (top 15)")
    search = st.text_input("Search by name")
    show(t[t[name].str.contains(search, case=False, regex=False)] if search else t)
    st.subheader("Percentage range")
    show(rng)

elif page == "Channels":
    labels = ["Transactions", "Cancellations", "Refunds", "Combined"]
    tabs = st.tabs(labels)
    with tabs[0]:
        by_date, doc, spec = p.transaction_tables(r["raw"]["Transaction"])
        bars(spec, "Specialization", "Patients", "Top specialities")
        for t in (by_date, doc, spec):
            show(t)
    for tab, key, col, label in ((tabs[1], "Cancellation", "Cancel Date", "Cancelled"),
                                 (tabs[2], "Refund", "Refund Date", "Refunded")):
        with tab:
            for t in p.count_report(r["raw"][key], col, label):
                show(t)
    with tabs[3]:
        show(p.wise(r["clean"], ["Specialization"]))
        show(p.wise(r["clean"], ["Doctor Code", "Doctor Name", "Specialization"]))

elif page == "Prescription check":
    show(pd.DataFrame({"Measure": r["stats"].keys(), "Count": r["stats"].values()}))
    st.subheader("Per date")
    show(p.duplicate_summary(r["cap"], r["dup"], r["unm"], r["csv_rows"]))
    st.subheader("Every prescription row")
    show(r["rows"])

else:
    up = st.file_uploader("Your last master Excel (leave empty to start a new one)", type="xlsx")
    if up and st.session_state.get("master_id") != up.file_id:
        try:
            with tempfile.TemporaryDirectory() as tmp:
                path = os.path.join(tmp, "m.xlsx")
                with open(path, "wb") as f:
                    f.write(up.getvalue())
                st.session_state.master = p.load_master(path)
            st.session_state.master_id = up.file_id
        except Exception as e:
            st.error(f"Could not read this master: {e}")
            st.stop()
    master = st.session_state.get("master") or p._empty_master()
    replace = st.checkbox("Replace dates that are already in the master")
    if r and st.button("Add the processed day(s)", type="primary"):
        added = skipped = 0
        for day in p.build_days(r["clean"], r["cap"], r["sens"], chosen, r["name"]):
            if not replace and (master["log"]["Date"] == day["row"]["Date"]).any():
                skipped += 1
                continue
            master, _ = p.upsert_day(master, day)
            added += 1
        st.session_state.master = master
        st.success(f"{added} day(s) saved, {skipped} skipped. Download the master below to keep them.")
    if not len(master["log"]):
        st.info("The master has no days yet. Run your files, then add them here.")
        st.stop()
    log = master["log"]
    first, last = log["Date"].min(), log["Date"].max()
    show(log)
    with tempfile.TemporaryDirectory() as tmp:
        path = p.save_master(os.path.join(tmp, "m.xlsx"), master)
        with open(path, "rb") as f:
            data = f.read()
    st.download_button("Download master Excel", data, p.dated_name("Prescription_Analysis_Master", "xlsx", last), XLSX)
    st.subheader("Reopen saved days")
    a, b = st.columns(2)
    d1 = a.date_input("From", last, min_value=first, max_value=last)
    d2 = b.date_input("To", d1, min_value=first, max_value=last)
    s = p.saved_range(master, d1, d2)
    if s:
        png = p.management_png(s["k"], s["doc"], s["hospital"], s["left_out"], period=p.period_label(d1, d2))
        st.image(png)
        st.download_button("Download this dashboard", png,
                           p.dated_name("Prescription_Capture_Dashboard", "png", d1, d2), "image/png")
    else:
        st.info("No dashboard data is saved for these dates.")

if r:
    sheets = p.build_day_sheets(r["raw"], r["clean"], r["cap"], r["unm"], extra,
                                p.build_days(r["clean"], r["cap"]), r["dup"], r["csv_rows"], r["rows"])
    st.sidebar.download_button("Download all reports (Excel)",
                               lambda: p.everything_bytes(sheets, st.session_state.get("master")),
                               p.dated_name("Prescription_Everything", "xlsx", r["d1"], r["d2"]), XLSX)
