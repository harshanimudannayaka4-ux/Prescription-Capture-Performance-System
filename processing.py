"""All the data logic (no web code). Same steps as the Colab notebook, for one hospital number.
Prescriptions are matched DAY BY DAY (prescription date = appointment date); each booking (channel) is counted once; a mobile shared by several bookings counts all of them."""
import io
import re
import warnings
import pandas as pd
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", message="Workbook contains no default style")

TYPES = ["Transaction", "Cancellation", "Refund"]
DATE_COLS = ["Appointment Date", "TXN Date", "Cancel Date", "Refund Date"]
MONEY_COLS = ["Booking Charge", "Doctor Fee Cancel", "Hospital Fee Cancel",
              "Doctor Fee All", "Hospital Fee All",
              "Doctor Fee Refund", "Hospital Fee Refund", "Total"]
NEG_COLS = ["Doctor Fee All (Negative)", "Hospital Fee All (Negative)"]


# ------------------------------------------------------------------ dates
def parse_date(s: pd.Series) -> pd.Series:
    """Reads 2026-11-05 as 5 Nov and 05/11/2026 as 5 Nov (never swaps day and month)."""
    t = s.astype("string").str.strip()
    iso = pd.to_datetime(t.str.extract(r"^(\d{4}-\d{2}-\d{2})")[0], format="%Y-%m-%d", errors="coerce")
    dmy = pd.to_datetime(t.str.extract(r"^(\d{1,2}/\d{1,2}/\d{4})")[0], format="%d/%m/%Y", errors="coerce")
    return iso.fillna(dmy)


# ------------------------------------------------------------------ loading
def read_export(data: bytes) -> pd.DataFrame:
    """Read an export whose real headers are below a report-title row."""
    raw = pd.read_excel(io.BytesIO(data), header=None, dtype=object)
    hdr = next((i for i in range(min(15, len(raw)))
                if "ECH Reference" in raw.iloc[i].astype(str).str.strip().tolist()), None)
    if hdr is None:
        raise ValueError("Could not find the 'ECH Reference' header row in the first 15 rows.")
    names, seen = [], set()
    for j, c in enumerate(raw.iloc[hdr].astype(str).str.strip()):
        c = "" if c == "nan" else c
        c = c or f"blank_{j}"
        while c in seen:
            c += "_dup"
        seen.add(c)
        names.append(c)
    df = raw.iloc[hdr + 1:].copy()
    df.columns = names
    return df.reset_index(drop=True)


def hospital_filter(df: pd.DataFrame, hospital_no: int) -> pd.DataFrame:
    """Keep only rows of this hospital number (also drops the report's total row)."""
    num = df["Hospital"].astype("string").str.extract(r"^\s*(\d+)")[0]
    keep = (num == str(hospital_no)).fillna(False).astype(bool)
    return df[keep].reset_index(drop=True)


def prepare(files: dict, hospital_no: int):
    """files = {"Transaction": bytes, "Cancellation": bytes, "Refund": bytes}.
    Returns (raw_data, hospital_name, row_counts)."""
    raw_data, counts = {}, {}
    for label in TYPES:
        full = read_export(files[label])
        t = hospital_filter(full, hospital_no)
        counts[label] = {"file_rows": len(full), "hospital_rows": len(t),
                         "channels": int(t["Patient Name"].count())}      # channels = Patient Name count
        t["Report Type"] = label

        for c in DATE_COLS:
            t[c] = parse_date(t[c])
        for c in MONEY_COLS:
            t[c] = pd.to_numeric(t[c], errors="coerce")
        t["ECH Reference"] = _whole(t["ECH Reference"])
        raw_data[label] = t

    if len(raw_data["Transaction"]) == 0:
        raise ValueError(f"No Transaction rows found for hospital number {hospital_no}.")

    # negative columns
    t = raw_data["Cancellation"]
    for c in ["Doctor Fee All", "Hospital Fee All"]:
        t.insert(t.columns.get_loc(c) + 1, f"{c} (Negative)", -t[c])
    r = raw_data["Refund"]
    r.insert(r.columns.get_loc("Doctor Fee All") + 1, "Doctor Fee All (Negative)", -r["Doctor Fee All"])
    r.insert(r.columns.get_loc("Hospital Fee All") + 1, "Hospital Fee All (Negative)", 0)

    # mobile = last 9 digits of the patient name field
    df = raw_data["Transaction"]
    last9 = df["Patient Name"].astype("string").str.strip().str.slice(-9)
    df.insert(df.columns.get_loc("Patient Name") + 1, "Mobile",
              _whole(last9))

    hospital_name = df["Hospital"].astype(str).str.strip().mode()[0]
    return raw_data, hospital_name, counts


# ------------------------------------------------------------------ summaries
def _ranked(t):
    t = t.reset_index(drop=True)
    t.insert(0, "Rank", t.index + 1)
    return t


def _blank_keys(d: pd.DataFrame, keys: list) -> pd.DataFrame:
    """Blank doctor / speciality cells become '(blank)', so groupby never drops those rows."""
    d = d.copy()
    for k in keys:
        d[k] = d[k].astype("string").str.strip().fillna("(blank)").replace("", "(blank)")
    return d


def _by_date(d: pd.DataFrame, date_col: str, cname: str, count_col: str = "Patient Name") -> pd.DataFrame:
    """Count of count_col per date; rows without a date are kept as '(no date)'."""
    g = d.groupby(date_col, dropna=False)[count_col].count()
    labels = pd.Series(g.index).dt.strftime("%d/%m/%Y").fillna("(no date)")
    return pd.DataFrame({date_col: labels.to_numpy(), cname: g.to_numpy()})


def transaction_tables(tx: pd.DataFrame, report_date=None):
    d = tx if report_date is None else tx[tx["Appointment Date"] == pd.Timestamp(report_date)]
    by_date = _by_date(d, "Appointment Date", "Patients")
    d = _blank_keys(d, ["Doctor Code", "Doctor Name", "Specialization"])

    agg = dict(Patients=("Patient Name", "count"), Booking_Charge=("Booking Charge", "sum"),
               Doctor_Fee=("Doctor Fee All", "sum"), Hospital_Fee=("Hospital Fee All", "sum"))
    doc = _ranked(d.groupby(["Doctor Code", "Doctor Name", "Specialization"]).agg(**agg)
                   .reset_index().sort_values("Patients", ascending=False))
    spec = _ranked(d.groupby("Specialization").agg(**agg)
                    .reset_index().sort_values("Patients", ascending=False))
    return by_date, doc, spec


def count_report(t: pd.DataFrame, date_col: str, label: str, date_filter=None):
    d = t if date_filter is None else t[t[date_col] == pd.Timestamp(date_filter)]
    cname = f"{label} Channels"
    by_date = _by_date(d, date_col, cname)
    d = _blank_keys(d, ["Doctor Code", "Doctor Name", "Specialization"])
    doc = _ranked(d.groupby(["Doctor Code", "Doctor Name", "Specialization"])["Patient Name"]
                   .count().rename(cname).reset_index().sort_values(cname, ascending=False))
    spec = _ranked(d.groupby("Specialization")["Patient Name"]
                    .count().rename(cname).reset_index().sort_values(cname, ascending=False))
    return by_date, doc, spec


def captured_tables(captured: pd.DataFrame, report_date=None):
    """Captured prescriptions by doctor and speciality.
    Doctor / speciality were looked up in the Transaction table by the Final reference number
    (the 'VLOOKUP' done in match_prescriptions)."""
    d = captured if report_date is None else captured[captured["Date"] == pd.Timestamp(report_date)]
    cname = "Captured Prescriptions"
    by_date = _by_date(d, "Date", cname, count_col="Final")
    d = _blank_keys(d, ["Doctor Code", "Doctor Name", "Specialization"])
    doc = _ranked(d.groupby(["Doctor Code", "Doctor Name", "Specialization"])
                   .agg(**{cname: ("Final", "count")}).reset_index()
                   .sort_values(cname, ascending=False))
    spec = _ranked(d.groupby("Specialization").agg(**{cname: ("Final", "count")}).reset_index()
                    .sort_values(cname, ascending=False))
    return by_date, doc, spec


# ------------------------------------------------------------------ speciality wise capture (Excel-style sheet)
RANGE_ORDER = ["0% - 29%", "30% - 49%", "50% - 74%", "75% - 100%", "Zero Patients", "Zero Captured"]


def _norm_spec(s: pd.Series) -> pd.Series:
    """Same speciality written with different spacing counts as one speciality; blanks stay visible."""
    s = s.astype("string").str.replace(r"\s+", " ", regex=True).str.strip()
    return s.fillna("(blank)").replace("", "(blank)")


def _range_label(actual, captured, pct):
    if actual <= 0:
        return "Zero Patients"
    if captured <= 0:
        return "Zero Captured"
    if pct < 0.30:
        return "0% - 29%"
    if pct < 0.50:
        return "30% - 49%"
    if pct < 0.75:
        return "50% - 74%"
    return "75% - 100%"


def speciality_capture(clean_df: pd.DataFrame, captured: pd.DataFrame):
    """Speciality wise channel count and captured prescriptions, with the capture range.
    Count of Patients = Transaction, Cancel / Refund Appointment = Cancellation / Refund (Patient Name counts),
    Actual Count = Count of Patients - Cancel - Refund, Captured Channel Count = Final reference numbers
    (doctor / speciality looked up in the Transaction table), Percentage = Captured / Actual."""
    d = clean_df.copy()
    d["Specialization"] = _norm_spec(d["Specialization"])
    counts = (d.pivot_table(index="Specialization", columns="Report Type", values="Patient Name",
                            aggfunc="count", fill_value=0)
                .reindex(columns=TYPES, fill_value=0)
                .rename(columns={"Transaction": "Count of Patients", "Cancellation": "Cancel Appointment",
                                 "Refund": "Refund Appointment"}))
    cap = (captured.assign(Specialization=_norm_spec(captured["Specialization"]))
                   .groupby("Specialization")["Final"].count().rename("Captured Channel Count"))
    t = counts.join(cap, how="outer").fillna(0).astype(int)
    t["Actual Count"] = t["Count of Patients"] - t["Cancel Appointment"] - t["Refund Appointment"]
    t["Percentage"] = t["Captured Channel Count"] / t["Actual Count"].where(t["Actual Count"] > 0)
    t["Range"] = [_range_label(a, c, p_) for a, c, p_ in zip(t["Actual Count"], t["Captured Channel Count"], t["Percentage"])]
    t = (t.reset_index().rename(columns={"Specialization": "Speciality"})
           .sort_values(["Count of Patients", "Actual Count"], ascending=False).reset_index(drop=True))
    t.insert(0, "No", t.index + 1)
    t = t[["No", "Speciality", "Count of Patients", "Cancel Appointment", "Refund Appointment",
           "Actual Count", "Captured Channel Count", "Percentage", "Range"]]

    rng = range_summary(t, "Speciality", "No of Specialities")
    return t, rng


def doctor_capture(clean_df: pd.DataFrame, captured: pd.DataFrame):
    """Same as speciality_capture, one row per doctor (Doctor Code).
    Doctor name / speciality are taken from the first row that has them."""
    d = clean_df.copy()
    d["Doctor Code"] = _norm_spec(d["Doctor Code"])
    counts = (d.pivot_table(index="Doctor Code", columns="Report Type", values="Patient Name",
                            aggfunc="count", fill_value=0)
                .reindex(columns=TYPES, fill_value=0)
                .rename(columns={"Transaction": "Count of Patients", "Cancellation": "Cancel Appointment",
                                 "Refund": "Refund Appointment"}))
    cap_in = captured.assign(**{"Doctor Code": _norm_spec(captured["Doctor Code"])})
    cap = cap_in.groupby("Doctor Code")["Final"].count().rename("Captured Channel Count")
    t = counts.join(cap, how="outer").fillna(0).astype(int)

    info = pd.concat([d[["Doctor Code", "Doctor Name", "Specialization"]],
                      cap_in[["Doctor Code", "Doctor Name", "Specialization"]]], ignore_index=True)
    info["Doctor Name"] = _norm_spec(info["Doctor Name"])
    info["Specialization"] = _norm_spec(info["Specialization"])
    info = info[info["Doctor Name"] != "(blank)"].drop_duplicates("Doctor Code").set_index("Doctor Code")
    t = t.join(info[["Doctor Name", "Specialization"]])
    t["Doctor Name"] = t["Doctor Name"].fillna("(blank)")
    t["Specialization"] = t["Specialization"].fillna("(blank)")

    t["Actual Count"] = t["Count of Patients"] - t["Cancel Appointment"] - t["Refund Appointment"]
    t["Percentage"] = t["Captured Channel Count"] / t["Actual Count"].where(t["Actual Count"] > 0)
    t["Range"] = [_range_label(a, c, p_) for a, c, p_ in zip(t["Actual Count"], t["Captured Channel Count"], t["Percentage"])]
    t = (t.reset_index().sort_values(["Count of Patients", "Actual Count"], ascending=False).reset_index(drop=True))
    t.insert(0, "No", t.index + 1)
    t = t[["No", "Doctor Code", "Doctor Name", "Specialization", "Count of Patients", "Cancel Appointment",
           "Refund Appointment", "Actual Count", "Captured Channel Count", "Percentage", "Range"]]

    rng = range_summary(t, "Doctor Code", "No of Doctors")
    return t, rng


def period_text(clean_df: pd.DataFrame) -> str:
    d = clean_df.loc[clean_df["Report Type"] == "Transaction", "Appointment Date"].dropna()
    if d.empty:
        return ""
    def o(x):
        n = x.day
        suf = "th" if 11 <= n % 100 <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
        return f"{n}{suf} of {x:%B}"
    a, b = d.min(), d.max()
    return f"{o(a)} {a.year}" if a == b else f"{o(a)} to {o(b)} {b.year}"


def speciality_excel_bytes(t: pd.DataFrame, rng: pd.DataFrame, hospital_name: str, period: str,
                           title: str = "Speciality Wise Channel Count", side_title: str = "Speciality wise",
                           sheet: str = "Speciality wise channel count", name_col: str = "Speciality") -> bytes:
    """Excel file laid out like the 'channel count' sheets (table on the left, range summary on the right).
    Used for both the speciality table and the doctor table (name_col = 'Doctor Name')."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    peach = PatternFill("solid", fgColor="FCD5B4")
    blue = PatternFill("solid", fgColor="DCE6F1")
    f_norm, f_bold = Font(name="Times New Roman", size=11), Font(name="Times New Roman", size=11, bold=True)
    side_col = len(t.columns) + 2                      # first column of the range summary (K for 9 columns)

    for cell, text in [("A1", "Nawaloka Hospitals PLC"), ("A2", title), ("A3", period),
                       ("A5", "Hospital"), ("B5", hospital_name)]:
        ws[cell] = text
        ws[cell].font = f_bold
    ws.cell(row=5, column=side_col, value=side_title).font = f_bold

    head_row = 7
    peach_cols = {name_col, "Actual Count", "Captured Channel Count", "Percentage"}
    for j, col in enumerate(t.columns, start=1):
        c = ws.cell(row=head_row, column=j, value=col)
        c.font, c.border = f_bold, box
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if col in peach_cols:
            c.fill = peach
    ws.row_dimensions[head_row].height = 45

    for i, row in enumerate(t.itertuples(index=False), start=head_row + 1):
        for j, (col, v) in enumerate(zip(t.columns, row), start=1):
            v = None if pd.isna(v) else v
            c = ws.cell(row=i, column=j, value=v)
            c.font, c.border = f_norm, box
            if col == name_col:
                c.fill = peach
            elif col == "Percentage":
                c.number_format = "0%"
            elif col not in ("No", "Range", "Doctor Code", "Doctor Name", "Specialization", "Speciality"):
                c.number_format = "#,##0"

    for j, col in enumerate(rng.columns, start=side_col):
        c = ws.cell(row=head_row, column=j, value=col)
        c.font, c.fill = f_bold, blue
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(rng.itertuples(index=False), start=head_row + 1):
        last = (row[0] == "Grand Total")
        for j, v in enumerate(row, start=side_col):
            v = None if (not isinstance(v, str) and pd.isna(v)) else v
            c = ws.cell(row=i, column=j, value=v)
            c.font = f_bold if last else f_norm
            if last:
                c.fill = blue
            if j > side_col:
                c.number_format = "0%" if rng.columns[j - side_col] == "Percentage" else "#,##0"

    widths = {"No": 6, "Speciality": 46, "Doctor Code": 12, "Doctor Name": 34, "Specialization": 32, "Range": 13}
    for j, col in enumerate(t.columns, start=1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(col, 14)
    ws.column_dimensions[get_column_letter(side_col - 1)].width = 3
    for j, width in enumerate([20, 18, 22, 22, 12], start=side_col):
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = ws.cell(row=head_row + 1, column=list(t.columns).index(name_col) + 2)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_clean_df(raw_data: dict) -> pd.DataFrame:
    txn = raw_data["Transaction"].copy()
    can = raw_data["Cancellation"].copy()
    ref = raw_data["Refund"].copy()
    for x in (can, ref):
        x["Hospital Fee All"] = x["Hospital Fee All (Negative)"]
        x["Doctor Fee All"] = x["Doctor Fee All (Negative)"]
    common = [c for c in txn.columns if c in can.columns and c in ref.columns]
    # nothing is dropped here: the report's total row was already removed by the hospital filter
    return pd.concat([txn[common], can[common], ref[common]], ignore_index=True)


def wise(df: pd.DataFrame, keys: list) -> pd.DataFrame:
    df = _blank_keys(df, keys)
    counts = (df.pivot_table(index=keys, columns="Report Type", values="Patient Name",
                             aggfunc="count", fill_value=0)
                .reindex(columns=TYPES, fill_value=0)
                .rename(columns={"Transaction": "Transaction Channels",
                                 "Cancellation": "Cancelled Channels",
                                 "Refund": "Refunded Channels"}))
    fees = (df.groupby(keys)[["Doctor Fee All", "Hospital Fee All"]].sum()
              .rename(columns={"Doctor Fee All": "Doctor Fee (Net)",
                               "Hospital Fee All": "Hospital Fee (Net)"}))
    out = counts.join(fees).reset_index()
    out.columns.name = None
    out["Actual Channels"] = (out["Transaction Channels"] - out["Cancelled Channels"]
                              - out["Refunded Channels"])
    out = out[keys + ["Transaction Channels", "Cancelled Channels", "Refunded Channels",
                      "Actual Channels", "Doctor Fee (Net)", "Hospital Fee (Net)"]]
    return _ranked(out.sort_values("Actual Channels", ascending=False))


# ------------------------------------------------------------------ prescriptions
ROW_DATA_COLS = ["CSV Row", "No", "Prescription Date", "Reference No", "Mobile", "Ref Lookup", "Mobile Lookup", "Final Reference",
                 "Doctor Code", "Doctor Name", "Specialization", "Result", "Matched By", "Captured By CSV Row", "Note"]

HOW_STEPS = [
    ("1", "Take ONE DAY at a time: the prescription rows of that day, and the bookings (transactions) with the same appointment date.", "Prescription Rows"),
    ("2", "Reference check: look up the prescription's Reference No in the transaction sheet. If it is found, that reference is the Final reference.", None),
    ("3", "Mobile check: for the rows not found in step 2, look up the mobile number in the transaction sheet. The booking reference found is the Final reference. "
          "If the mobile belongs to several bookings (for example a mother and her son), every one of them is a Final reference.", "Final References Found"),
    ("4", "Rows where nothing is found are Not Matched.", "Not Matched"),
    ("5", "For every Final reference, look up the doctor code, doctor name and speciality in the transaction sheet.", None),
    ("6", "Duplicate = the same Final reference, doctor code, doctor name and speciality as an earlier line. Only the first one is captured.", "Duplicates"),
    ("7", "Captured prescriptions = Final references found - duplicates.", "Captured (Final References)"),
    ("8", "Check: Prescription Rows = Captured + Duplicates + Not Matched - Extra References (a shared mobile gives one row several references). The Check must be 0.", "Check (must be 0)"),
]


def how_it_works_table(summary: pd.DataFrame) -> pd.DataFrame:
    """The steps in plain words, with the totals of this report next to them."""
    tot = summary.iloc[-1]
    rows = [(s, t, int(tot[k]) if k else "") for s, t, k in HOW_STEPS]
    rows.append(("", "Extra References (Shared Mobile): references found beyond the first one for a row", int(tot["Extra References (Shared Mobile)"])))
    return pd.DataFrame(rows, columns=["Step", "What happens", "This report"])


def count_stats(n_rows, captured, duplicates, unmatched) -> dict:
    """The counts that must add up: rows in the CSV, not matched, Final references found, duplicates, captured."""
    lines = pd.concat([captured[["CSV Row"]], duplicates[["CSV Row"]]])
    rows_w = int(lines["CSV Row"].nunique())                 # rows that have at least one Final reference
    found = len(lines)                                       # Final references found (a shared mobile gives a row several)
    extra = found - rows_w
    cap, dup, unm = len(captured), len(duplicates), len(unmatched)
    return {
        "Prescription rows (rows in the CSV)": n_rows,
        "  Not matched (no Final reference found)": unm,
        "  Rows with a Final reference": rows_w,
        "  Check: rows - (not matched + rows with a Final reference), must be 0": n_rows - (unm + rows_w),
        "Final references found (reference look-up + mobile look-up)": found,
        "  = rows with a Final reference": rows_w,
        "  + extra references from shared mobiles (1 row, several bookings)": extra,
        "Duplicates (same Final reference, doctor code, doctor name and speciality)": dup,
        "Captured prescriptions (Final references found - duplicates)": cap,
        "  Check: rows - (captured + duplicates + not matched - extra), must be 0": n_rows - (cap + dup + unm - extra),
    }


REASON_DUP = "Same booking (Final reference), doctor code, doctor name and speciality already captured by an earlier row"


def _day_key(num: pd.Series, day: pd.Series) -> pd.Series:
    """'<number>|<yyyy-mm-dd>': a reference / mobile number only matches a channel on the SAME date (blank if either part is missing)."""
    return num.astype("string") + "|" + pd.to_datetime(day).dt.strftime("%Y-%m-%d").astype("string")


def match_prescriptions(rx_bytes: bytes, tx: pd.DataFrame):
    """Match every prescription row to bookings (channels), DAY BY DAY.
    A prescription dated D is looked up only among the Transaction rows whose Appointment Date is D:
      1) its Reference No against ECH Reference (first choice);
      2) only when the reference does not match: its mobile (last 9 digits) against the bookings' mobile.
         If that mobile belongs to SEVERAL bookings that day (e.g. mother and son), ALL of them are captured.
    A row is a DUPLICATE when an earlier row (same day) already captured the same booking: the same Final reference with the same
    doctor code, doctor name and speciality (looked up from the transaction sheet). The mobile number is not part of the duplicate rule.
    Captured prescriptions = Final references found - duplicates (a mobile that belongs to several bookings gives several Final references).
    Returns (captured, unmatched, stats, duplicates, row_data).
    captured / duplicates have ONE LINE PER FINAL REFERENCE; row_data lists every line with both look-ups so each case can be followed."""
    rx = pd.read_csv(io.BytesIO(rx_bytes), dtype=str)
    rx.columns = rx.columns.str.strip()
    rx = rx.loc[:, ~rx.columns.str.startswith("Unnamed")].copy()

    ref_num = pd.to_numeric(rx["Reference No"].astype("string").str.strip(), errors="coerce")
    bad_ref = int(_not_whole(ref_num).sum())                  # a number with decimals cannot be a reference number
    rx["Reference No"] = _whole(ref_num)
    rx["Mobile"] = _whole(rx["Mobile"].astype("string").str.strip().str.replace(r"\.0+$", "", regex=True)
                          .str.replace(r"\D", "", regex=True).str[-9:])
    rx["Date"] = parse_date(rx["Date"]).dt.normalize()
    rx["No"] = _whole(rx["No"])
    rx["_row"] = range(len(rx))

    tx = tx[tx["ECH Reference"].notna()].copy()
    tx["_day"] = tx["Appointment Date"].dt.normalize()
    tx["_mk"] = _day_key(tx["Mobile"], tx["_day"])
    rx["_mkey"] = _day_key(rx["Mobile"], rx["Date"])

    # 1) reference number, same date
    ref_keys = _day_key(tx["ECH Reference"], tx["_day"])
    rx["Ref from Reference"] = rx["Reference No"].where(_day_key(rx["Reference No"], rx["Date"]).isin(ref_keys))
    by_ref = rx["Ref from Reference"].notna()

    # 2) mobile number, same date: ALL bookings of that mobile (only for rows whose reference did not match)
    tx_mob = tx.loc[tx["_mk"].notna(), ["_mk", "ECH Reference"]]
    from_mob = (rx.loc[~by_ref & rx["_mkey"].notna(), ["_row", "_mkey"]]
                  .merge(tx_mob, left_on="_mkey", right_on="_mk")[["_row", "ECH Reference"]]
                  .rename(columns={"ECH Reference": "Final"}))
    n_cand = from_mob.groupby("_row")["Final"].transform("size")
    from_mob["Matched By"] = [("Mobile" if n == 1 else f"Mobile (shared by {n} bookings)") for n in n_cand]
    from_ref = rx.loc[by_ref, ["_row"]].assign(Final=rx.loc[by_ref, "Ref from Reference"])
    from_ref["Matched By"] = "Reference"
    cand = pd.concat([from_ref, from_mob]).sort_values("_row", kind="stable")
    cand["Final"] = _whole(cand["Final"])

    base = rx[["_row", "No", "Emp No", "Reference No", "Mobile", "Date"]].copy()
    base["CSV Row"] = base["_row"] + 2                       # row number in the CSV file (row 1 = header)
    has = base["_row"].isin(cand["_row"])
    info = (tx.drop_duplicates("ECH Reference")
              .set_index("ECH Reference")[["Doctor Code", "Doctor Name", "Specialization"]])
    cols = ["No", "Emp No", "Reference No", "Mobile", "Final", "Doctor Code", "Doctor Name", "Specialization", "Date", "CSV Row"]

    # line by line (CSV order): every Final reference found is a line. A line is a DUPLICATE when an earlier line already has the same
    # Final reference + doctor code + doctor name + speciality; otherwise it is captured.
    doc = info.to_dict("index")

    def _key(b):
        d = doc.get(int(b), {})
        return (int(b),) + tuple(str(d.get(f)) if pd.notna(d.get(f)) else "" for f in ("Doctor Code", "Doctor Name", "Specialization"))

    seen, recs = set(), []
    for r, grp in cand.groupby("_row", sort=True):
        for b, how_ in zip(grp["Final"].tolist(), grp["Matched By"].tolist()):
            k = _key(b)
            recs.append((r, int(b), how_, "Duplicate" if k in seen else "Captured"))
            seen.add(k)
    lines = pd.DataFrame(recs, columns=["_row", "Final", "Matched By", "Result"])
    lines["Final"] = _whole(lines["Final"])
    lines = lines.merge(base, on="_row", how="left").join(info, on="Final").sort_values("_row", kind="stable")

    cap_lines = lines[lines["Result"] == "Captured"]
    captured = cap_lines[cols + ["Matched By"]].reset_index(drop=True)
    cap_no = cap_lines.drop_duplicates("Final").set_index("Final")["No"]
    cap_row = cap_lines.drop_duplicates("Final").set_index("Final")["CSV Row"]
    duplicates = lines[lines["Result"] == "Duplicate"].copy()
    duplicates["Duplicate Reason"] = REASON_DUP
    duplicates["Captured By CPMS No"] = _whole(duplicates["Final"].map(cap_no))        # the line that captured this booking
    duplicates["Captured By CSV Row"] = _whole(duplicates["Final"].map(cap_row))
    duplicates = duplicates[cols + ["Matched By", "Duplicate Reason", "Captured By CPMS No", "Captured By CSV Row"]].reset_index(drop=True)

    unmatched = base[~has].copy()
    unmatched["Final"] = pd.array([pd.NA] * len(unmatched), dtype="Int64")
    for c_ in ("Doctor Code", "Doctor Name", "Specialization"):
        unmatched[c_] = pd.NA
    unmatched = unmatched[cols].reset_index(drop=True)

    # statistics
    mob_lookup = tx_mob.drop_duplicates(subset="_mk", keep="first").set_index("_mk")["ECH Reference"]
    ref_from_mobile = _whole(rx["_mkey"].map(mob_lookup))
    other_day = (~has) & (rx["Reference No"].isin(tx["ECH Reference"]) | rx["Mobile"].isin(tx["Mobile"].dropna()))
    stats = count_stats(len(rx), captured, duplicates, unmatched)
    stats.update({
        "Matched by reference (same date)": int(by_ref.sum()),
        "Matched by mobile only (same date)": int(from_mob["_row"].nunique()),
        "  of which: mobile shared by several bookings (all of them counted)": int(from_mob.loc[n_cand > 1, "_row"].nunique()),
        "Not matched: booking exists but on a different date": int(other_day.sum()),
        "Reference and mobile point to different bookings": int(
            (by_ref & ref_from_mobile.notna() & (rx["Ref from Reference"] != ref_from_mobile)).sum()),
    })
    if bad_ref:
        stats["Reference No with decimals (not used for matching)"] = bad_ref

    # row data: one line per Final reference + one line per not-matched row, with both look-ups, so each case can be followed
    rd = lines.copy()
    rd["Ref Lookup"] = _whole(rd["_row"].map(rx.set_index("_row")["Ref from Reference"]))
    rd["Mobile Lookup"] = rd["Final"].where(rd["Matched By"].str.startswith("Mobile"))
    nref = lines.groupby("_row")["Final"].transform("size")
    rd["Note"] = ["" if n == 1 else f"Mobile belongs to {n} bookings: all of them counted" for n in nref]
    rd["Captured By CSV Row"] = _whole(rd["Final"].map(cap_row)).where(rd["Result"] == "Duplicate")
    un = base[~has].copy()
    un["Final"] = pd.array([pd.NA] * len(un), dtype="Int64")
    un["Result"], un["Matched By"] = "Not Matched", ""
    un["Note"] = ["Booking exists but on a different appointment date" if o else "No booking found" for o in other_day.loc[un.index]]
    for c_ in ("Doctor Code", "Doctor Name", "Specialization"):
        un[c_] = pd.NA
    rd = pd.concat([rd, un], ignore_index=True).rename(columns={"Date": "Prescription Date", "Final": "Final Reference"})
    rd = rd.sort_values(["CSV Row", "Final Reference"], kind="stable")[ROW_DATA_COLS].reset_index(drop=True)
    return captured, unmatched, stats, duplicates, rd


def csv_rows_by_date(rx_bytes: bytes) -> pd.Series:
    """Independent count: how many rows the prescription CSV has for each date (blank/unreadable dates are counted too)."""
    rx = pd.read_csv(io.BytesIO(rx_bytes), dtype=str)
    rx.columns = rx.columns.str.strip()
    d = parse_date(rx["Date"]).dt.normalize()
    return d.value_counts(dropna=False).rename("CSV Rows").sort_index()


def filter_series_dates(s, d1, d2):
    """Keep the dates of a per-date count that are inside d1..d2."""
    if s is None:
        return None
    idx = pd.to_datetime(s.index)
    return s[(idx >= pd.Timestamp(d1).normalize()) & (idx <= pd.Timestamp(d2).normalize())]


def duplicate_summary(captured, duplicates, unmatched, csv_rows=None) -> pd.DataFrame:
    """Per prescription date, in Final references:
       Final References Found = Captured + Duplicates;   Prescription Rows = Captured + Duplicates + Not Matched - Extra References (Check must be 0)."""
    def n(df, name):
        if df is None or not len(df):
            return pd.Series(dtype="int64", name=name)
        return df["Date"].dt.normalize().value_counts(dropna=False).rename(name)
    both = pd.concat([x[["Date", "CSV Row"]] for x in (captured, duplicates) if x is not None and len(x)], ignore_index=True) \
        if any(x is not None and len(x) for x in (captured, duplicates)) else None
    parts = [n(unmatched, "Not Matched"), n(duplicates, "Duplicates"), n(captured, "Captured (Final References)"),
             n(both.drop_duplicates("CSV Row") if both is not None else None, "_rows_w")]
    if csv_rows is not None:
        parts.append(csv_rows.rename("Prescription Rows"))
    t = pd.concat(parts, axis=1).fillna(0).astype(int)
    t["Final References Found"] = t["Captured (Final References)"] + t["Duplicates"]
    t["Extra References (Shared Mobile)"] = t["Final References Found"] - t["_rows_w"]
    if csv_rows is None:
        t["Prescription Rows"] = t["_rows_w"] + t["Not Matched"]
    t["Check (must be 0)"] = t["Prescription Rows"] - (t["Captured (Final References)"] + t["Duplicates"] + t["Not Matched"] - t["Extra References (Shared Mobile)"])
    t = t[["Prescription Rows", "Not Matched", "Final References Found", "Duplicates", "Captured (Final References)",
           "Extra References (Shared Mobile)", "Check (must be 0)"]]
    real = sorted(i for i in t.index if pd.notna(i))
    t = t.reindex(real + ([pd.NaT] if t.index.isna().any() else []))
    t.index = [pd.Timestamp(i).strftime("%d/%m/%Y") if pd.notna(i) else "(no date)" for i in t.index]
    t.loc["Total"] = t.sum()
    t.index.name = "Date"
    return t.reset_index()


def duplicate_check_table(captured, duplicates, tx) -> pd.DataFrame:
    """One block per booking that has duplicate rows: the CAPTURED row first, then its DUPLICATE rows, so each case can be checked by eye."""
    if duplicates is None or not len(duplicates):
        return pd.DataFrame(columns=["Group", "Status", "Why Removed", "ECH Reference", "Patient Name", "Appointment Date",
                                     "Doctor Code", "Doctor Name", "Specialization", "CPMS No", "CSV Row", "Reference No", "Mobile", "Prescription Date", "Matched By"])
    k = captured.assign(Status="CAPTURED (kept)", **{"Why Removed": ""})
    d = duplicates.assign(Status="DUPLICATE (removed)").rename(columns={"Duplicate Reason": "Why Removed"})
    allr = pd.concat([k[k["Final"].isin(d["Final"])], d], ignore_index=True)
    allr["_s"] = allr["Status"].str.startswith("DUP").astype(int)
    allr = allr.sort_values(["Date", "Final", "_s", "No"], kind="stable")
    order = {b: i + 1 for i, b in enumerate(allr["Final"].drop_duplicates())}
    allr["Group"] = allr["Final"].map(order)
    allr = allr.sort_values(["Group", "_s", "No"], kind="stable")
    names = tx.drop_duplicates("ECH Reference").set_index("ECH Reference")[["Patient Name", "Appointment Date"]]
    allr = allr.join(names, on="Final")
    out = allr.rename(columns={"Final": "ECH Reference", "No": "CPMS No", "Date": "Prescription Date"})
    return out[["Group", "Status", "Why Removed", "ECH Reference", "Patient Name", "Appointment Date", "Doctor Code",
                "Doctor Name", "Specialization", "CPMS No", "CSV Row", "Reference No", "Mobile", "Prescription Date", "Matched By"]].reset_index(drop=True)


def _style_duplicate_check(ws, tbl):
    """Green = the row that was captured, orange = the duplicate rows removed; a thick line starts every booking."""
    green, amber = PatternFill("solid", fgColor="E2F0D9"), PatternFill("solid", fgColor="FCE4D6")
    head, thick = PatternFill("solid", fgColor="1F2A44"), Side(style="medium", color="1F2A44")
    n = len(tbl.columns)
    for c in ws[1]:
        c.fill, c.font = head, Font(bold=True, color="FFFFFF")
    status, grp = list(tbl["Status"]), list(tbl["Group"])
    for i, (s, g) in enumerate(zip(status, grp), start=2):
        kept = s.startswith("CAPTURED")
        first = i == 2 or g != grp[i - 3]
        for j in range(1, n + 1):
            cell = ws.cell(row=i, column=j)
            cell.fill = green if kept else amber
            if first:
                cell.border = Border(top=thick)
        ws.cell(row=i, column=2).font = Font(bold=True, color="375623" if kept else "C55A11")
    ws.cell(row=1, column=n + 2, value="Green = captured row (kept)").fill = green
    ws.cell(row=2, column=n + 2, value="Orange = duplicate row (removed)").fill = amber
    ws.cell(row=3, column=n + 2, value="A thick line starts each booking")
    ws.column_dimensions[get_column_letter(n + 2)].width = 34
    ws.auto_filter.ref = f"A1:{get_column_letter(n)}{len(tbl) + 1}"


def _style_row_data(ws, tbl):
    """Green = captured, orange = duplicate, grey = not matched."""
    fills = {"Capt": PatternFill("solid", fgColor="E2F0D9"), "Dupl": PatternFill("solid", fgColor="FCE4D6"), "Not ": PatternFill("solid", fgColor="EDEDED")}
    head = PatternFill("solid", fgColor="1F2A44")
    for c in ws[1]:
        c.fill, c.font = head, Font(bold=True, color="FFFFFF")
    n = len(tbl.columns)
    col = list(tbl.columns).index("Result") + 1
    for i, res in enumerate(tbl["Result"], start=2):
        f = fills.get(str(res)[:4])
        if f is not None:
            for j in range(1, n + 1):
                ws.cell(row=i, column=j).fill = f
    ws.cell(row=1, column=n + 2, value="Green = captured").fill = fills["Capt"]
    ws.cell(row=2, column=n + 2, value="Orange = duplicate (not counted again)").fill = fills["Dupl"]
    ws.cell(row=3, column=n + 2, value="Grey = not matched").fill = fills["Not "]
    ws.column_dimensions[get_column_letter(n + 2)].width = 40
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n)}{len(tbl) + 1}"


def filter_dates(t, d1, d2, col="Date"):
    """Rows of t whose date column is within d1..d2."""
    if t is None:
        return None
    d1, d2 = pd.Timestamp(d1).normalize(), pd.Timestamp(d2).normalize()
    dd = t[col].dt.normalize()
    return t[(dd >= d1) & (dd <= d2)].reset_index(drop=True)


_norm = lambda s: re.sub(r"\s+", " ", str(s)).strip().upper()






# ------------------------------------------------------------------ outputs
def to_excel_bytes(sheets: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, table in sheets.items():
            table.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.sheets[name[:31]]
            ws.freeze_panes = "A2"
            for i, col in enumerate(table.columns, start=1):
                longest = max([len(str(col))] + ([table[col].astype(str).str.len().max()] if len(table) else []))
                ws.column_dimensions[get_column_letter(i)].width = min(longest + 2, 40)
                if "Date" in col:
                    fmt = "dd/mm/yyyy"
                elif any(k in col for k in ("Fee", "Charge", "Total")):
                    fmt = "#,##0.00_);(#,##0.00)"
                elif col in ("ECH Reference", "Reference No", "Mobile", "Final"):
                    fmt = "0"
                else:
                    continue
                for row in range(2, len(table) + 2):
                    ws.cell(row=row, column=i).number_format = fmt
    return buf.getvalue()


def dashboard_png(k: dict, hospital_name: str) -> bytes:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    NAVY, TEAL, GOLD, BLUE, LIGHT, SAGE, GREY = "#1F2A44", "#2A9D8F", "#B8901F", "#5B7DB1", "#D9DEE7", "#E4EFE2", "#6B7280"
    plt.rcParams["font.family"] = "serif"
    total, non_app, applicable = k["total"], k["non_app"], k["applicable"]
    cap, gap, pct = k["captured"], k["gap"], k["pct"]
    rd = k["report_date"]
    title = f"{rd:%d %B %Y}" if pd.notna(rd) else "Prescription capture"

    img = plt.figure(figsize=(11, 6.8), facecolor="white")
    img.text(0.5, 0.95, title, ha="center", va="center", fontsize=26, fontweight="bold", color=NAVY)
    img.text(0.5, 0.895, f"Prescription capture | {hospital_name}", ha="center", va="center", fontsize=13, color=GREY)

    cards = [("Total Channel", total, NAVY), ("Non-Applicable Channels", non_app, GOLD), ("Captured", cap, TEAL)]
    for (label, value, color), x0 in zip(cards, [0.03, 0.355, 0.68]):
        ax = img.add_axes([x0, 0.69, 0.29, 0.15])
        ax.set_facecolor(SAGE); ax.set_xticks([]); ax.set_yticks([])
        for s in ax.spines.values():
            s.set_visible(False)
        ax.text(0.5, 0.80, label, ha="center", va="center", fontsize=13, color=NAVY, transform=ax.transAxes)
        ax.text(0.5, 0.36, f"{value:,}", ha="center", va="center", fontsize=32, color=color, transform=ax.transAxes)

    ax_d = img.add_axes([0.03, 0.10, 0.34, 0.52])
    ax_d.pie([cap, max(gap, 0)] if (cap or gap > 0) else [1, 0], colors=[TEAL, LIGHT], startangle=90,
             counterclock=False, wedgeprops={"width": 0.25, "edgecolor": "white", "linewidth": 3})
    ax_d.text(0, 0.06, f"{pct:.0%}", ha="center", va="center", fontsize=40, fontweight="bold", color=NAVY)
    ax_d.text(0, -0.30, "captured", ha="center", va="center", fontsize=12, color=GREY)

    labels = ["Total Channel", "Non-Applicable", "Applicable", "Captured", "Not yet captured"]
    values = [total, non_app, applicable, cap, gap]
    ax_b = img.add_axes([0.53, 0.10, 0.43, 0.52])
    ax_b.barh(labels, values, color=[NAVY, GOLD, BLUE, TEAL, LIGHT], height=0.6)
    ax_b.invert_yaxis()
    top = max(max(values), 1)
    for i, v in enumerate(values):
        ax_b.text(v + top * 0.015, i, f"{v:,}", va="center", fontsize=12, color=NAVY)
    ax_b.set_xlim(0, top * 1.2)
    ax_b.xaxis.set_visible(False)
    for s in ax_b.spines.values():
        s.set_visible(False)
    ax_b.tick_params(axis="y", length=0, labelsize=12, labelcolor=NAVY)

    img.text(0.5, 0.03, f"Captured % = {cap:,} / {applicable:,} applicable channels (Total Channel - Non-Applicable)",
             ha="center", fontsize=10.5, color=GREY)
    buf = io.BytesIO()
    img.savefig(buf, format="png", dpi=200, facecolor="white")
    plt.close(img)
    return buf.getvalue()


# ================================================================== master Excel (one row per date)
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

MASTER_TAG = "PRESCRIPTION_MASTER"
MASTER_COLS = ["Date", "Channel Count", "Cancel Channel Count", "Refund Channel Count", "Actual Channel Count",
               "Captured Prescriptions", "Percentage", "Gap", "Gap %"]
_COUNT_COLS = ["Captured Prescriptions", "Channel Count", "Cancel Channel Count",
               "Refund Channel Count", "Actual Channel Count"]
_ALIASES = {"date": "Date", "captured prescriptions": "Captured Prescriptions", "channel count": "Channel Count",
            "cancel channel count": "Cancel Channel Count", "refund channel count": "Refund Channel Count",
            "actual channel count": "Actual Channel Count", "percentage": "Percentage", "precentage": "Percentage",
            "gap": "Gap", "gap %": "Gap %"}


def _derive(row: dict, keep_actual: bool = False) -> dict:
    """Actual Channel Count = Channel Count - Cancel - Refund;  Percentage = Captured Prescriptions / Actual Channel Count."""
    calc = row["Channel Count"] - row["Cancel Channel Count"] - row["Refund Channel Count"]
    if not (keep_actual and pd.notna(row.get("Actual Channel Count"))):
        row["Actual Channel Count"] = calc
    actual = row["Actual Channel Count"]
    row["Percentage"] = row["Captured Prescriptions"] / actual if actual and actual > 0 else 0.0     # Captured / Actual
    row["Gap"] = actual - row["Captured Prescriptions"]                                               # Actual - Captured
    row["Gap %"] = row["Gap"] / actual if actual and actual > 0 else 0.0                              # Gap / Actual
    return row


def range_summary(t: pd.DataFrame, key_col: str, count_label: str) -> pd.DataFrame:
    """Percentage-range table: how many specialities / doctors fall in each range, their Actual Channel Cases,
    the Captured Prescriptions of that range and Percentage = Captured Prescriptions / Actual Channel Cases."""
    rng = (t.groupby("Range").agg(**{count_label: (key_col, "count"),
                                     "Actual Channel Cases": ("Actual Count", "sum"),
                                     "Captured Prescriptions": ("Captured Channel Count", "sum")})
             .reindex(RANGE_ORDER, fill_value=0).reset_index().rename(columns={"Range": "Percentage Range"}))
    act, cap = rng["Actual Channel Cases"], rng["Captured Prescriptions"]
    rng["Percentage"] = cap / act.where(act > 0)
    tot_act, tot_cap = int(act.sum()), int(cap.sum())
    rng.loc[len(rng)] = ["Grand Total", int(rng[count_label].sum()), tot_act, tot_cap,
                         tot_cap / tot_act if tot_act > 0 else float("nan")]
    return rng


def day_result(clean_df: pd.DataFrame, captured: pd.DataFrame, report_date=None) -> dict:
    """One day's master row + that day's speciality-wise and doctor-wise capture tables."""
    ch = clean_df.groupby("Report Type")["Patient Name"].count()          # channels = Patient Name count
    cap_dates = captured["Date"].dropna().dt.normalize()
    tx_dates = clean_df.loc[clean_df["Report Type"] == "Transaction", "Appointment Date"].dropna().dt.normalize()
    if report_date is not None:
        date = pd.Timestamp(report_date).normalize()
    elif len(cap_dates):
        date = cap_dates.max()
    elif len(tx_dates):
        date = tx_dates.mode().iloc[0]
    else:
        raise ValueError("Could not work out the report date. Pick one in the 'Report date' box.")

    notes = []
    if cap_dates.nunique() > 1:
        notes.append(f"Note: the prescriptions file has {cap_dates.nunique()} different dates; they all go into the row dated {date:%d/%m/%Y}.")
    if tx_dates.nunique() > 1:
        notes.append(f"Note: the Transaction report has {tx_dates.nunique()} different appointment dates; they all go into the row dated {date:%d/%m/%Y}.")

    row = _derive({"Date": date,
                   "Captured Prescriptions": int(captured["Final"].notna().sum()),
                   "Channel Count": int(ch.get("Transaction", 0)),
                   "Cancel Channel Count": int(ch.get("Cancellation", 0)),
                   "Refund Channel Count": int(ch.get("Refund", 0))})
    spec, _ = speciality_capture(clean_df, captured)
    doctor, _ = doctor_capture(clean_df, captured)
    spec.insert(0, "Date", date)
    doctor.insert(0, "Date", date)
    return {"row": row, "spec": spec, "doctor": doctor, "notes": notes}


def _empty_master() -> dict:
    return {"log": pd.DataFrame(columns=MASTER_COLS), "spec": pd.DataFrame(), "doctor": pd.DataFrame(),
            "kpi": pd.DataFrame(), "docapp": pd.DataFrame()}


def _read_summary(xl: pd.ExcelFile) -> pd.DataFrame:
    """Reads the Summary table by HEADER NAMES (any column order; 'Precentage' typo accepted)."""
    sheet = "Summary" if "Summary" in xl.sheet_names else xl.sheet_names[0]
    raw = xl.parse(sheet, header=None)
    hdr, colmap = None, {}
    for i in range(min(25, len(raw))):
        m = {}
        for j, v in enumerate(raw.iloc[i]):
            key = _ALIASES.get(re.sub(r"\s+", " ", str(v)).strip().lower())
            if key and key not in m:
                m[key] = j
        if "Date" in m and "Captured Prescriptions" in m and "Channel Count" in m:
            hdr, colmap = i, m
            break
    if hdr is None:
        raise ValueError("Could not find the header row (Date, Captured Prescriptions, Channel Count, ...) in the Excel file.")
    body = pd.DataFrame({k: raw.iloc[hdr + 1:, j].reset_index(drop=True) for k, j in colmap.items()})
    body["Date"] = parse_date(body["Date"]).dt.normalize()
    body = body[body["Date"].notna()]
    for c in _COUNT_COLS:
        body[c] = pd.to_numeric(body[c], errors="coerce") if c in body.columns else float("nan")
    body = body.dropna(subset=["Captured Prescriptions", "Channel Count"])
    rows = []
    for r in body.to_dict("records"):
        r["Cancel Channel Count"] = 0 if pd.isna(r["Cancel Channel Count"]) else r["Cancel Channel Count"]
        r["Refund Channel Count"] = 0 if pd.isna(r["Refund Channel Count"]) else r["Refund Channel Count"]
        r = _derive(r, keep_actual=True)
        rows.append({c: (r["Date"] if c == "Date" else float(r[c]) if c in ("Percentage", "Gap %") else int(r[c])) for c in MASTER_COLS})
    return pd.DataFrame(rows, columns=MASTER_COLS)


def load_master(path: str) -> dict:
    """Reads the master Excel. Also understands a hand-made Summary sheet (e.g. your own workbook)."""
    out = _empty_master()
    if not path or not os.path.exists(path):
        return out
    xl = pd.ExcelFile(path)
    out["log"] = _read_summary(xl)
    for key, sheet in (("spec", "Speciality Wise"), ("doctor", "Doctor Wise")):
        if sheet in xl.sheet_names:
            t = xl.parse(sheet)
            if "Date" in t.columns and len(t):
                t["Date"] = pd.to_datetime(t["Date"], errors="coerce").dt.normalize()
                out[key] = t
    for key, sheet in (("kpi", "Daily KPI"), ("docapp", "Doctor Applicable")):          # dashboard data of saved days
        if sheet in xl.sheet_names:
            t = xl.parse(sheet)
            if "Date" in t.columns and len(t):
                t["Date"] = pd.to_datetime(t["Date"], errors="coerce").dt.normalize()
                out[key] = t.dropna(subset=["Date"]).reset_index(drop=True)
    return out


def upsert_day(master: dict, day: dict):
    """Adds the day, replacing any row with the same date. Returns (new master, 'added' or 'replaced')."""
    date = day["row"]["Date"]
    existed = bool((master["log"]["Date"] == date).any()) if len(master["log"]) else False

    def merge(old, new):
        if len(old) and "Date" in old.columns:
            old = old[old["Date"] != date]
        parts = [x for x in (old, new) if len(x)]
        return pd.concat(parts, ignore_index=True) if parts else new

    log = merge(master["log"], pd.DataFrame([day["row"]])[MASTER_COLS]).sort_values("Date").reset_index(drop=True)
    dash = day.get("dash")                         # no dashboard data for this day = drop any old data of the same date
    out = {"log": log, "spec": merge(master["spec"], day["spec"]), "doctor": merge(master["doctor"], day["doctor"]),
           "kpi": merge(master.get("kpi", pd.DataFrame()), pd.DataFrame([dash["kpi_row"]])[KPI_COLS] if dash else pd.DataFrame()),
           "docapp": merge(master.get("docapp", pd.DataFrame()), dash["doc_app"] if dash else pd.DataFrame())}
    for k in ("kpi", "docapp"):
        if len(out[k]):
            out[k] = out[k].sort_values("Date", kind="stable").reset_index(drop=True)
    for k in ("spec", "doctor"):
        if len(out[k]):
            out[k] = out[k].sort_values(["Date", "No"]).reset_index(drop=True)
    return out, ("replaced" if existed else "added")


def _is_ours(path: str) -> bool:
    try:
        wb = load_workbook(path, read_only=True)
        ok = wb.properties.title == MASTER_TAG
        wb.close()
        return ok
    except Exception:
        return False


def _ordinal(n: int) -> str:
    return f"{n}{'th' if 11 <= n % 100 <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def master_period(dates) -> str:
    d = pd.Series(dates).dropna()
    if d.empty:
        return ""
    a, b = d.min(), d.max()
    if a == b:
        return f"{_ordinal(a.day)} of {a:%B}"
    if (a.year, a.month) == (b.year, b.month):
        return f"{_ordinal(a.day)} to {_ordinal(b.day)} of {b:%B}"
    return f"{_ordinal(a.day)} of {a:%B} to {_ordinal(b.day)} of {b:%B}"


def save_master(path: str, master: dict) -> str:
    """Writes the master Excel (Summary in your layout + Speciality Wise + Doctor Wise) and returns the path used.
    A workbook that this tool did not create is never overwritten: a new '<name>_master.xlsx' is written next to it."""
    if os.path.exists(path) and not _is_ours(path):
        stem, ext = os.path.splitext(path)
        path = f"{stem}_master{ext or '.xlsx'}"
    log = master["log"]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        writer.book.properties.title = MASTER_TAG
        for name, tbl in (("Speciality Wise", master["spec"]), ("Doctor Wise", master["doctor"]),
                          ("Daily KPI", master.get("kpi", pd.DataFrame())), ("Doctor Applicable", master.get("docapp", pd.DataFrame()))):
            if not len(tbl):
                tbl = pd.DataFrame({"Date": []})
            tbl.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = "A2"
            for i, col in enumerate(tbl.columns, start=1):
                longest = max([len(str(col))] + ([tbl[col].astype(str).str.len().max()] if len(tbl) else []))
                ws.column_dimensions[get_column_letter(i)].width = min(longest + 2, 40)
                fmt = "dd/mm/yyyy" if col == "Date" else "0%" if col == "Percentage" else None
                if fmt:
                    for r in range(2, len(tbl) + 2):
                        ws.cell(row=r, column=i).number_format = fmt

        ws = writer.book.create_sheet("Summary", 0)
        _write_summary(ws, log)
    return path


# ================================================================== captured vs actual (decision view)
def capture_vs_actual(clean_df: pd.DataFrame, captured: pd.DataFrame, report_date=None):
    """Captured prescriptions compared with the ACTUAL channels (Transaction - Cancel - Refund) of each doctor and speciality.
    Percentage = Captured Prescriptions / Actual Channel Count.  Gap = Actual Channel Count - Captured Prescriptions
    (channels without a captured prescription). Rows are sorted by Gap, so the biggest opportunity is first.
    Returns (doctor table, speciality table, totals dict)."""
    if report_date is not None:
        rd = pd.Timestamp(report_date)
        clean_df = clean_df[rule_dates(clean_df) == rd.normalize()]      # bookings by appointment date, cancels by cancel date, refunds by refund date
        captured = captured[captured["Date"] == rd]
        if clean_df.empty:
            raise ValueError(f"No bookings, cancellations or refunds are dated {rd:%d/%m/%Y}.")
    names = {"Count of Patients": "Channel Count", "Cancel Appointment": "Cancel Channel Count",
             "Refund Appointment": "Refund Channel Count", "Actual Count": "Actual Channel Count",
             "Captured Channel Count": "Captured Prescriptions"}
    tail = ["Channel Count", "Cancel Channel Count", "Refund Channel Count", "Actual Channel Count",
            "Captured Prescriptions", "Percentage", "Gap", "Range"]

    def prep(t, ids):
        t = t.rename(columns=names).copy()
        t["Gap"] = t["Actual Channel Count"] - t["Captured Prescriptions"]
        t = t.sort_values(["Gap", "Actual Channel Count"], ascending=False).reset_index(drop=True)
        t.insert(0, "Rank", t.index + 1)
        return t[["Rank"] + ids + tail]

    doc, _ = doctor_capture(clean_df, captured)
    spec, _ = speciality_capture(clean_df, captured)
    doc = prep(doc, ["Doctor Code", "Doctor Name", "Specialization"])
    spec = prep(spec, ["Speciality"])
    act, cap = int(doc["Actual Channel Count"].sum()), int(doc["Captured Prescriptions"].sum())
    totals = {"actual": act, "captured": cap, "gap": act - cap, "pct": cap / act if act > 0 else float("nan")}
    return doc, spec, totals


# ================================================================== management dashboard (doctor-wise, applicable channels)
BAND_ORDER = ["0% - 29%", "30% - 49%", "50% - 74%", "75% - 100%", "Zero Captured"]


def _band(rate: float, captured: float) -> str:
    if captured <= 0:
        return "Zero Captured"
    return "0% - 29%" if rate < 0.30 else "30% - 49%" if rate < 0.50 else "50% - 74%" if rate < 0.75 else "75% - 100%"




def management_png(k: dict, doc: pd.DataFrame, hospital_name: str, left_out: int = 0, top_n: int = 20, min_appts: int = 5, period: str = None) -> bytes:
    """One-page management dashboard (doctor-wise prescription capture on applicable channels)."""
    import textwrap
    import matplotlib
    try:
        matplotlib.use("Agg")
    except Exception:
        pass
    import matplotlib.pyplot as plt
    from matplotlib.patches import Rectangle, FancyBboxPatch, Wedge

    NAVY, BLUE, RED, PINK = "#0F2F73", "#1E57C4", "#C62828", "#FDECEC"
    GREEN, LGREEN, TEAL, GREY, LIGHT, CARD, GOLD = "#2E7D32", "#E3F1DC", "#2A9D8F", "#6B7280", "#D9DEE7", "#EAF2FB", "#F5C518"
    W, ROW = 12.2, 0.158
    total, non_app, applicable, captured_n = k["total"], k["non_app"], k["applicable"], k["captured"]
    gap, pct, rd = k["gap"], k["pct"], k["report_date"]
    date_txt = period if period else (f"{rd:%d %B %Y}" if pd.notna(rd) else "")

    # ---------- numbers ----------
    n_doc = len(doc)
    band = doc.groupby("Band").agg(d=("Doctor Code", "count"), a=("Applicable Channels", "sum"), c=("Captured", "sum")).reindex(BAND_ORDER, fill_value=0)
    n_low, n_zero = int(band.loc["0% - 29%", "d"]), int(band.loc["Zero Captured", "d"])
    ch_conc = int(band.loc["0% - 29%", "a"] + band.loc["Zero Captured", "a"])
    doc_app, doc_cap = int(doc["Applicable Channels"].sum()), int(doc["Captured"].sum())
    doc_rate = doc_cap / doc_app if doc_app else 0.0
    concern = (n_low + n_zero) > 0

    low = doc[doc["Band"] == "0% - 29%"].sort_values(["Applicable Channels", "Captured"], ascending=[False, True]).head(top_n)
    zero = doc[doc["Band"] == "Zero Captured"].sort_values("Applicable Channels", ascending=False).head(top_n)
    bycap = doc[doc["Captured"] > 0].sort_values(["Captured", "Rate"], ascending=False).head(top_n)
    byrate = doc[(doc["Applicable Channels"] >= min_appts) & (doc["Captured"] > 0)].sort_values(["Rate", "Captured"], ascending=False).head(top_n)
    nm = lambda t: f"Top {len(t)}" if 0 < len(t) < top_n else f"Top {top_n}"

    # ---------- text wrapping measured in real inches (so long lines never run under a box) ----------
    _mf = plt.figure(figsize=(W, 1))
    _rend = _mf.canvas.get_renderer()

    def wrap_w(text, max_in, size, weight="normal"):
        out, cur = [], ""
        for word in text.split():
            trial = (cur + " " + word).strip()
            t = _mf.text(0, 0, trial, fontsize=size, fontweight=weight)
            wid = t.get_window_extent(_rend).width / _mf.dpi
            t.remove()
            if wid > max_in and cur:
                out.append(cur)
                cur = word
            else:
                cur = trial
        if cur:
            out.append(cur)
        return out

    if concern:
        rec = (f"Management Recommendation: Immediate corrective action is required for the {nm(low)} Lower-Capturing (0% - 29%) "
               f"and {nm(zero)} Zero-Capturing (0%) doctors, to improve prescription capture and sustain the overall "
               f"performance of {pct:.1%} on {date_txt}.")
    else:
        rec = f"Management Recommendation: Sustain the current prescription capture performance of {pct:.1%} on {date_txt}."
    REC_X, PILL_W = 0.45, 1.2
    rec_lines = wrap_w(rec, (W - 1.6) - REC_X - 0.3, 10.5, "bold")          # stops 0.3 in before the yellow box
    rec_h = max(0.85, 0.32 + 0.22 * len(rec_lines))

    # ---------- layout (inches from the top) ----------
    y_tab = 10.1
    y_end = y_tab + 0.22 + top_n * ROW + 0.24
    y_rec = y_end + 0.18
    H = y_rec + rec_h + 0.15
    plt.close(_mf)
    fig = plt.figure(figsize=(W, H), facecolor="white")
    ax = fig.add_axes([0, 0, 1, 1]); ax.set_xlim(0, W); ax.set_ylim(0, H); ax.axis("off")
    Y = lambda t: H - t

    def rect(x, y, w, h, fc, ec="none", lw=0, r=0.0, z=1):
        patch = (FancyBboxPatch((x, Y(y + h)), w, h, boxstyle=f"round,pad=0,rounding_size={r}", fc=fc, ec=ec, lw=lw, zorder=z)
                 if r else Rectangle((x, Y(y + h)), w, h, fc=fc, ec=ec, lw=lw, zorder=z))
        ax.add_patch(patch)

    def T(x, y, s, size=9, color="black", weight="normal", ha="left", va="center", z=5, **kw):
        ax.text(x, Y(y), s, fontsize=size, color=color, fontweight=weight, ha=ha, va=va, zorder=z, **kw)

    # ---------- header ----------
    T(0.2, 0.38, "NAWALOKA HOSPITALS PLC", 24, NAVY, "bold")
    T(0.2, 0.82, f"CPMS | Doctor-wise Prescription Capture | {date_txt}", 13, NAVY)
    T(W - 0.2, 0.5, "Better Care Through\nConnected Health", 10, BLUE, "bold", ha="right")
    rect(0.2, 1.05, W - 0.4, 0.38, NAVY, r=0.08)
    T(W / 2, 1.24, "Management Attention Required - Doctor-wise Prescription Capture" if concern else "Doctor-wise Prescription Capture",
      14, "white", "bold", ha="center")

    # ---------- concern box ----------
    cc = RED if concern else GREEN
    rect(0.2, 1.55, 2.7, 0.8, cc, r=0.06)
    T(1.55, 1.95, "MANAGEMENT\nCONCERN" if concern else "ON TRACK", 15, "white", "bold", ha="center")
    rect(2.95, 1.55, W - 3.15, 0.8, PINK if concern else LGREEN, r=0.06)
    if concern:
        msg = (f"{n_low + n_zero} of {n_doc} doctors ({(n_low + n_zero) / n_doc:.0%}) have lower capture (0% - 29%) or zero prescription "
               f"capture, covering {ch_conc:,} of {doc_app:,} applicable channels ({ch_conc / doc_app:.0%}). Immediate management attention "
               f"is required to improve capturing and increase utilization of hospital services.")
    else:
        msg = "No doctor is below 30% prescription capture. Sustain the current performance."
    T(3.1, 1.95, "\n".join(wrap_w(msg, W - 3.15 - 0.4, 9.6)), 9.6, "#222222")

    # ---------- overall performance ----------
    rect(0.2, 2.5, W - 0.4, 0.37, BLUE, r=0.08)
    T(W / 2, 2.685, f"Overall Prescription Capture Performance - {date_txt}", 14, "white", "bold", ha="center")
    gw, cw = 0.12, (W - 0.4 - 5 * 0.12) / 6
    cards = [("Total Channel Count", f"{total:,}", NAVY, CARD), ("Non-Applicable\n(do not collect)", f"{non_app:,}", "#B8901F", CARD),
             ("Applicable Channels\n(can collect)", f"{applicable:,}", BLUE, CARD), ("Captured\n(from applicable)", f"{captured_n:,}", TEAL, CARD),
             ("Overall Capture Rate\n(applicable channels)", None, NAVY, CARD), ("Not Collected\n(though collectible)", f"{gap:,}", RED, PINK)]
    for i, (lab, val, col, bg) in enumerate(cards):
        x = 0.2 + i * (cw + gw)
        rect(x, 3.0, cw, 1.25, bg, ec="#C9D6EA", lw=0.8, r=0.06)
        T(x + cw / 2, 3.28, lab, 9.5, NAVY, "bold", ha="center")
        if val is not None:
            T(x + cw / 2, 3.82, val, 24, col, "bold", ha="center")
        else:
            cx, cy = x + cw / 2, 3.83
            ax.add_patch(Wedge((cx, Y(cy)), 0.36, 0, 360, width=0.09, fc=LIGHT, zorder=3))
            ax.add_patch(Wedge((cx, Y(cy)), 0.36, 90 - 360 * min(pct, 1), 90, width=0.09, fc=TEAL, zorder=4))
            T(cx, cy, f"{pct:.1%}", 12.5, NAVY, "bold", ha="center")

    # ---------- band analysis ----------
    rect(0.2, 4.4, 5.9, 0.36, BLUE, r=0.06)
    T(3.15, 4.58, "Applicable Channels by Doctor Band (captured vs not captured)", 11, "white", "bold", ha="center")
    rect(6.2, 4.4, W - 6.4, 0.36, BLUE, r=0.06)
    T(6.2 + (W - 6.4) / 2, 4.58, "Doctor Capture Band Analysis (applicable channels)", 11, "white", "bold", ha="center")
    amax = max(float(band["a"].max()), 1.0)
    for i, b in enumerate(BAND_ORDER):
        yy = 5.13 + i * 0.40
        d_, a_, c_ = int(band.loc[b, "d"]), int(band.loc[b, "a"]), int(band.loc[b, "c"])
        T(0.3, yy + 0.2, f"{b}\n{d_} doctors", 8.6, NAVY, "bold")
        full = 2.6 * a_ / amax
        rect(1.75, yy + 0.07, max(full, 0.001), 0.26, LIGHT)
        if a_:
            rect(1.75, yy + 0.07, full * c_ / a_, 0.26, TEAL)
        T(1.75 + full + 0.08, yy + 0.2, f"{c_:,} of {a_:,}", 8.6, NAVY)
    cols = [6.3, 8.4, 9.65, 10.75, 11.85]
    rect(6.2, 4.78, W - 6.4, 0.35, GREEN)
    for x, s, ha in zip(cols, ["Category", "Doctors", "Applicable\nChannels", "Captured\nPrescriptions", "Capture\nRate"], ["left", "right", "right", "right", "right"]):
        T(x, 4.955, s, 8.2, "white", "bold", ha=ha)
    for i, b in enumerate(BAND_ORDER):
        yy = 5.13 + i * 0.40
        if i % 2 == 0:
            rect(6.2, yy, W - 6.4, 0.40, "#F3F7F0")
        d_, a_, c_ = int(band.loc[b, "d"]), int(band.loc[b, "a"]), int(band.loc[b, "c"])
        rate = f"{c_ / a_:.1%}" if a_ else "0.0%"
        for x, s, ha in zip(cols, [b, f"{d_:,}", f"{a_:,}", f"{c_:,}", rate], ["left", "right", "right", "right", "right"]):
            T(x, yy + 0.2, s, 9.2, NAVY, "bold" if x == cols[0] else "normal", ha=ha)
    rect(6.2, 7.13, W - 6.4, 0.40, GREEN)
    for x, s, ha in zip(cols[:4], ["Grand Total", f"{n_doc:,}", f"{doc_app:,}", f"{doc_cap:,}"], ["left", "right", "right", "right"]):
        T(x, 7.33, s, 10, "white", "bold", ha=ha)
    rect(11.0, 7.17, 0.9, 0.32, GOLD, r=0.05)
    T(11.85, 7.33, f"{doc_rate:.1%}", 10, NAVY, "bold", ha="right")
    note = "Bands use applicable (can-collect) channels and the prescriptions captured from them."
    cna = int(k.get("captured_in_non_app", 0))
    if cna:
        note += f"  ALERT: {cna:,} prescription(s) were captured from Do-Not-Collect specialities or doctors and are not counted above."
    T(0.2, 7.68, "\n".join(textwrap.wrap(note, 170)), 8.2 if cna else 7.6, RED if cna else GREY, "bold" if cna else "normal")

    # ---------- doctor KPI summary ----------
    rect(0.2, 7.95, 5.0, 0.34, BLUE, r=0.06)
    T(0.35, 8.12, f"Doctor-wise KPI Summary - {date_txt}", 10.5, "white", "bold")
    kp = [("Doctor Records", f"{n_doc:,}", NAVY, CARD), ("Applicable Channels", f"{doc_app:,}", BLUE, CARD),
          ("Captured\nPrescriptions", f"{doc_cap:,}", TEAL, CARD), ("Overall Capture Rate", f"{doc_rate:.1%}", GREEN, LGREEN),
          ("Lower-Capture Doctors\n(0% - 29%)", f"{n_low:,}", RED, PINK), ("Zero-Captured Doctors\n(0%)", f"{n_zero:,}", RED, PINK)]
    for i, (lab, val, col, bg) in enumerate(kp):
        x = 0.2 + i * (cw + gw)
        rect(x, 8.38, cw, 0.9, bg, ec="#C9D6EA", lw=0.8, r=0.06)
        T(x + cw / 2, 8.62, lab, 8.6, NAVY, "bold", ha="center")
        T(x + cw / 2, 9.05, val, 20, col, "bold", ha="center")

    # ---------- four doctor tables ----------
    tw = (W - 0.4 - 3 * 0.12) / 4
    cwid = [0.2, 0.48, 1.06, 0.36, 0.3, 0.46]
    cwid = [c * tw / sum(cwid) for c in cwid]
    specs = [(f"{nm(low)} Lower-Capturing Doctors", "(0% - 29% capture rate)", RED, low),
             (f"{nm(zero)} Zero-Capturing Doctors", "(0% capture rate)", RED, zero),
             (f"{nm(bycap)} Capturing Doctors", "(by no. of captured prescriptions)", GREEN, bycap),
             (f"{nm(byrate)} Capturing Doctors", f"(by capture rate %, min {min_appts} channels)", BLUE, byrate)]
    for i, (title, sub, col, t) in enumerate(specs):
        x0 = 0.2 + i * (tw + 0.12)
        rect(x0, 9.4, tw, 0.62, col, r=0.06)
        T(x0 + tw / 2, 9.58, title, 9.2, "white", "bold", ha="center")
        T(x0 + tw / 2, 9.84, sub, 7.6, "white", ha="center")
        rect(x0, y_tab, tw, 0.22, "#E8ECF3")
        xs = [x0 + sum(cwid[:j]) for j in range(6)]
        for j, (h, ha) in enumerate(zip(["#", "Code", "Doctor Name", "Appts", "Capt.", "Rate"], ["left", "left", "left", "right", "right", "right"])):
            T(xs[j] + (cwid[j] - 0.03 if ha == "right" else 0.03), y_tab + 0.11, h, 6.6, NAVY, "bold", ha=ha)
        for r_, (_, row) in enumerate(t.iterrows()):
            yy = y_tab + 0.22 + r_ * ROW
            if r_ % 2 == 1:
                rect(x0, yy, tw, ROW, "#F6F8FB")
            vals = [str(r_ + 1), str(row["Doctor Code"])[:7], str(row["Doctor Name"])[:23], f"{int(row['Applicable Channels']):,}",
                    f"{int(row['Captured']):,}", f"{row['Rate']:.1%}"]
            for j, (v, ha) in enumerate(zip(vals, ["left", "left", "left", "right", "right", "right"])):
                T(xs[j] + (cwid[j] - 0.03 if ha == "right" else 0.03), yy + ROW / 2, v, 5.9, "#222222", ha=ha)
        if len(t) == 0:
            T(x0 + tw / 2, y_tab + 0.5, "No doctors in this group", 7.5, GREY, ha="center")
        ty = y_tab + 0.22 + top_n * ROW
        rect(x0, ty, tw, 0.24, col)
        a_, c_ = int(t["Applicable Channels"].sum()), int(t["Captured"].sum())
        T(x0 + 0.05, ty + 0.12, f"Total ({nm(t)})", 6.8, "white", "bold")
        T(xs[3] + cwid[3] - 0.03, ty + 0.12, f"{a_:,}", 6.8, "white", "bold", ha="right")
        T(xs[4] + cwid[4] - 0.03, ty + 0.12, f"{c_:,}", 6.8, "white", "bold", ha="right")
        T(xs[5] + cwid[5] - 0.03, ty + 0.12, f"{c_ / a_:.1%}" if a_ else "-", 6.8, "white", "bold", ha="right")

    # ---------- recommendation ----------
    rect(0.2, y_rec, W - 0.4, rec_h, NAVY, r=0.08)
    T(REC_X, y_rec + rec_h / 2, "\n".join(rec_lines), 10.5, "white", "bold")
    rect(W - 1.6, y_rec + rec_h / 2 - 0.2, PILL_W, 0.4, GOLD, r=0.06)
    T(W - 1.0, y_rec + rec_h / 2, f"{pct:.1%}", 14, NAVY, "bold", ha="center")

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=160, facecolor="white")
    plt.close(fig)
    return buf.getvalue()


# ================================================================== summary sheet, one-file "all reports" workbook
def _write_summary(ws, log: pd.DataFrame):
    """Summary sheet in the master layout: Date | Channel | Cancel | Refund | Actual | Captured | Percentage | Gap | Gap %."""
    serif = "Times New Roman"
    blue, peach, green = (PatternFill("solid", fgColor=c) for c in ("DCE6F1", "FCD5B4", "E2EFDA"))
    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for r, text in enumerate(["Nawaloka Hospitals PLC", "Prescription Analysis", master_period(log["Date"])], start=1):
        ws.cell(row=r, column=1, value=text).font = Font(name=serif, bold=True, size=11)
    peach_cols, green_cols = {"Actual Channel Count", "Captured Prescriptions", "Percentage"}, {"Gap", "Gap %"}
    hdr_row = 5
    for c, name in enumerate(MASTER_COLS, start=1):
        cell = ws.cell(row=hdr_row, column=c, value=name)
        cell.font = Font(name=serif, bold=True, color="FF0000" if name in green_cols else "000000")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = box
        cell.fill = peach if name in peach_cols else green if name in green_cols else blue
    ws.row_dimensions[hdr_row].height = 45
    for i, rec in enumerate(log[MASTER_COLS].to_dict("records"), start=hdr_row + 1):
        for c, name in enumerate(MASTER_COLS, start=1):
            v = rec[name]
            v = v.to_pydatetime() if name == "Date" else float(v) if name in ("Percentage", "Gap %") else int(v)
            cell = ws.cell(row=i, column=c, value=v)
            cell.font = Font(name=serif)
            cell.border = box
            cell.number_format = "d/mm/yyyy" if name == "Date" else "0%" if name in ("Percentage", "Gap %") else "#,##0"
            if name in ("Captured Prescriptions", "Actual Channel Count"):
                cell.fill = peach
    for c, width in enumerate([13, 14, 15, 15, 15, 16, 13, 11, 11], start=1):
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=2)


def summary_excel_bytes(master: dict) -> bytes:
    """Prescription capture summary built from the master: one row per date, all dates, in the master layout."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    _write_summary(ws, master["log"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def all_reports_bytes(sheets: dict) -> bytes:
    """One Excel file; every report is a sheet. A sheet may hold several tables side by side (a list of DataFrames)."""
    buf = io.BytesIO()
    pct_cols = {"Percentage", "Gap %", "Rate", "Capture Rate"}
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, blocks in sheets.items():
            blocks = [b for b in (blocks if isinstance(blocks, list) else [blocks]) if b is not None]
            if not blocks:
                continue
            sname, col0 = name[:31], 0
            for tbl in blocks:
                tbl.to_excel(writer, sheet_name=sname, index=False, startcol=col0)
                ws = writer.sheets[sname]
                if sname == "Duplicate Check" and len(tbl):
                    _style_duplicate_check(ws, tbl)
                if sname == "Prescription Row Data" and len(tbl):
                    _style_row_data(ws, tbl)
                for j, col in enumerate(tbl.columns):
                    letter = get_column_letter(col0 + j + 1)
                    longest = max([len(str(col))] + ([tbl[col].astype(str).str.len().max()] if len(tbl) else []))
                    ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, min(longest + 2, 40))
                    c = str(col)
                    fmt = ("dd/mm/yyyy" if "Date" in c else "0%" if c in pct_cols
                           else "#,##0.00_);(#,##0.00)" if (any(k in c for k in ("Fee", "Charge")) or c == "Total")
                           else "0" if c in ("ECH Reference", "Reference No", "Mobile", "Final") else None)
                    if fmt:
                        for r in range(2, len(tbl) + 2):
                            ws.cell(row=r, column=col0 + j + 1).number_format = fmt
                col0 += len(tbl.columns) + 1
            writer.sheets[sname].freeze_panes = "A2"
    return buf.getvalue()


def everything_bytes(run_sheets=None, master=None) -> bytes:
    """ONE Excel file with everything that can be downloaded:
       1) Capture Summary: one row per date, all dates of the master (the old 'capture summary' file),
       2) every report of the current run (the old 'all reports' file),
       3) the master sheets of all saved dates, named 'Master - ...' (Speciality Wise, Doctor Wise, Daily KPI, Doctor Applicable)."""
    from openpyxl import Workbook, load_workbook
    sheets = dict(run_sheets or {})
    has_master = master is not None and len(master["log"]) > 0
    if master is not None:
        for nm, key in (("Master - Speciality Wise", "spec"), ("Master - Doctor Wise", "doctor"),
                        ("Master - Daily KPI", "kpi"), ("Master - Doctor Applicable", "docapp")):
            t = master.get(key)
            if t is not None and len(t):
                sheets[nm] = t
    if not sheets and not has_master:
        raise ValueError("Nothing to download yet: press Run, or add a day to the master.")
    wb = load_workbook(io.BytesIO(all_reports_bytes(sheets))) if sheets else Workbook()
    if has_master:
        _write_summary(wb.create_sheet("Capture Summary", 0), master["log"])
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb["Sheet"]
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_day_sheets(raw, clean_df, captured=None, unmatched=None, sens=None, days=None, duplicates=None, csv_rows=None, row_data=None) -> dict:
    """Every report of the processed day as one sheet, for all_reports_bytes (the same tables as on the page, all dates of the files)."""
    S = {}
    dcn = doctor_counts(clean_df)
    S["Doctor Counts"] = pd.DataFrame({"Measure": ["Doctors in the Total (all rows) sheet (unique Doctor Codes)", "Active booking doctors (at least one booking)"],
                                       "Count": [dcn["all"], dcn["active"]]})
    if days:
        S["Day-wise Summary"] = pd.DataFrame([d["row"] for d in days])[MASTER_COLS]
    if sens:
        S["Summary"] = sens["summary"]
        S["Do Not Collect List"] = sens["na_detail"]
        S["Unmatched List Entries"] = sens["unmatched_spec"]
        S["Doctor Applicable"] = sens["doc_app"]
    by_date, doc, spec = transaction_tables(raw["Transaction"], None)
    S["Txn By Date"], S["Txn Doctor Wise"], S["Txn Specialization Wise"] = by_date, doc, spec
    for key, col, lab, short in (("Cancellation", "Cancel Date", "Cancelled", "Cancel"), ("Refund", "Refund Date", "Refunded", "Refund")):
        bd, dc, sp = count_report(raw[key], col, lab, None)
        S[f"{short} By Date"], S[f"{short} Doctor Wise"], S[f"{short} Specialization"] = bd, dc, sp
    if captured is not None:
        d_c, s_c, _ = capture_vs_actual(clean_df, captured, None)
        S["Captured vs Actual Doctor"], S["Captured vs Actual Spec"] = d_c, s_c
        t, rng = speciality_capture(clean_df, captured)
        S["Speciality Capture"] = [t, rng]
        t2, rng2 = doctor_capture(clean_df, captured)
        S["Doctor Capture"] = [t2, rng2]
        S["CPMS Captured"], S["CPMS Not Matched"] = captured, unmatched
        if duplicates is not None:
            summ = duplicate_summary(captured, duplicates, unmatched, csv_rows)
            S["How It Works"] = how_it_works_table(summ)
            S["Prescription Count Check"] = summ
            if row_data is not None:
                S["Prescription Row Data"] = row_data
            S["Prescription Duplicates"] = duplicates
            S["Duplicate Check"] = duplicate_check_table(captured, duplicates, raw["Transaction"])
    S["Total (all rows)"] = clean_df
    for t in TYPES:
        S[f"{t} data"] = raw[t]
    return S


# ================================================================== saved days (reopen a past day) and dated file names
KPI_COLS = ["Date", "Hospital", "Total Channel", "Cancelled", "Refunded", "Non-Applicable", "Applicable",
            "Captured Prescriptions", "Captured In Non-Applicable", "Left Out Of Doctor Table"]
DOC_COLS = ["Doctor Code", "Doctor Name", "Applicable Channels", "Captured", "Rate", "Band"]


def attach_dash(day: dict, k: dict, doc_app: pd.DataFrame, left_out: int, hospital_name: str) -> dict:
    """Keeps what the management dashboard needs next to the day, so the master can save it and the dashboard can be redrawn later."""
    date = day["row"]["Date"]
    kpi = {"Date": date, "Hospital": hospital_name, "Total Channel": int(k["total"]), "Cancelled": int(k["cancelled"]),
           "Refunded": int(k["refunded"]), "Non-Applicable": int(k["non_app"]), "Applicable": int(k["applicable"]),
           "Captured Prescriptions": int(k["captured"]), "Captured In Non-Applicable": int(k["captured_in_non_app"]),
           "Left Out Of Doctor Table": int(left_out)}
    doc = doc_app[DOC_COLS].copy()
    doc.insert(0, "Date", date)
    day["dash"] = {"kpi_row": kpi, "doc_app": doc}
    return day


def saved_day(master: dict, date) -> dict:
    """Everything the master holds for one date: its row and, if it was saved, the dashboard inputs."""
    d = pd.Timestamp(date).normalize()
    log = master["log"]
    out = {"row": log[log["Date"] == d].reset_index(drop=True) if len(log) else log, "dashboard": None}
    kpi, docs = master.get("kpi", pd.DataFrame()), master.get("docapp", pd.DataFrame())
    if len(kpi) and "Date" in kpi.columns:
        kr = kpi[kpi["Date"] == d]
        if len(kr):
            r = kr.iloc[0]
            applicable, captured_n = int(r["Applicable"]), int(r["Captured Prescriptions"])
            k = dict(total=int(r["Total Channel"]), cancelled=int(r["Cancelled"]), refunded=int(r["Refunded"]),
                     non_app=int(r["Non-Applicable"]), applicable=applicable, captured=captured_n,
                     gap=applicable - captured_n, pct=captured_n / applicable if applicable else 0.0,
                     report_date=d, captured_in_non_app=int(r["Captured In Non-Applicable"]))
            dr = docs[docs["Date"] == d].drop(columns="Date").reset_index(drop=True) if len(docs) and "Date" in docs.columns else pd.DataFrame()
            if not len(dr):
                dr = pd.DataFrame(columns=DOC_COLS)
            out["dashboard"] = {"k": k, "doc": dr, "left_out": int(r["Left Out Of Doctor Table"]), "hospital": str(r["Hospital"])}
    return out


def dated_name(stem: str, ext: str, d1, d2=None) -> str:
    """'Prescription_Capture_Dashboard' + date -> 'Prescription_Capture_Dashboard_2026-11-17.png'
    (two different dates -> '..._2026-11-15_to_2026-11-17'). An old date at the end of the name is replaced."""
    stem = re.sub(r"(_\d{4}-\d{2}-\d{2})+(_to_\d{4}-\d{2}-\d{2})?$", "", stem)
    ext = ext.lstrip(".")
    if d1 is None or pd.isna(d1):
        return f"{stem}.{ext}"
    ds = f"{pd.Timestamp(d1):%Y-%m-%d}"
    if d2 is not None and not pd.isna(d2) and pd.Timestamp(d2).normalize() != pd.Timestamp(d1).normalize():
        ds += f"_to_{pd.Timestamp(d2):%Y-%m-%d}"
    return f"{stem}_{ds}.{ext}"


# ================================================================== any period: several dates in one upload
def period_label(d1, d2=None) -> str:
    """'15 November 2026', '01 to 15 November 2026', '28 October to 03 November 2026' ..."""
    d1 = pd.Timestamp(d1)
    if d2 is None or pd.isna(d2) or pd.Timestamp(d2).normalize() == d1.normalize():
        return f"{d1:%d %B %Y}"
    d2 = pd.Timestamp(d2)
    if (d1.year, d1.month) == (d2.year, d2.month):
        return f"{d1:%d} to {d2:%d %B %Y}"
    if d1.year == d2.year:
        return f"{d1:%d %B} to {d2:%d %B %Y}"
    return f"{d1:%d %B %Y} to {d2:%d %B %Y}"


def filter_period(raw, captured, unmatched, d1, d2):
    """Keep the bookings whose appointment date, the cancellations whose cancel date and the refunds whose refund date are in d1..d2,
    and the prescriptions whose own date is in d1..d2.
    (The prescriptions were matched against the whole Transaction file first, so no match is lost by this filter.)"""
    d1, d2 = pd.Timestamp(d1).normalize(), pd.Timestamp(d2).normalize()

    def rows(t, col):
        if t is None:
            return None
        dd = t[col].dt.normalize()
        return t[(dd >= d1) & (dd <= d2)].reset_index(drop=True)
    own = {"Transaction": "Appointment Date", "Cancellation": "Cancel Date", "Refund": "Refund Date"}     # the date each report counts by
    return {k: rows(v, own[k]) for k, v in raw.items()}, rows(captured, "Date"), rows(unmatched, "Date")


def date_check(clean_df: pd.DataFrame, captured) -> list:
    """Warnings for a multi-day upload when the prescription dates and the appointment dates do not line up."""
    tx = clean_df.loc[clean_df["Report Type"] == "Transaction", "Appointment Date"].dropna().dt.normalize()
    if tx.nunique() < 2 or captured is None:
        return []
    fmt = lambda xs: ", ".join(pd.Timestamp(x).strftime("%d/%m") for x in xs[:8]) + (" ..." if len(xs) > 8 else "")
    rx = captured["Date"].dropna().dt.normalize()
    out = []
    no_rx = sorted(set(tx.unique()) - set(rx.unique()))
    no_ch = sorted(set(rx.unique()) - set(tx.unique()))
    if no_rx:
        out.append(f"Dates with channels but no captured prescriptions: {fmt(no_rx)}")
    if no_ch:
        out.append(f"Prescription dates with no channels (these are not in any day): {fmt(no_ch)}")
    n_nodate = int(captured["Date"].isna().sum())
    if n_nodate:
        out.append(f"{n_nodate} captured prescription(s) have no date and are not in any day.")
    return out


def build_days(clean_df, captured, sens_dict=None, sensitive=(), hospital_name="", override_date=None) -> list:
    """The days for the master: one dict per date. A booking belongs to its appointment date, a cancellation to its cancel date, a refund to its refund date, a prescription to its own date.
    Files with a single date (or a report date picked by hand) give one day, exactly as before."""
    rd_all = rule_dates(clean_df)                          # bookings by appointment date, cancellations by cancel date, refunds by refund date
    dates = list(day_dates(clean_df))
    if len(dates) <= 1:
        parts = [(clean_df, captured, override_date)]
    else:
        pdt = captured["Date"].dt.normalize()
        parts = [(clean_df[rd_all == d], captured[pdt == d], pd.Timestamp(d)) for d in dates]
    days = []
    for c_d, p_d, d in parts:
        day = day_result(c_d, p_d, d)
        if sens_dict is not None:
            k, _, _, _ = capture_summary(c_d, p_d, sens_dict, list(sensitive), hospital_name)
            doc_app, left_out = doctor_applicable(c_d, p_d, sens_dict, list(sensitive))
            k["report_date"] = day["row"]["Date"]
            attach_dash(day, k, doc_app, left_out, hospital_name)
        days.append(day)
    return days


def saved_range(master: dict, d1, d2) -> dict:
    """Dashboard inputs for any period of saved days: the saved daily figures are added up and the doctors re-banded."""
    d1, d2 = pd.Timestamp(d1).normalize(), pd.Timestamp(d2).normalize()
    kpi, docs = master.get("kpi", pd.DataFrame()), master.get("docapp", pd.DataFrame())
    if not len(kpi) or "Date" not in kpi.columns:
        return None
    kr = kpi[(kpi["Date"] >= d1) & (kpi["Date"] <= d2)]
    if kr.empty:
        return None
    s = lambda c: int(kr[c].sum())
    applicable, captured_n = s("Applicable"), s("Captured Prescriptions")
    k = dict(total=s("Total Channel"), cancelled=s("Cancelled"), refunded=s("Refunded"), non_app=s("Non-Applicable"),
             applicable=applicable, captured=captured_n, gap=applicable - captured_n,
             pct=captured_n / applicable if applicable else 0.0, report_date=d2, captured_in_non_app=s("Captured In Non-Applicable"))
    dr = docs[(docs["Date"] >= d1) & (docs["Date"] <= d2)] if len(docs) and "Date" in docs.columns else pd.DataFrame()
    if len(dr):
        agg = (dr.groupby("Doctor Code").agg(**{"Doctor Name": ("Doctor Name", "first"), "Applicable Channels": ("Applicable Channels", "sum"),
                                                 "Captured": ("Captured", "sum")}).reset_index())
        agg = agg[agg["Applicable Channels"] > 0].copy()
        agg["Rate"] = agg["Captured"] / agg["Applicable Channels"]
        agg["Band"] = [_band(r, c) for r, c in zip(agg["Rate"], agg["Captured"])]
        agg = agg.sort_values(["Applicable Channels", "Captured"], ascending=False, kind="stable").reset_index(drop=True)
    else:
        agg = pd.DataFrame(columns=DOC_COLS)
    return {"k": k, "doc": agg[DOC_COLS], "left_out": s("Left Out Of Doctor Table"), "hospital": str(kr["Hospital"].iloc[0]), "days": len(kr)}


def saved_day_sheets(master: dict, d1, d2=None) -> dict:
    """The saved tables of one date or a period as sheets (no patient-level data is kept in the master)."""
    d1 = pd.Timestamp(d1).normalize()
    d2 = d1 if d2 is None else pd.Timestamp(d2).normalize()
    one = d1 == d2
    log = master["log"]
    S = {"Summary": log[(log["Date"] >= d1) & (log["Date"] <= d2)][MASTER_COLS]}
    for sheet, key, keep_date in (("Daily KPI", "kpi", True), ("Doctor Applicable", "docapp", False),
                                  ("Speciality Capture", "spec", False), ("Doctor Capture", "doctor", False)):
        t = master.get(key, pd.DataFrame())
        if len(t) and "Date" in t.columns:
            t = t[(t["Date"] >= d1) & (t["Date"] <= d2)]
            if len(t):
                S[sheet] = (t if (keep_date or not one) else t.drop(columns="Date")).reset_index(drop=True)
    return S


# ================================================================== doctor total = unique Doctor Codes
def count_doctors(df: pd.DataFrame) -> int:
    """Number of unique Doctor Codes. A code with several specialities (or names) counts once; a blank code is not a doctor."""
    c = _norm_spec(df["Doctor Code"])
    return int(c[c != "(blank)"].nunique())


def doctor_counts(clean_df: pd.DataFrame) -> dict:
    """all    = unique Doctor Codes in the Total (all rows) sheet (Transaction + Cancellation + Refund rows).
    active = the doctors among them with at least one booking (a Transaction row)."""
    return {"all": count_doctors(clean_df), "active": count_doctors(clean_df[clean_df["Report Type"] == "Transaction"])}



# ================================================================== do-not-collect list (sensitivity workbook)
class SensDict(dict):
    """{name key: status}. .entries keeps the list as written in the workbook (used for the 'Do Not Collect' list)."""
    entries = None


def _key(s) -> str:
    """Names are compared ignoring spacing, upper/lower case and punctuation."""
    return "" if pd.isna(s) else re.sub(r"[^A-Z0-9]", "", str(s).upper())


def sens_entries(sens_bytes: bytes) -> pd.DataFrame:
    """The workbook lists ONLY the specialities and doctors whose prescriptions must NOT be collected
    (columns: No. | Speciality or Doctor | Proposed collection status). Everything not listed can be collected."""
    xl = pd.ExcelFile(io.BytesIO(sens_bytes))
    sheet = "Speciality Classification" if "Speciality Classification" in xl.sheet_names else xl.sheet_names[0]
    t = xl.parse(sheet)
    low = {str(c).strip().lower(): c for c in t.columns}
    name_c = next((low[h] for h in ("speciality or doctor", "speciality (as provided)", "specialty or doctor") if h in low), None)
    stat_c = next((low[h] for h in ("proposed collection status", "sensitivity category", "collection status") if h in low), None)
    if name_c is None or stat_c is None:
        raise ValueError("The sensitivity workbook needs the columns 'Speciality or Doctor' and 'Proposed collection status'.")
    no_c = low.get("no.")
    out = pd.DataFrame({"No.": t[no_c] if no_c is not None else range(1, len(t) + 1),
                        "Entry": t[name_c].astype("string").str.replace(r"\s+", " ", regex=True).str.strip(),
                        "Status": t[stat_c].astype("string").str.strip()})
    out["Key"] = out["Entry"].map(_key)
    return out[(out["Key"] != "") & out["Status"].notna()].reset_index(drop=True)


def load_sensitivity(sens_bytes: bytes) -> dict:
    e = sens_entries(sens_bytes)
    d = SensDict(zip(e["Key"], e["Status"]))
    d.entries = e
    return d


def default_non_applicable(sens_dict) -> list:
    """New workbook: every status that says 'do not collect' / 'prohibited'. Old workbook: 'High sensitivity'."""
    statuses = sorted(set(sens_dict.values()))
    dn = [s for s in statuses if "do not collect" in s.lower() or "prohibit" in s.lower()]
    return dn or [s for s in statuses if s == "High sensitivity"] or statuses


def non_applicable_mask(df: pd.DataFrame, sens_dict: dict, sensitive) -> pd.Series:
    """A channel is Non-Applicable (do not collect) when its speciality OR its doctor name is in the list with a selected status."""
    chosen = set(sensitive)
    hit = {k for k, v in sens_dict.items() if v in chosen}
    return (df["Specialization"].map(_key).isin(hit) | df["Doctor Name"].map(_key).isin(hit)).fillna(False).astype(bool)


def _do_not_collect_list(all_rows, tx_rows, cap, sens_dict, sensitive):
    """The list from the workbook with what was found in the data, and the entries that matched nothing (with close names)."""
    import difflib
    ent = getattr(sens_dict, "entries", None)
    if ent is None:
        return pd.DataFrame(), pd.DataFrame()
    ent = ent[ent["Status"].isin(list(sensitive))]
    tks, tkd = tx_rows["Specialization"].map(_key), tx_rows["Doctor Name"].map(_key)
    cks, ckd = cap["Specialization"].map(_key), cap["Doctor Name"].map(_key)
    names = (pd.concat([all_rows["Specialization"], all_rows["Doctor Name"]]).dropna()
               .map(lambda s: re.sub(r"\s+", " ", str(s)).strip().upper()).drop_duplicates().tolist())
    rows, unmatched = [], []
    for _, e in ent.iterrows():
        key = e["Key"]
        m_s, m_d = tks == key, tkd == key
        n_s, n_d = int(m_s.sum()), int(m_d.sum())
        channels = int(tx_rows.loc[m_s | m_d, "Patient Name"].count())
        cap_n = int(((cks == key) | (ckd == key)).sum())
        kind = ("Doctor" if n_d and not n_s else "Speciality" if n_s and not n_d else "Speciality and doctor" if (n_s and n_d)
                else ("Doctor" if re.match(r"^(DR|PROF|MR|MRS|MS)\b", str(e["Entry"]).upper()) else "Speciality"))
        rows.append({"No.": e["No."], "Speciality or Doctor": e["Entry"], "Type": kind, "Status": e["Status"],
                     "Channels (Transaction)": channels, "Captured Though Do-Not-Collect": cap_n})
        if channels == 0 and cap_n == 0:
            near = difflib.get_close_matches(str(e["Entry"]).upper(), names, n=2, cutoff=0.8)
            near += [n for n in names if len(key) >= 8 and n not in near and _key(n).startswith(key[:10])][:2]
            unmatched.append({"No.": e["No."], "Speciality or Doctor": e["Entry"], "Type (guess)": kind, "Status": e["Status"],
                              "Closest names in the data": " | ".join(near[:3]) if near else "(none close)"})
    return pd.DataFrame(rows), pd.DataFrame(unmatched, columns=["No.", "Speciality or Doctor", "Type (guess)", "Status", "Closest names in the data"])


def capture_summary(clean_df, captured, sens_dict, sensitive, hospital_name):
    """Channels that can be collected (Applicable) vs must not be collected (Non-Applicable = listed in the workbook).
    Capture rate = prescriptions captured from applicable channels / applicable channels."""
    sensitive = list(sensitive)
    df = clean_df.copy()
    df["NA"] = non_applicable_mask(df, sens_dict, sensitive)
    tx_rows = df[df["Report Type"] == "Transaction"]
    cap = captured[captured["Final"].notna()].copy()
    cap["NA"] = non_applicable_mask(cap, sens_dict, sensitive)

    total = int(tx_rows["Patient Name"].count())                              # channels = Patient Name count
    non_app = int(tx_rows.loc[tx_rows["NA"], "Patient Name"].count())
    cancelled = int(df.loc[df["Report Type"] == "Cancellation", "Patient Name"].count())
    refunded = int(df.loc[df["Report Type"] == "Refund", "Patient Name"].count())
    applicable = total - non_app
    captured_all, cap_na = int(len(cap)), int(cap["NA"].sum())
    captured_n = captured_all - cap_na                                       # captured from channels that can be collected
    gap = applicable - captured_n                                            # collectible channels where nothing was collected
    pct = captured_n / applicable if applicable else 0
    report_date = captured["Date"].dropna().max()

    summary = pd.DataFrame([{
        "Hospital": hospital_name, "Date": report_date,
        "Transaction Channels": total,
        "Non-Applicable Channels (do not collect)": non_app,
        "Applicable Channels (can collect)": applicable,
        "Captured From Applicable": captured_n,
        "Percentage (%)": round(pct * 100, 1),
        "Not Collected Though Collectible": gap,
        "Gap (%)": round(gap / applicable * 100, 1) if applicable else 0,
        "Captured Though Do-Not-Collect": cap_na,
        "Cancelled Channels (info)": cancelled, "Refunded Channels (info)": refunded,
    }])
    na_detail, unmatched = _do_not_collect_list(df, tx_rows, cap, sens_dict, sensitive)
    k = dict(total=total, non_app=non_app, applicable=applicable, captured=captured_n, captured_all=captured_all,
             cancelled=cancelled, refunded=refunded, gap=gap, pct=pct, report_date=report_date, captured_in_non_app=cap_na)
    return k, summary, na_detail, unmatched


def doctor_applicable(clean_df: pd.DataFrame, captured: pd.DataFrame, sens_dict: dict, sensitive: list):
    """Per doctor: Applicable Channels (Transaction channels that can be collected - the same rule as capture_summary)
    and Captured (prescriptions captured from them). Rate = Captured / Applicable Channels.
    Returns (table, prescriptions captured from Do-Not-Collect channels, which are left out of the table)."""
    tx = clean_df[clean_df["Report Type"] == "Transaction"].copy()
    tx = _blank_keys(tx[~non_applicable_mask(tx, sens_dict, sensitive)], ["Doctor Code", "Doctor Name"])

    cap = captured[captured["Final"].notna()].copy()
    na = non_applicable_mask(cap, sens_dict, sensitive)
    left_out = int(na.sum())
    cap = _blank_keys(cap[~na], ["Doctor Code", "Doctor Name"])

    app = tx.groupby("Doctor Code").agg(**{"Doctor Name": ("Doctor Name", "first"),
                                           "Applicable Channels": ("Patient Name", "count")})
    cp = cap.groupby("Doctor Code").size().rename("Captured")
    left_out += int(cp[~cp.index.isin(app.index)].sum())                      # captured with no applicable channels for that doctor
    t = app.join(cp).fillna({"Captured": 0}).reset_index()
    t["Captured"] = t["Captured"].astype(int)
    t = t[t["Applicable Channels"] > 0].copy()
    t["Rate"] = t["Captured"] / t["Applicable Channels"]
    t["Band"] = [_band(r, c) for r, c in zip(t["Rate"], t["Captured"])]
    return t.sort_values(["Applicable Channels", "Captured"], ascending=False).reset_index(drop=True), left_out


# ================================================================== which date does a row belong to?
def rule_dates(df: pd.DataFrame) -> pd.Series:
    """Transaction (total channels) -> Appointment Date.  Cancellation -> Cancel Date.  Refund -> Refund Date."""
    rt = df["Report Type"]
    out = df["Appointment Date"].where(rt == "Transaction")
    out = out.where(rt != "Cancellation", df["Cancel Date"])
    out = out.where(rt != "Refund", df["Refund Date"])
    return pd.to_datetime(out).dt.normalize()


def day_dates(df: pd.DataFrame) -> pd.DatetimeIndex:
    """Every date that has at least one channel, cancellation or refund (each by its own date)."""
    return pd.DatetimeIndex(sorted(rule_dates(df).dropna().unique()))


# ================================================================== whole-number conversion that never stops the run
def _not_whole(num: pd.Series) -> pd.Series:
    """True for numbers that are not whole numbers (decimals, infinity, absurdly large)."""
    return num.notna() & ~((num == num.round()) & (num.abs() < 1e15))


def _whole(values) -> pd.Series:
    """Text or numbers -> whole numbers (Int64). A value with decimals, or text, becomes empty instead of stopping the run."""
    n = pd.to_numeric(values, errors="coerce")
    return n.where(~_not_whole(n)).astype("Int64")

