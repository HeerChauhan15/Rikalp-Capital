import streamlit as st
import pandas as pd
import os
import re
from io import BytesIO
from datetime import date, datetime, timedelta, timezone

BRAND_NAME = "Rikalp Capital"
FOOTER_NAME = "PolicyGrace"

st.set_page_config(
    page_title=f"{BRAND_NAME} | Premium Calculator",
    page_icon="💰",
    layout="wide"
)

st.markdown(
    f"""
    <div style="padding:14px 20px;border-radius:10px;
                background:linear-gradient(90deg,#0b3d91,#1565c0);margin-bottom:12px;">
        <h1 style="color:white;margin:0;">💰 {BRAND_NAME}</h1>
        <p style="color:#dbe7ff;margin:2px 0 0 0;">Credit Life Premium Calculator</p>
    </div>
    """,
    unsafe_allow_html=True,
)
st.markdown("Select plan details below")

# GST is fixed and always applied on top of the base rate.
GST_RATE_FIXED = 18.0

# ============================================
# SEGMENT CONFIG
# One place to control files, Sum Assured range and Tenure range per loan type.
# ============================================
SEGMENTS = {
    "Car Loan": {
        "files": {"Level": "CL Level.xlsx", "Reducing": "CL Reducing.xlsx"},
        "sa_min": 50000, "sa_max": 3000000, "t_min": 2, "t_max": 7,      # TODO: confirm max tenure and Sum Assured limits
    },
    "Lap": {
        "files": {"Level": "Lap Level.xlsx", "Reducing": "Lap Reducing.xlsx"},
        "sa_min": 50000, "sa_max": 4000000, "t_min": 2, "t_max": 10,
    },
    "Personal Loan": {
        "files": {"Level": "PL Level.xlsx", "Reducing": "PL Reducing.xlsx"},
        "sa_min": 25000, "sa_max": 3000000, "t_min": 2, "t_max": 5,
    },
    "Vehicle Loan (2/3 Wheeler)": {
        "files": {"Level": "VL Level.xlsx", "Reducing": "VL Reducing.xlsx"},
        "sa_min": 50000, "sa_max": 3000000, "t_min": 2, "t_max": 5,      # TODO: confirm max tenure and Sum Assured limits
    },
}

AGE_MIN, AGE_MAX = 18, 65

# Extra completed months (after completed years) needed to count the next year.
# 6 = "above 5 months". Change to 5 if exactly 5 months should also round up.
AGE_ROUND_UP_FROM_MONTHS = 6


def today_ist():
    """Today's date in India (cloud servers usually run on UTC)."""
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).date()


def calc_age(dob, as_on):
    """Same as Excel DATEDIF(dob, as_on, "y") and DATEDIF(dob, as_on, "ym").
    Returns (rounded age, completed years, extra completed months)."""
    total_months = (as_on.year - dob.year) * 12 + as_on.month - dob.month
    if as_on.day < dob.day:
        total_months -= 1
    years, months = divmod(total_months, 12)
    return years + int(months >= AGE_ROUND_UP_FROM_MONTHS), years, months


def parse_date(value, label):
    """Accepts a real Excel date, or text as DD/MM/YYYY or DD-MM-YYYY."""
    if pd.isna(value):
        raise ValueError(f"{label} missing")
    if isinstance(value, (datetime, date)):
        return date(value.year, value.month, value.day)
    text = str(value).strip().replace("-", "/")
    try:
        return datetime.strptime(text, "%d/%m/%Y").date()
    except ValueError:
        raise ValueError(f"Invalid {label} '{value}' (use DD/MM/YYYY)")


def calc_tenure(start, end):
    """Loan tenure from start and end dates, rounded the same way as age.
    Returns (rounded tenure, completed years, extra completed months)."""
    if end <= start:
        raise ValueError("Loan End Date must be after Loan Start Date")
    return calc_age(start, end)


# ============================================
# PREMIUM FORMULA (rates in the files are GROSS, i.e. INCL. GST, per Rs 1,00,000):
#   Premium (Incl. GST) = Gross Rate x (Sum Assured / 1,00,000)
#   Premium (Excl. GST) = Premium (Incl. GST) / (1 + GST% / 100)
#   GST Amount          = Premium (Incl. GST) - Premium (Excl. GST)
# ============================================
def compute_premium_breakdown(base_rate, sum_assured, gst_pct=GST_RATE_FIXED):
    premium_incl_gst = base_rate * (sum_assured / 100000.0)
    premium_excl_gst = premium_incl_gst / (1 + gst_pct / 100.0)
    gst_amount = premium_incl_gst - premium_excl_gst
    return premium_excl_gst, gst_amount, premium_incl_gst


def _norm_name(s):
    return re.sub(r"\s+", "", str(s)).lower()


def resolve_file(fname):
    """Exact match first; otherwise match ignoring spaces/case, so small
    filename differences (e.g. 'PL-Reducing' vs 'PL- Reducing') don't break."""
    if os.path.exists(fname):
        return fname
    target = _norm_name(fname)
    for f in os.listdir("."):
        if _norm_name(f) == target:
            return f
    return None


def load_rate_table(cover_type, loan_type):
    fname = SEGMENTS[loan_type]["files"][cover_type]
    path = resolve_file(fname)
    if path is None:
        raise FileNotFoundError(
            f"File not found: '{fname}' — Please make sure this file is in the GitHub repo."
        )

    sheets = pd.read_excel(path, sheet_name=None, header=None)  # reads every tab
    tables = {}

    for sheet_name, raw in sheets.items():
        for i in range(len(raw)):
            first_cell = str(raw.iat[i, 0])
            if not re.search(r"\bAGE\b", first_cell, re.IGNORECASE):
                continue

            df = raw.iloc[i + 1:].copy()
            df.columns = [str(c).strip() for c in raw.iloc[i]]
            age_col = df.columns[0]
            df[age_col] = pd.to_numeric(df[age_col], errors="coerce")
            df = df.dropna(subset=[age_col])
            df[age_col] = df[age_col].astype(int)
            df = df.set_index(age_col)

            tenure_map = {}
            for col in df.columns:
                try:
                    tenure_map[int(float(col))] = col
                except ValueError:
                    pass

            if tenure_map and not df.empty:
                tables[sheet_name] = (df, tenure_map)
                break

    if "Sheet1" in tables:
        return tables["Sheet1"]
    if len(tables) == 1:
        return next(iter(tables.values()))
    if not tables:
        raise ValueError(f"No AGE/TERM rate table found in '{path}'. Tabs: {list(sheets)}")
    raise ValueError(
        f"'{path}' has several rate tables {list(tables)}. Rename the correct tab to 'Sheet1'."
    )


def get_rate(df, tenure_map, age, tenure):
    if age not in df.index:
        raise ValueError(f"Age {age} not found in rate table.")
    if tenure not in tenure_map:
        raise ValueError(f"Tenure {tenure} yrs not found in rate table.")
    rate = float(df.loc[age, tenure_map[tenure]])
    if pd.isna(rate):
        raise ValueError(f"No rate for Age {age}, Tenure {tenure} yrs in rate table.")
    return rate


def find_column(df, target):
    """Exact (case/space-insensitive) match."""
    target_norm = target.strip().lower().replace(" ", "")
    for col in df.columns:
        # Ignore bracket hints, e.g. "DOB (DD/MM/YYYY)" matches "DOB".
        col_norm = re.sub(r"\(.*?\)", "", str(col)).strip().lower().replace(" ", "")
        if col_norm == target_norm:
            return col
    return None


def find_sum_assured_columns(df):
    """
    Detects the Sum Assured/Sum Insured column AND the Loan Outstanding column
    (if both are present). Per-row logic then uses Sum Assured when that row
    has a value, and falls back to Loan Outstanding for that row only when
    Sum Assured is blank/missing.
    """
    sa_col = None
    lo_col = None
    for col in df.columns:
        norm = re.sub(r'[\s_\-/]+', '', str(col).lower())
        if sa_col is None and ('sumassured' in norm or 'suminsured' in norm):
            sa_col = col
        if lo_col is None and ('loanoutstanding' in norm or 'outstandingamount' in norm or 'outstandingloan' in norm
                or norm == 'outstanding' or 'loanos' in norm or norm == 'os'):
            lo_col = col
    return sa_col, lo_col


# ============================================
# DROPDOWNS
# ============================================
col1, col2 = st.columns(2)
with col1:
    loan_type = st.selectbox("Select Loan Type", list(SEGMENTS.keys()))
with col2:
    cover_type = st.selectbox("Select Type of Cover", ["Level", "Reducing"])

cfg = SEGMENTS[loan_type]
sa_min, sa_max = cfg["sa_min"], cfg["sa_max"]
min_tenure, max_tenure = cfg["t_min"], cfg["t_max"]

# Compact summary of the active selection and its limits
st.caption(
    f"**{loan_type} · {cover_type} cover** — "
    f"Sum Assured ₹{sa_min:,} – ₹{sa_max:,} · Tenure {min_tenure} – {max_tenure} yrs · "
    f"Age {AGE_MIN} – {AGE_MAX}"
)

st.divider()

# ============================================
# MANUAL SECTION
# (keys include loan_type so inputs reset cleanly when the segment changes)
# ============================================
st.subheader("🔢 Individual Premium Calculator")

# Blue button and rounded card to match the header
st.markdown(
    """
    <style>
    [data-testid="stBaseButton-primary"], button[kind="primary"] {
        background:#0b3d91 !important; border-color:#0b3d91 !important;
        color:#ffffff !important; font-weight:600; min-height:3rem; }
    [data-testid="stBaseButton-primary"]:hover, button[kind="primary"]:hover {
        background:#1565c0 !important; border-color:#1565c0 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

today = today_ist()
with st.container(border=True):
    st.markdown("**👤 Member details**")
    col3, col4 = st.columns(2)
    with col3:
        dob = st.date_input(
            "Date of Birth",
            value=None,
            min_value=date(1900, 1, 1),
            max_value=today,
            format="DD/MM/YYYY",
            key=f"dob_manual_{loan_type}"
        )
        age = None
        if dob is not None:
            age, years, months = calc_age(dob, today)
            age_text = f"**Age: {age}** (actual {years} yrs {months} months)"
            if AGE_MIN <= age <= AGE_MAX:
                st.info(age_text)
            else:
                st.error(f"{age_text}. Age must be between {AGE_MIN} and {AGE_MAX}.")
    with col4:
        sum_assured_manual = st.number_input(
            "Sum Assured (₹)",
            min_value=sa_min,
            max_value=sa_max,
            value=sa_min,
            step=1,
            help=f"₹{sa_min:,} to ₹{sa_max:,}",
            key=f"sa_manual_{loan_type}"
        )

    st.markdown("**🏦 Loan period**")
    col5, col6 = st.columns(2)
    with col5:
        start_date = st.date_input(
            "Loan Start Date", value=None,
            min_value=date(1950, 1, 1), max_value=date(2100, 12, 31), format="DD/MM/YYYY",
            key=f"start_manual_{loan_type}"
        )
    with col6:
        end_date = st.date_input(
            "Loan End Date", value=None,
            min_value=date(1950, 1, 1), max_value=date(2100, 12, 31), format="DD/MM/YYYY",
            key=f"end_manual_{loan_type}"
        )

    tenure = None
    if start_date is not None and end_date is not None:
        try:
            tenure, t_years, t_months = calc_tenure(start_date, end_date)
            tenure_text = f"**Tenure: {tenure} years** (actual {t_years} yrs {t_months} months)"
            if min_tenure <= tenure <= max_tenure:
                st.info(tenure_text)
            else:
                st.error(f"{tenure_text}. Tenure must be between {min_tenure} and {max_tenure} years.")
        except ValueError as e:
            st.error(str(e))

    get_rate_clicked = st.button("Get Rate", type="primary", use_container_width=True)

if get_rate_clicked:
    try:
        if age is None:
            raise ValueError("Please enter the Date of Birth.")
        if not AGE_MIN <= age <= AGE_MAX:
            raise ValueError(f"Age must be between {AGE_MIN} and {AGE_MAX}")
        if tenure is None:
            raise ValueError("Please enter a valid Loan Start Date and Loan End Date.")
        if not min_tenure <= tenure <= max_tenure:
            raise ValueError(f"Tenure must be between {min_tenure} and {max_tenure} yrs")
        df_rates, tenure_map = load_rate_table(cover_type, loan_type)
        base_rate = get_rate(df_rates, tenure_map, age, tenure)
        premium_excl_gst, gst_amount, premium_incl_gst = compute_premium_breakdown(
            base_rate, sum_assured_manual
        )
        st.success(
            f"✅ {loan_type} | {cover_type} Cover | DOB {dob:%d/%m/%Y} | Age {age} | "
            f"Tenure {tenure} yrs | Sum Assured ₹{sum_assured_manual:,} | GST {GST_RATE_FIXED:g}%"
        )
        m1, m2, m3 = st.columns(3)
        with m1:
            st.metric("Premium (Excl. GST)", f"₹ {round(premium_excl_gst):,}")
        with m2:
            st.metric(f"GST Amount ({GST_RATE_FIXED:.0f}%)", f"₹ {gst_amount:,.2f}")
        with m3:
            st.metric("Premium (Incl. GST)", f"₹ {premium_incl_gst:,.2f}")
    except Exception as e:
        st.error(f"Error: {e}")

st.divider()

# ============================================
# EXCEL UPLOAD SECTION
# ============================================
head_col, info_col = st.columns([4, 1])
with head_col:
    st.subheader("📂 Group Premium Calculator")
with info_col:
    # Popover = the "popup" for Excel requirements; keeps the page clean.
    with st.popover("ℹ️ Excel format", use_container_width=True):
        st.markdown("**Required columns**")
        st.markdown(
            "- **Name**\n"
            "- **DOB** (Date of Birth, DD/MM/YYYY)\n"
            "- **Sum Assured** (or **Loan Outstanding** if blank)\n"
            "- **Loan Start Date** (DD/MM/YYYY)\n"
            "- **Loan End Date** (DD/MM/YYYY)"
        )
        st.markdown("**Limits for current selection**")
        st.markdown(
            f"- Loan Type: **{loan_type}** · Cover: **{cover_type}**\n"
            f"- Sum Assured: ₹{sa_min:,} – ₹{sa_max:,}\n"
            f"- Tenure: {min_tenure} – {max_tenure} yrs (loan start date to loan end date)\n"
            f"- Age: {AGE_MIN} – {AGE_MAX} (calculated from DOB)"
        )
        st.caption("Each row uses its own Sum Assured. Rows outside the limits show an ❌ status.")

uploaded_file = st.file_uploader(
    f"Upload Excel File for {loan_type} · {cover_type} cover",
    type=["xlsx"],
    help="Rates are picked based on the Loan Type and Type of Cover selected above."
)

if uploaded_file is not None:
    try:
        df = pd.read_excel(uploaded_file)
        df.columns = [str(c).strip() for c in df.columns]

        st.subheader("Uploaded Data Preview")
        st.dataframe(df.head())

        df_rates, tenure_map = load_rate_table(cover_type, loan_type)

        name_col = find_column(df, "Name")
        dob_col = (find_column(df, "DOB") or find_column(df, "Date of Birth")
                   or find_column(df, "D.O.B"))
        start_col = find_column(df, "Loan Start Date") or find_column(df, "Start Date")
        end_col = find_column(df, "Loan End Date") or find_column(df, "End Date")
        sa_col, lo_col = find_sum_assured_columns(df)

        if not name_col or not dob_col or not start_col or not end_col:
            raise ValueError(
                "Excel must contain mandatory columns: Name, DOB, Loan Start Date and Loan End Date."
            )
        if not sa_col and not lo_col:
            raise ValueError("Excel must contain a Sum Assured column (e.g. 'Sum Assured', 'Sum Insured') or, failing that, a 'Loan Outstanding' column.")

        # Age and tenure are always calculated, so drop any uploaded versions.
        df = df.drop(columns=[c for c in df.columns if _norm_name(c) in
                              ("age", "ageason", "tenure", "actualtenure", "tenure(years)")])
        as_on = today_ist()

        if sa_col:
            df[sa_col] = pd.to_numeric(df[sa_col], errors='coerce')
        if lo_col:
            df[lo_col] = pd.to_numeric(df[lo_col], errors='coerce')

        premiums_excl_gst = []
        gst_amounts = []
        premiums_incl_gst = []
        statuses = []
        sa_used_list = []
        ages = []
        dob_shown = []
        tenures = []
        actual_tenures = []
        start_shown = []
        end_shown = []
        for idx, row in df.iterrows():
            r_age, r_dob = None, row[dob_col]
            r_tenure, r_actual = None, None
            r_start, r_end = row[start_col], row[end_col]
            try:
                # Age first, so it shows even if another field fails.
                dob_value = parse_date(row[dob_col], "DOB")
                r_dob = f"{dob_value:%d/%m/%Y}"
                if dob_value > as_on:
                    raise ValueError("DOB cannot be in the future")
                r_age = calc_age(dob_value, as_on)[0]

                start_value = parse_date(row[start_col], "Loan Start Date")
                r_start = f"{start_value:%d/%m/%Y}"
                end_value = parse_date(row[end_col], "Loan End Date")
                r_end = f"{end_value:%d/%m/%Y}"
                r_tenure, t_years, t_months = calc_tenure(start_value, end_value)
                r_actual = f"{t_years} yrs {t_months} months"

                # Per-row: use Sum Assured if this row has it; otherwise fall back
                # to Loan Outstanding for this row.
                r_sa = None
                if sa_col and pd.notna(row[sa_col]):
                    r_sa = float(row[sa_col])
                elif lo_col and pd.notna(row[lo_col]):
                    r_sa = float(row[lo_col])

                if r_sa is None:
                    raise ValueError("Sum Assured / Loan Outstanding value missing")
                if r_age < AGE_MIN or r_age > AGE_MAX:
                    raise ValueError(f"Age must be between {AGE_MIN} and {AGE_MAX}")
                if r_tenure < min_tenure or r_tenure > max_tenure:
                    raise ValueError(f"Tenure must be between {min_tenure} and {max_tenure} yrs")
                if r_sa < sa_min or r_sa > sa_max:
                    raise ValueError(f"Sum Assured must be between ₹{sa_min:,} and ₹{sa_max:,}")

                r_base = get_rate(df_rates, tenure_map, r_age, r_tenure)
                r_excl, r_gst, r_incl = compute_premium_breakdown(r_base, r_sa)
                premiums_excl_gst.append(round(r_excl))
                gst_amounts.append(round(r_gst, 2))
                premiums_incl_gst.append(round(r_incl, 2))
                statuses.append("✅")
                sa_used_list.append(r_sa)
            except Exception as e:
                premiums_excl_gst.append(None)
                gst_amounts.append(None)
                premiums_incl_gst.append(None)
                statuses.append(f"❌ {e}")
                sa_used_list.append(None)
            ages.append(r_age)
            dob_shown.append(r_dob)
            tenures.append(r_tenure)
            actual_tenures.append(r_actual)
            start_shown.append(r_start)
            end_shown.append(r_end)

        df[dob_col] = dob_shown
        df[start_col] = start_shown
        df[end_col] = end_shown
        df["Actual Tenure"] = actual_tenures
        df["Tenure (Years)"] = pd.array(tenures, dtype="Int64")
        df["Age"] = pd.array(ages, dtype="Int64")
        df["Age As On"] = f"{as_on:%d/%m/%Y}"
        df["Sum Assured Used"] = sa_used_list
        df["Premium (Excl. GST)"] = premiums_excl_gst
        df[f"GST Amount ({GST_RATE_FIXED:.0f}%)"] = gst_amounts
        df["Premium (Incl. GST)"] = premiums_incl_gst
        df["Status"] = statuses

        display_sa_col = sa_col if sa_col else lo_col
        core_cols = [
            name_col, dob_col, "Age", "Age As On",
            start_col, end_col, "Actual Tenure",
            "Tenure (Years)", display_sa_col, "Sum Assured Used",
            "Premium (Excl. GST)", f"GST Amount ({GST_RATE_FIXED:.0f}%)", "Premium (Incl. GST)"
        ]
        extra_cols = [c for c in df.columns if c not in core_cols]
        df = df[core_cols + extra_cols]

        total_excl_gst = pd.to_numeric(pd.Series(premiums_excl_gst), errors='coerce').sum()
        total_gst = pd.to_numeric(pd.Series(gst_amounts), errors='coerce').sum()
        total_incl_gst = pd.to_numeric(pd.Series(premiums_incl_gst), errors='coerce').sum()

        t1, t2, t3 = st.columns(3)
        with t1:
            st.metric("💰 Total Premium (Excl. GST)", f"₹ {round(total_excl_gst):,}")
        with t2:
            st.metric(f"💰 Total GST ({GST_RATE_FIXED:.0f}%)", f"₹ {total_gst:,.2f}")
        with t3:
            st.metric("💰 Grand Total Premium (Incl. GST)", f"₹ {total_incl_gst:,.2f}")

        st.subheader("Rate Lookup Output")
        st.dataframe(df, use_container_width=True)

        total_row = {c: "" for c in df.columns}
        total_row[name_col] = "TOTAL PREMIUM"
        total_row["Premium (Excl. GST)"] = round(total_excl_gst)
        total_row[f"GST Amount ({GST_RATE_FIXED:.0f}%)"] = round(total_gst, 2)
        total_row["Premium (Incl. GST)"] = round(total_incl_gst, 2)
        df_out = pd.concat([df, pd.DataFrame([total_row])], ignore_index=True)

        # Build the file in memory so users never share an output file on the server.
        output = BytesIO()
        df_out.to_excel(output, index=False)

        st.download_button(
            label="⬇ Download Output Excel",
            data=output.getvalue(),
            file_name="Rikalp_Capital_Premium_Output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Error: {e}")


st.divider()
st.caption(f"© {FOOTER_NAME}")
