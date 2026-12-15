from datetime import date, datetime, timedelta
import io
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import pandas as pd
import streamlit as st

# --- DEFAULT CURRENCY RATE (TSH per 1 USD) ---
DEFAULT_TSH_PER_USD = 2650.0

# --- CUSTOM EMERALD & GOLD SMALL AIRCRAFT SVG ICON ---
AIRCRAFT_SVG = """
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="60" height="60">
  <rect width="100" height="100" rx="22" fill="#065F46"/>
  <path d="M50 18 L56 42 L84 54 L84 61 L56 55 L56 73 L66 80 L66 85 L50 81 L34 85 L34 80 L44 73 L44 55 L16 61 L16 54 L44 42 Z" fill="#FFFFFF"/>
  <circle cx="50" cy="34" r="3.5" fill="#F59E0B"/>
</svg>
"""

st.set_page_config(
    page_title="AeroLedger303",
    page_icon="✈️",
    layout="wide",
)


def format_usd(amount: float) -> str:
    return f"-${abs(amount):,.2f}" if amount < 0 else f"${amount:,.2f}"


# --- SIMPLE PRIVATE ACCESS LOCK ---
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

# Set your real APP_PASSWORD inside Streamlit Cloud Secrets (never inside GitHub)
APP_PASSWORD = st.secrets.get("APP_PASSWORD", "5555")

if not st.session_state.authenticated:
    col_l, col_c, col_r = st.columns([1, 2, 1])
    with col_c:
        st.markdown(
            f"<div style='text-align:center;'>{AIRCRAFT_SVG}</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<h2 style='text-align:center; color:#065F46;'>AeroLedger303</h2>",
            unsafe_allow_html=True,
        )
        st.info("Private Executive Financial Suite — Authorized Entry Only")
        pwd = st.text_input("Enter Private Access PIN / Password", type="password")
        if st.button("Unlock Ledger", use_container_width=True):
            if pwd == str(APP_PASSWORD):
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Incorrect PIN. Please try again.")
    st.stop()


# --- GOOGLE SHEETS CLOUD SYNC ---
@st.cache_resource
def init_gsheets():
    scope = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = ServiceAccountCredentials.from_json_keyfile_dict(creds_dict, scope)
    return gspread.authorize(creds)


try:
    gc = init_gsheets()
    sh = gc.open("AeroLedger303")
    CLOUD_ACTIVE = True
except Exception:
    CLOUD_ACTIVE = False


def load_sheet(tab_name, cols):
    if CLOUD_ACTIVE:
        try:
            ws = sh.worksheet(tab_name)
            records = ws.get_all_records()
            if records:
                df = pd.DataFrame(records)
                for c in cols:
                    if c not in df.columns:
                        df[c] = ""
                return df[cols].reset_index(drop=True)
        except Exception:
            pass
    return pd.DataFrame(columns=cols)


def sync_sheet(tab_name, df):
    if not df.empty:
        if "Date" in df.columns:
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.strftime(
                "%Y-%m-%d"
            )
            sort_cols = ["Date", "Time"] if "Time" in df.columns else ["Date"]
            df = df.sort_values(by=sort_cols, ascending=True).reset_index(drop=True)
    if CLOUD_ACTIVE:
        try:
            ws = sh.worksheet(tab_name)
            ws.clear()
            ws.update([df.columns.tolist()] + df.astype(str).values.tolist())
        except Exception as e:
            st.error(f"Cloud sync warning ({tab_name}): {e}")
    return df.reset_index(drop=True)


# --- TSH + AUTO-CONVERTED USD AMOUNT INPUT HELPER ---
def usd_amount_widget(key_prefix):
    st.markdown("##### 💵 Amount (TSH → Auto USD)")
    c_tsh, c_rate, c_usd = st.columns([2, 1, 1.5])

    tsh_val = c_tsh.number_input(
        "Amount in TSH",
        min_value=0.0,
        step=50000.0,
        format="%.0f",
        key=f"{key_prefix}_tsh_amt",
    )
    rate_val = c_rate.number_input(
        "Rate (TSH / $1)",
        min_value=1.0,
        value=DEFAULT_TSH_PER_USD,
        step=50.0,
        format="%.0f",
        key=f"{key_prefix}_fx_rate",
    )

    auto_usd = round(tsh_val / rate_val, 2) if rate_val > 0 else 0.0

    manual_usd_override = c_usd.checkbox(
        "Enter USD manually",
        value=False,
        key=f"{key_prefix}_usd_manual_chk",
    )

    if manual_usd_override:
        usd_val = st.number_input(
            "Manual Amount in USD ($)",
            min_value=0.0,
            value=auto_usd,
            step=10.0,
            format="%.2f",
            key=f"{key_prefix}_usd_manual_val",
        )
    else:
        usd_val = auto_usd
        st.caption(
            f"Auto-calculated USD: **{format_usd(usd_val)}** "
            f"(approx. **${round(usd_val):,}**) at {rate_val:,.0f} TSH/$1"
        )

    return usd_val, tsh_val


# --- ALTERNATING MONTH ROW SHADING ---
def style_alternating_months(df):
    if df.empty or "Date" not in df.columns:
        return df.style

    def row_color(row):
        try:
            month_num = pd.to_datetime(row["Date"]).month
            bg = "#ECFDF5" if month_num % 2 == 1 else "#FFFFFF"
            return [f"background-color: {bg}; color: #064E3B;" for _ in row]
        except Exception:
            return ["" for _ in row]

    return df.style.apply(row_color, axis=1)


# --- FILE ATTACHMENT HELPER ---
def attachment_widget(key_prefix):
    st.markdown("##### 📎 Attachments (Receipt Photo & Up to 2 Excel/CSV Lists)")
    col_p, col_e1, col_e2 = st.columns(3)
    photo_file = col_p.file_uploader(
        "Attach Slip / Receipt Photo",
        type=["png", "jpg", "jpeg"],
        key=f"{key_prefix}_photo",
    )
    excel_1 = col_e1.file_uploader(
        "Attach Excel/CSV #1 (e.g., Spare Parts)",
        type=["xlsx", "xls", "csv"],
        key=f"{key_prefix}_xl1",
    )
    excel_2 = col_e2.file_uploader(
        "Attach Excel/CSV #2 (Optional)",
        type=["xlsx", "xls", "csv"],
        key=f"{key_prefix}_xl2",
    )

    attached_names = []
    if photo_file:
        st.session_state.attachments_store[photo_file.name] = photo_file.getvalue()
        attached_names.append(f"📷 {photo_file.name}")
    if excel_1:
        st.session_state.attachments_store[excel_1.name] = excel_1.getvalue()
        attached_names.append(f"📊 {excel_1.name}")
    if excel_2:
        st.session_state.attachments_store[excel_2.name] = excel_2.getvalue()
        attached_names.append(f"📊 {excel_2.name}")

    return ", ".join(attached_names) if attached_names else "None"


# --- INITIALIZE DATA TABLES (USD ONLY) ---
if "attachments_store" not in st.session_state:
    st.session_state.attachments_store = {}

INCOME_COLS = [
    "Date",
    "Time",
    "Aircraft",
    "Source",
    "Route",
    "Client",
    "USD ($)",
    "Attachments",
]
EXPENSE_COLS = [
    "Date",
    "Time",
    "Category",
    "Subsection / Details",
    "Aircraft / Property",
    "Agent / Branch / Vendor",
    "USD ($)",
    "Attachments",
]
INSURANCE_COLS = [
    "Aircraft",
    "Insurer",
    "Start Date",
    "End Date",
    "USD ($)",
    "Attachments",
]
PETTY_COLS = [
    "Date",
    "Time",
    "Description",
    "Inflow (USD)",
    "Outflow (USD)",
    "Balance (USD)",
]

if "income_df" not in st.session_state:
    st.session_state.income_df = load_sheet("Income", INCOME_COLS)
if "expense_df" not in st.session_state:
    st.session_state.expense_df = load_sheet("Expenses", EXPENSE_COLS)
if "insurance_df" not in st.session_state:
    st.session_state.insurance_df = load_sheet("Insurance", INSURANCE_COLS)
if "petty_df" not in st.session_state:
    st.session_state.petty_df = load_sheet("PettyCash", PETTY_COLS)

# --- CALCULATE TOTALS ---
inc_usd = (
    pd.to_numeric(st.session_state.income_df["USD ($)"], errors="coerce").sum()
    if not st.session_state.income_df.empty
    else 0.0
)
exp_usd = (
    pd.to_numeric(st.session_state.expense_df["USD ($)"], errors="coerce").sum()
    if not st.session_state.expense_df.empty
    else 0.0
)
ins_usd = (
    pd.to_numeric(
        st.session_state.insurance_df["USD ($)"], errors="coerce"
    ).sum()
    if not st.session_state.insurance_df.empty
    else 0.0
)
total_out_usd = exp_usd + ins_usd
net_usd = inc_usd - total_out_usd

# --- HEADER ---
h_col1, h_col2 = st.columns([1, 10])
with h_col1:
    st.markdown(AIRCRAFT_SVG, unsafe_allow_html=True)
with h_col2:
    st.title("AeroLedger303")
    status_badge = (
        "🟢 Cloud Google Sheets Sync Active"
        if CLOUD_ACTIVE
        else "🟡 Local Session Mode (Connect Google Sheets Secrets for Cloud Sync)"
    )
    st.caption(f"Aviation Ledger (USD) | {status_badge}")

# --- NAVIGATION & SIDEBAR QUICK TOTALS ---
menu = st.sidebar.radio(
    "Navigation",
    [
        "📊 Executive Dashboard",
        "💰 Income & Revenue Entry",
        "🧾 Operating Expenses Entry",
        "✏️ Edit / Delete Entries",
        "🛡️ Aircraft Insurance & Alerts",
        "💵 Petty Cash Tracker",
        "📂 View & Download Attachments",
    ],
)

st.sidebar.markdown("---")
st.sidebar.caption("Quick Totals (USD)")
st.sidebar.metric("Total Income", format_usd(inc_usd))
st.sidebar.metric("Total Expenses", format_usd(total_out_usd))
st.sidebar.metric("Net Profit", format_usd(net_usd))

# ==============================================================================
# 1. EXECUTIVE DASHBOARD
# ==============================================================================
if menu == "📊 Executive Dashboard":
    st.header("📊 Executive Dashboard")

    if not st.session_state.insurance_df.empty:
        today = date.today()
        for _, row in st.session_state.insurance_df.iterrows():
            try:
                end_d = pd.to_datetime(row["End Date"]).date()
                days_left = (end_d - today).days
                if days_left <= 30:
                    st.warning(
                        f"⚠️ **INSURANCE RENEWAL ALERT:** {row['Aircraft']}"
                        f" ({row['Insurer']}) expires in **{days_left} days**"
                        f" ({row['End Date']})!"
                    )
            except Exception:
                pass

    st.markdown("---")
    st.subheader("📤 Generate Weekly, Monthly & Yearly Backup Report")
    today_date = date.today()
    report_period = st.selectbox(
        "Report Period",
        ["Custom Range", "Weekly", "Monthly", "Yearly"],
    )

    if report_period == "Weekly":
        default_from = today_date - timedelta(days=6)
        default_to = today_date
    elif report_period == "Monthly":
        default_from = today_date.replace(day=1)
        default_to = today_date
    elif report_period == "Yearly":
        default_from = today_date.replace(month=1, day=1)
        default_to = today_date
    else:
        default_from = today_date.replace(day=1)
        default_to = today_date

    rep_col1, rep_col2 = st.columns(2)
    start_filter = rep_col1.date_input(
        "Report From Date",
        value=default_from,
        key=f"rep_from_{report_period}",
    )
    end_filter = rep_col2.date_input(
        "Report To Date",
        value=default_to,
        key=f"rep_to_{report_period}",
    )

    inc_export = st.session_state.income_df.copy()
    exp_export = st.session_state.expense_df.copy()
    if not inc_export.empty:
        inc_export = inc_export[
            (inc_export["Date"] >= str(start_filter))
            & (inc_export["Date"] <= str(end_filter))
        ]
    if not exp_export.empty:
        exp_export = exp_export[
            (exp_export["Date"] >= str(start_filter))
            & (exp_export["Date"] <= str(end_filter))
        ]

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        inc_export.to_excel(writer, sheet_name="Income", index=False)
        exp_export.to_excel(writer, sheet_name="Expenses", index=False)
        st.session_state.insurance_df.to_excel(
            writer, sheet_name="Insurance", index=False
        )
        st.session_state.petty_df.to_excel(
            writer, sheet_name="Petty_Cash", index=False
        )

    st.download_button(
        label="📥 Download Complete Excel Backup (.xlsx)",
        data=excel_buffer.getvalue(),
        file_name=f"AeroLedger303_{report_period}_Report_{start_filter}_to_{end_filter}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.subheader("Income Ledger")
    st.dataframe(
        style_alternating_months(st.session_state.income_df),
        use_container_width=True,
    )

    st.subheader("Expenses Ledger")
    st.dataframe(
        style_alternating_months(st.session_state.expense_df),
        use_container_width=True,
    )

    st.markdown("---")
    st.subheader("📊 Income vs. Expenses Overview & Bottom Summary (USD)")
    overview_df = pd.DataFrame(
        {
            "Type": ["Income", "Expenses"],
            "USD ($)": [inc_usd, total_out_usd],
        }
    ).set_index("Type")
    st.bar_chart(overview_df)

    petty_bal = (
        float(
            pd.to_numeric(
                st.session_state.petty_df["Balance (USD)"], errors="coerce"
            ).iloc[-1]
        )
        if not st.session_state.petty_df.empty
        else 0.0
    )

    summary_table = pd.DataFrame(
        [
            {
                "Income Entries": len(st.session_state.income_df),
                "Total Income (USD)": format_usd(inc_usd),
                "Expense Entries": len(st.session_state.expense_df),
                "Total Expenses & Insurance (USD)": format_usd(total_out_usd),
                "Petty Cash Balance (USD)": format_usd(petty_bal),
                "Net Profit (USD)": format_usd(net_usd),
            }
        ]
    )
    st.dataframe(summary_table, use_container_width=True, hide_index=True)

# ==============================================================================
# 2. INCOME & REVENUE ENTRY
# ==============================================================================
elif menu == "💰 Income & Revenue Entry":
    st.header("💰 Add Income / Charter Revenue (TSH → USD)")
    c1, c2, c3, c4 = st.columns(4)
    now_dt = datetime.now()
    entry_date = c1.date_input("Transaction Date", value=now_dt.date())
    entry_time = c2.time_input(
        "Transaction Time", value=now_dt.time().replace(microsecond=0)
    )
    aircraft = c3.text_input("Aircraft Registration (e.g., 5H-XXX)")
    source = c4.selectbox(
        "Revenue Source",
        [
            "Charter Flight",
            "Wet Lease",
            "Dry Lease",
            "Hangar / Office Rental",
            "Cargo / Medical Evac",
            "Other Revenue",
        ],
    )
    r_col1, r_col2 = st.columns(2)
    route = r_col1.text_input("Route (e.g., DAR - JRO - DAR)")
    client = r_col2.text_input("Client / Charter Broker Name")

    u_val, tsh_val = usd_amount_widget("inc")
    att_str = attachment_widget("inc")

    if st.button("💾 Save Income Entry", use_container_width=True):
        client_display = (
            f"{client} (TSH {tsh_val:,.0f})"
            if client and tsh_val > 0
            else (f"TSH {tsh_val:,.0f}" if tsh_val > 0 else client)
        )
        new_row = pd.DataFrame(
            [[
                str(entry_date),
                entry_time.strftime("%H:%M"),
                aircraft,
                source,
                route.strip(),
                client_display,
                round(u_val, 2),
                att_str,
            ]],
            columns=INCOME_COLS,
        )
        st.session_state.income_df = pd.concat(
            [st.session_state.income_df, new_row], ignore_index=True
        )
        st.session_state.income_df = sync_sheet(
            "Income", st.session_state.income_df
        )
        st.success(
            f"Income saved: TSH {tsh_val:,.0f} → {format_usd(round(u_val, 2))}!"
        )

    st.subheader("Recorded Income")
    st.dataframe(
        style_alternating_months(st