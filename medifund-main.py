# MEDIFUND AI - Hospital Budget and Stock Dashboard
# --------------------------------------------------
# Modified from the open-source "healthcare-dashboard" Streamlit project
# by sarina nemati (MIT License - see the LICENSE file in this folder).
# The menu is a custom overlay panel (like Ask AI). The content,
# data and charts are now MEDIFUND AI: hospital budget, invoices,
# procurement orders and medicine / stores / generator stock.
#
# How to run:
#   pip install -r requirements.txt
#   streamlit run healthcare.py
#
# Data: by default the dashboard loads MEDIFUND_AI.xlsx from this folder.
# You can also upload your own Excel (.xlsx) or CSV files from the menu.
# Sheet names and column names must match the MEDIFUND AI data dictionary.
# All amounts are in Rs. million unless a column name says PKR.
# The data is sample data. The system only alerts; management decides.

import html
import io
import os

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

import medifund_ai
import welfare_engine

st.set_page_config(
    page_title="MEDIFUND AI", layout="wide",
    initial_sidebar_state="collapsed",
)

# Tables are selectable HTML (copy with the cursor). The Ask AI
# and Menu panels are fixed overlays over the content.
st.markdown(
    """
    <style>
    /* Download report dropdown options: small and compact,
       the same size as the Download report button itself,
       not full-width large cards. */
    [data-testid="stPopoverBody"] {
        min-width: 9rem !important;
        width: auto !important;
        padding: 0.4rem !important;
        box-sizing: border-box !important;
    }
    [data-testid="stPopoverBody"] button,
    [data-testid="stPopoverBody"] [data-testid="stDownloadButton"] button {
        font-size: 0.85rem !important;
        padding: 0.25rem 0.75rem !important;
        min-height: 2rem !important;
        height: auto !important;
        width: auto !important;
        box-sizing: border-box !important;
    }
    /* Ask AI overlay: fixed panel over the content.
       Opening/closing it never changes the main layout,
       so nothing shifts, mixes or reflows. */
    .st-key-medifund_ai_overlay,
    [class*="st-key-medifund_ai_overlay"] {
        position: fixed !important;
        top: 0 !important;
        right: 0 !important;
        width: min(380px, 92vw) !important;
        height: 100vh !important;
        max-height: 100vh !important;
        overflow-y: auto !important;
        z-index: 999999 !important;
        background: #0e1117 !important;
        border-left: 1px solid rgba(255,255,255,0.18) !important;
        box-shadow: -12px 0 32px rgba(0,0,0,0.55) !important;
        padding: 1rem 1.1rem 2rem 1.1rem !important;
        box-sizing: border-box !important;
        transform: none !important;
        transition: none !important;
        animation: none !important;
    }
    .st-key-medifund_ai_overlay button {
        width: 100% !important;
        white-space: normal !important;
        text-align: left !important;
    }
    /* Native Streamlit sidebar is not used. The menu is a
       custom overlay panel (like Ask AI) opened from the
       Menu button, so open/close always works and the main
       content never shifts. */
    section[data-testid="stSidebar"],
    [data-testid="stSidebar"],
    [data-testid="stSidebarCollapsedControl"],
    [data-testid="collapsedControl"],
    [data-testid="stSidebarResizeHandle"] {
        display: none !important;
    }
    /* Main content: fixed full width, never moves. */
    [data-testid="stAppViewContainer"] > .main,
    [data-testid="stMain"],
    .main {
        margin-left: 0 !important;
        width: 100% !important;
        max-width: 100% !important;
        transform: none !important;
        transition: none !important;
        box-sizing: border-box !important;
    }
    /* Menu overlay: fixed panel over the content on the left.
       Opening/closing it never changes the main layout. */
    .st-key-medifund_menu_overlay,
    [class*="st-key-medifund_menu_overlay"] {
        position: fixed !important;
        top: 0 !important;
        left: 0 !important;
        width: min(340px, 85vw) !important;
        height: 100vh !important;
        max-height: 100vh !important;
        overflow-y: auto !important;
        z-index: 999990 !important;
        background: #0e1117 !important;
        border-right: 1px solid rgba(255,255,255,0.18) !important;
        box-shadow: 12px 0 32px rgba(0,0,0,0.55) !important;
        padding: 1rem 1.1rem 2rem 1.1rem !important;
        box-sizing: border-box !important;
        transform: none !important;
        transition: none !important;
        animation: none !important;
    }

    /* Selectable tables: real HTML text, so medicine names,
       stock and every other cell can be selected with the
       cursor and copied. (Streamlit's canvas table blocks
       text selection, so it is not used for these tables.) */
    .medifund-table-wrap {
        overflow: auto !important;
        max-height: 540px !important;
        border: 1px solid rgba(255,255,255,0.14) !important;
        border-radius: 0.6rem !important;
        margin: 0.4rem 0 1rem 0 !important;
        user-select: text !important;
        -webkit-user-select: text !important;
    }
    table.medifund-table {
        border-collapse: collapse !important;
        width: 100% !important;
        font-size: 0.85rem !important;
        user-select: text !important;
        -webkit-user-select: text !important;
    }
    table.medifund-table th {
        position: sticky !important;
        top: 0 !important;
        background: #23232b !important;
        color: #f2f2f5 !important;
        text-align: left !important;
        padding: 0.5rem 0.7rem !important;
        border-bottom: 1px solid rgba(255,255,255,0.18) !important;
        white-space: nowrap !important;
        z-index: 2 !important;
        user-select: text !important;
    }
    table.medifund-table td {
        padding: 0.42rem 0.7rem !important;
        border-bottom: 1px solid rgba(255,255,255,0.07) !important;
        white-space: nowrap !important;
        vertical-align: middle !important;
        user-select: text !important;
        -webkit-user-select: text !important;
        cursor: text !important;
    }
    table.medifund-table td.wrap {
        white-space: normal !important;
        min-width: 320px !important;
    }
    table.medifund-table tr:hover td {
        background: rgba(255,255,255,0.045) !important;
    }
    .medifund-bar {
        display: inline-block !important;
        width: 90px !important;
        height: 8px !important;
        border-radius: 4px !important;
        background: rgba(255,255,255,0.12) !important;
        vertical-align: middle !important;
        margin-right: 0.45rem !important;
        overflow: hidden !important;
    }
    .medifund-bar > span {
        display: block !important;
        height: 100% !important;
        border-radius: 4px !important;
    }
    /* Charts must not capture finger/cursor drag while scrolling:
       no zoom box, page scroll passes over every graph. */
    .js-plotly-plot, .js-plotly-plot .plotly {
        touch-action: pan-y !important;
    }
    .js-plotly-plot .draglayer {
        cursor: default !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ============================================================
# SECTION 1 - FIXED NAMES (data dictionary)
# ============================================================
# These names must stay the same in every data file.
# Values may change, but sheet names, column names and account
# codes must match, otherwise the dashboard cannot recognise them.

ACCOUNT_HEADS = {
    "A03927": "Drugs & Medicines",
    "A03305": "Generator POL",
    "A03942": "Cost of Other Stores",
}

# Expected columns for every sheet (from the data dictionary)
EXPECTED_COLUMNS = {
    "Finance_Budget": [
        "budget_year", "account_code", "account_head_description",
        "approved_budget_pkr_million", "revised_budget_pkr_million",
        "cash_releases_pkr_million",
    ],
    "Finance_Invoices": [
        "invoice_id", "budget_year", "account_code", "invoice_date",
        "linked_order_id", "invoice_amount_pkr_million",
        "paid_amount_pkr_million", "payment_status",
    ],
    "Procurement": [
        "order_id", "budget_year", "account_code", "order_date",
        "order_value_pkr_million", "invoiced_amount_pkr_million",
        "cancelled_amount_pkr_million", "order_status",
    ],
    "Medicine_Stock": [
        "item_id", "item_name", "account_code", "stock_as_of_date",
        "unit_of_measure", "available_stock", "stock_days_remaining",
        "average_daily_consumption", "essential_item_flag",
        "unit_cost_pkr", "stock_value_pkr_million",
    ],
    "Cost_of_Other_Stores": [
        "item_id", "item_name", "account_code", "stock_as_of_date",
        "unit_of_measure", "available_stock", "stock_days_remaining",
        "average_daily_consumption", "essential_item_flag",
        "unit_cost_pkr", "stock_value_pkr_million",
    ],
    "Generator_POL": [
        "item_id", "item_name", "account_code", "stock_as_of_date",
        "unit_of_measure", "available_stock", "stock_days_remaining",
        "average_daily_consumption", "essential_item_flag",
        "unit_cost_pkr", "stock_value_pkr_million",
    ],
}

STOCK_SHEETS = ["Medicine_Stock", "Cost_of_Other_Stores", "Generator_POL"]
DEFAULT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "MEDIFUND_AI.xlsx")


# ============================================================
# SECTION 2 - LOAD DATA (Excel or CSV)
# ============================================================

def clean_frame(df):
    """Trim spaces from column names and text values."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].astype(str).str.strip().replace(
                {"nan": None, "None": None, "": None})
    return df


def load_uploaded_files(uploaded_files):
    """Read uploaded Excel / CSV files into a dict of DataFrames.

    - One .xlsx file: every sheet becomes one table.
    - CSV files named after sheets (Finance_Budget.csv etc.):
      each CSV becomes that sheet.
    - Any other single CSV: kept as an extra table for the
      Reports section (Data Explorer).
    """
    tables = {}
    for uploaded in uploaded_files:
        name = uploaded.name
        if name.lower().endswith((".xlsx", ".xls")):
            sheets = pd.read_excel(uploaded, sheet_name=None)
            for sheet_name, df in sheets.items():
                tables[str(sheet_name).strip()] = clean_frame(df)
        elif name.lower().endswith(".csv"):
            sheet_name = os.path.splitext(os.path.basename(name))[0].strip()
            tables[sheet_name] = clean_frame(pd.read_csv(uploaded))
    return tables


@st.cache_data
def load_default_file(path, modified_time, file_size):
    """Load the bundled Excel file. Cache refreshes when the file changes."""
    sheets = pd.read_excel(path, sheet_name=None)
    return {str(k).strip(): clean_frame(v) for k, v in sheets.items()}


def check_columns(tables):
    """Compare loaded sheets with the data dictionary.

    Returns a list of clear mismatch messages (empty list = all good).
    """
    problems = []
    for sheet, expected in EXPECTED_COLUMNS.items():
        if sheet not in tables:
            problems.append(f"Missing sheet: {sheet}")
            continue
        actual = list(tables[sheet].columns)
        for col in expected:
            if col not in actual:
                problems.append(f"{sheet}: missing column '{col}'")
        for col in actual:
            if col not in expected:
                problems.append(f"{sheet}: extra column '{col}' (ignored)")
    return problems


# ============================================================
# SECTION 3 - CALCULATIONS (budget alerts logic)
# ============================================================
# Exposure = paid + unpaid bills + open commitments.
# Remaining budget = revised budget - exposure.
# Used % = exposure / revised budget x 100.
# Status: Safe below 80% used, Warning 80 to below 100%,
#         Critical 100% and above. Shown with a coloured dot:
#         green Safe, orange Warning, red Critical.

STATUS_DOTS = {"Safe": "🟢", "Warning": "🟠", "Critical": "🔴",
               "Watch": "🟡", "OK": "🟢"}

def budget_status(used_percent):
    if used_percent >= 100:
        return "Critical"
    if used_percent >= 80:
        return "Warning"
    return "Safe"

def status_label(status):
    """Coloured dot + word for display. Downloads stay clean text."""
    return f"{STATUS_DOTS.get(status, '')} {status}".strip()


def stock_level(days):
    if days <= 3:
        return "Critical"
    if days <= 7:
        return "Warning"
    if days <= 14:
        return "Watch"
    return "OK"


def to_number(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)


def budget_summary(tables, budget_year, selected_heads):
    """One row per account head for the selected budget year."""
    budget = tables["Finance_Budget"]
    invoices = tables["Finance_Invoices"]
    orders = tables["Procurement"]

    budget = budget[budget["budget_year"].astype(str) == str(budget_year)]
    invoices = invoices[invoices["budget_year"].astype(str) == str(budget_year)]
    orders = orders[orders["budget_year"].astype(str) == str(budget_year)]

    rows = []
    for _, head in budget.iterrows():
        code = str(head["account_code"]).strip()
        if selected_heads is not None and code not in selected_heads:
            continue
        head_invoices = invoices[invoices["account_code"].astype(str) == code]
        head_orders = orders[orders["account_code"].astype(str) == code]

        paid = to_number(head_invoices["paid_amount_pkr_million"]).sum()
        unpaid = (to_number(head_invoices["invoice_amount_pkr_million"])
                  - to_number(head_invoices["paid_amount_pkr_million"])).sum()
        # Open commitment = order value not yet invoiced and not cancelled
        open_commitment = (
            to_number(head_orders["order_value_pkr_million"])
            - to_number(head_orders["invoiced_amount_pkr_million"])
            - to_number(head_orders["cancelled_amount_pkr_million"])
        ).clip(lower=0).sum()

        revised = float(pd.to_numeric(
            head["revised_budget_pkr_million"], errors="coerce") or 0)
        exposure = paid + unpaid + open_commitment
        used_percent = exposure / revised * 100 if revised else 0

        rows.append({
            "Account Code": code,
            "Account Head": ACCOUNT_HEADS.get(
                code, str(head["account_head_description"]).strip()),
            "Approved Budget": float(pd.to_numeric(
                head["approved_budget_pkr_million"], errors="coerce") or 0),
            "Revised Budget": revised,
            "Cash Releases": float(pd.to_numeric(
                head["cash_releases_pkr_million"], errors="coerce") or 0),
            "Paid": round(paid, 2),
            "Unpaid": round(unpaid, 2),
            "Open Commitments": round(open_commitment, 2),
            "Exposure (Used)": round(exposure, 2),
            "Remaining": round(revised - exposure, 2),
            "Used %": round(used_percent, 1),
            "Status": budget_status(used_percent),
        })
    columns = ["Account Code", "Account Head", "Approved Budget",
               "Revised Budget", "Cash Releases", "Paid", "Unpaid",
               "Open Commitments", "Exposure (Used)", "Remaining",
               "Used %", "Status"]
    return pd.DataFrame(rows, columns=columns)


def combined_stock(tables, selected_heads, essential_filter):
    """All three stock sheets in one table, filtered."""
    frames = []
    for sheet in STOCK_SHEETS:
        if sheet in tables:
            frame = tables[sheet].copy()
            frame["Source Sheet"] = sheet
            frames.append(frame)
    if not frames:
        return pd.DataFrame()
    stock = pd.concat(frames, ignore_index=True)
    stock["stock_days_remaining"] = to_number(stock["stock_days_remaining"])
    stock["average_daily_consumption"] = to_number(
        stock["average_daily_consumption"])
    stock["available_stock"] = to_number(stock["available_stock"])
    if selected_heads is not None:
        stock = stock[stock["account_code"].astype(str).isin(selected_heads)]
    if essential_filter == "Essential only":
        stock = stock[stock["essential_item_flag"].astype(str) == "Yes"]
    elif essential_filter == "Non-essential only":
        stock = stock[stock["essential_item_flag"].astype(str) != "Yes"]
    stock["Stock Level"] = stock["stock_days_remaining"].apply(stock_level)
    stock["Account Head"] = stock["account_code"].astype(str).map(
        ACCOUNT_HEADS).fillna(stock["account_code"].astype(str))
    return stock


def low_stock_alerts(stock):
    """Items with 7 days or less of stock, essential items first."""
    if stock.empty:
        return stock
    alerts = stock[stock["stock_days_remaining"] <= 7].copy()
    alerts["essential_rank"] = (
        alerts["essential_item_flag"].astype(str) != "Yes").astype(int)
    alerts = alerts.sort_values(
        ["essential_rank", "stock_days_remaining"]).drop(
        columns=["essential_rank"])
    return alerts


def unpaid_invoices(tables, budget_year, selected_heads, payment_filter):
    invoices = tables["Finance_Invoices"].copy()
    invoices = invoices[
        invoices["budget_year"].astype(str) == str(budget_year)]
    if selected_heads is not None:
        invoices = invoices[
            invoices["account_code"].astype(str).isin(selected_heads)]
    if payment_filter is not None:
        invoices = invoices[
            invoices["payment_status"].astype(str).isin(payment_filter)]
    invoices["unpaid_amount"] = (
        to_number(invoices["invoice_amount_pkr_million"])
        - to_number(invoices["paid_amount_pkr_million"]))
    return invoices[invoices["unpaid_amount"] > 0].sort_values(
        "unpaid_amount", ascending=False)


def monthly_trend(tables, budget_year, selected_heads):
    """Invoice amount and order value per month, from the real dates."""
    frames = []
    invoices = tables["Finance_Invoices"]
    invoices = invoices[
        invoices["budget_year"].astype(str) == str(budget_year)]
    if selected_heads is not None:
        invoices = invoices[
            invoices["account_code"].astype(str).isin(selected_heads)]
    if not invoices.empty:
        frame = pd.DataFrame({
            "Month": pd.to_datetime(
                invoices["invoice_date"], errors="coerce").dt.to_period("M"),
            "Amount": to_number(invoices["invoice_amount_pkr_million"]),
            "Type": "Invoices",
        })
        frames.append(frame)
    orders = tables["Procurement"]
    orders = orders[orders["budget_year"].astype(str) == str(budget_year)]
    if selected_heads is not None:
        orders = orders[orders["account_code"].astype(str).isin(selected_heads)]
    if not orders.empty:
        frame = pd.DataFrame({
            "Month": pd.to_datetime(
                orders["order_date"], errors="coerce").dt.to_period("M"),
            "Amount": to_number(orders["order_value_pkr_million"]),
            "Type": "Orders",
        })
        frames.append(frame)
    if not frames:
        return pd.DataFrame(columns=["Month", "Amount", "Type"])
    trend = pd.concat(frames).dropna(subset=["Month"])
    trend = trend.groupby(["Month", "Type"], as_index=False)["Amount"].sum()
    trend["Month"] = trend["Month"].astype(str)
    return trend.sort_values("Month")


MONTHLY_LINE_SERIES = [
    "Invoice amount", "Paid amount", "Unpaid amount",
    "Order value", "Invoiced against orders",
    "Open commitments", "Cancelled amount",
]


def monthly_line_trend(tables, budget_year, selected_heads,
                       payment_filter=None):
    """Seven monthly flow lines for the Budget section.

    Invoice lines come from Finance_Invoices by invoice month;
    order lines come from Procurement by order month. The
    budget-year and account-head filters apply to both, and
    the payment-status filter applies to the invoice lines.
    Months between the first and last dated record are kept
    (with zero where nothing happened) so every line shows
    its real up-and-down movement. All values Rs. million.
    """
    invoices = tables["Finance_Invoices"]
    invoices = invoices[
        invoices["budget_year"].astype(str) == str(budget_year)]
    if selected_heads is not None:
        invoices = invoices[
            invoices["account_code"].astype(str).isin(selected_heads)]
    if payment_filter is not None:
        invoices = invoices[
            invoices["payment_status"].astype(str).isin(payment_filter)]

    orders = tables["Procurement"]
    orders = orders[orders["budget_year"].astype(str) == str(budget_year)]
    if selected_heads is not None:
        orders = orders[
            orders["account_code"].astype(str).isin(selected_heads)]

    frames = []
    if not invoices.empty:
        invoice_amount = to_number(
            invoices["invoice_amount_pkr_million"])
        paid_amount = to_number(invoices["paid_amount_pkr_million"])
        frames.append(pd.DataFrame({
            "Month": pd.to_datetime(
                invoices["invoice_date"], errors="coerce"
            ).dt.to_period("M"),
            "Invoice amount": invoice_amount,
            "Paid amount": paid_amount,
            "Unpaid amount": invoice_amount - paid_amount,
        }))
    if not orders.empty:
        order_value = to_number(orders["order_value_pkr_million"])
        invoiced = to_number(orders["invoiced_amount_pkr_million"])
        cancelled = to_number(orders["cancelled_amount_pkr_million"])
        frames.append(pd.DataFrame({
            "Month": pd.to_datetime(
                orders["order_date"], errors="coerce"
            ).dt.to_period("M"),
            "Order value": order_value,
            "Invoiced against orders": invoiced,
            # Same definition as the budget summary: order value
            # not yet invoiced and not cancelled.
            "Open commitments": order_value - invoiced - cancelled,
            "Cancelled amount": cancelled,
        }))
    if not frames:
        return pd.DataFrame(columns=["Month"] + MONTHLY_LINE_SERIES)

    monthly = pd.concat(frames).dropna(subset=["Month"])
    if monthly.empty:
        return pd.DataFrame(columns=["Month"] + MONTHLY_LINE_SERIES)
    monthly = monthly.groupby("Month")[MONTHLY_LINE_SERIES].sum()
    # Keep every month in the range so gaps read as zero,
    # not as a jump from one active month to the next.
    full_range = pd.period_range(monthly.index.min(),
                                 monthly.index.max(), freq="M")
    monthly = monthly.reindex(full_range, fill_value=0)
    monthly.index.name = "Month"
    monthly = monthly.reset_index()
    monthly["Month"] = monthly["Month"].astype(str)
    return monthly


def yearly_budget_trend(tables, selected_heads):
    """Revised budget per account head for every budget year."""
    budget = tables["Finance_Budget"].copy()
    if selected_heads is not None:
        budget = budget[budget["account_code"].astype(str).isin(selected_heads)]
    budget["Revised Budget"] = to_number(
        budget["revised_budget_pkr_million"])
    budget["Account Head"] = budget["account_code"].astype(str).map(
        ACCOUNT_HEADS).fillna(budget["account_code"].astype(str))
    return budget.sort_values("budget_year")


def alerts_for_member5(summary, stock_alerts):
    """Alert report table (budget and low-stock alerts)."""
    rows = []
    for _, head in summary.iterrows():
        if head["Status"] != "Safe":
            rows.append({
                "Alert Type": "Budget",
                "Account Code": head["Account Code"],
                "Account Head": head["Account Head"],
                "Item": "",
                "Budget (Rs. m)": head["Revised Budget"],
                "Used (Rs. m)": head["Exposure (Used)"],
                "Remaining (Rs. m)": head["Remaining"],
                "Used %": head["Used %"],
                "Status": head["Status"],
                "Stock Days Left": "",
                "Message": (f"{head['Account Head']} budget is "
                            f"{head['Used %']}% used ({head['Status']}). "
                            f"Remaining Rs. {head['Remaining']} million."),
            })
    for _, item in stock_alerts.iterrows():
        rows.append({
            "Alert Type": "Low stock",
            "Account Code": item["account_code"],
            "Account Head": item["Account Head"],
            "Item": item["item_name"],
            "Budget (Rs. m)": "",
            "Used (Rs. m)": "",
            "Remaining (Rs. m)": "",
            "Used %": "",
            "Status": item["Stock Level"],
            "Stock Days Left": item["stock_days_remaining"],
            "Message": (f"{item['item_name']} stock will last "
                        f"{item['stock_days_remaining']} days "
                        f"({item['Stock Level']})."),
        })
    columns = ["Alert Type", "Account Code", "Account Head", "Item",
               "Budget (Rs. m)", "Used (Rs. m)", "Remaining (Rs. m)",
               "Used %", "Status", "Stock Days Left", "Message"]
    return pd.DataFrame(rows, columns=columns)


def excel_bytes(tables):
    """Whole workbook as downloadable Excel bytes."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, df in tables.items():
            df.to_excel(writer, sheet_name=str(name)[:31], index=False)
    return buffer.getvalue()


def table_excel_bytes(df, sheet_name="Sheet1"):
    """One table as downloadable Excel bytes."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=str(sheet_name)[:31], index=False)
    return buffer.getvalue()


def _cell_text(value):
    """Plain selectable text for one table cell."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        if value == int(value):
            return f"{int(value):,}"
        return f"{value:,.2f}"
    return str(value)


def _bar_cell(value, maximum, colour, label):
    """Progress bar plus its value as selectable text."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return html.escape(_cell_text(value))
    width = max(0.0, min(number, maximum)) / maximum * 100
    return (f'<span class="medifund-bar"><span style="width:{width:.1f}%;'
            f'background:{colour}"></span></span>'
            f'{html.escape(label)}')


def _sparkline(values):
    """Small inline SVG trend line (values in the tooltip)."""
    try:
        numbers = [float(v) for v in values]
    except (TypeError, ValueError):
        return html.escape(_cell_text(values))
    if not numbers:
        return ""
    low, high = min(numbers), max(numbers)
    span = (high - low) or 1
    points = " ".join(
        f"{i * 72 / max(len(numbers) - 1, 1):.1f},"
        f"{20 - (v - low) / span * 16:.1f}"
        for i, v in enumerate(numbers))
    title = html.escape(", ".join(_cell_text(v) for v in numbers))
    return (f'<svg width="76" height="24" title="{title}">'
            f'<polyline points="{points}" fill="none" '
            f'stroke="#8B8BF5" stroke-width="2"/></svg>')


def show_table(df, title, key, file_name, expanded=True):
    """Always-visible, selectable table (copy with the cursor).

    Rendered as real HTML text with user-select enabled, so
    medicine names, stock and every other cell can be
    selected and copied - Streamlit's canvas dataframe
    blocks that. Status keeps its coloured dot, "Used %"
    and "Stock Cover (days)" keep a bar plus the value as
    text, and "Trend" keeps a small sparkline. Large tables
    scroll inside their own box; the header stays fixed.
    Downloads are unchanged (the Download report buttons).
    """
    if title:
        st.markdown(f"**{title}**")
    columns = [str(c) for c in df.columns]
    head = "".join(f"<th>{html.escape(c)}</th>" for c in columns)
    rows_html = []
    for _, row in df.iterrows():
        cells = []
        for col in df.columns:
            value = row[col]
            name = str(col)
            if name in ("Status", "Stock Level"):
                text = status_label(str(value)) if _cell_text(value) else ""
                cells.append(f"<td>{html.escape(text)}</td>")
            elif name == "Used %":
                number = pd.to_numeric(value, errors="coerce")
                colour = ("#E5534B" if number >= 100 else
                          "#D29922" if number >= 80 else "#57AB5A")
                label = f"{number:.1f}%" if pd.notna(number) else ""
                cells.append(f"<td>{_bar_cell(value, 125, colour, label)}</td>")
            elif name == "Stock Cover (days)":
                number = pd.to_numeric(value, errors="coerce")
                colour = ("#E5534B" if number <= 3 else
                          "#D29922" if number <= 7 else
                          "#E3B341" if number <= 14 else "#57AB5A")
                label = f"{int(number)} days" if pd.notna(number) else ""
                cells.append(f"<td>{_bar_cell(value, 30, colour, label)}</td>")
            elif name == "Trend":
                cells.append(f"<td>{_sparkline(value)}</td>")
            else:
                text = _cell_text(value)
                wrap = ' class="wrap"' if len(text) > 60 else ""
                cells.append(f"<td{wrap}>{html.escape(text)}</td>")
        rows_html.append("<tr>" + "".join(cells) + "</tr>")
    if not rows_html:
        rows_html.append(
            f'<tr><td colspan="{max(len(columns), 1)}">'
            "No rows with the current filters.</td></tr>")
    st.markdown(
        '<div class="medifund-table-wrap">'
        f'<table class="medifund-table"><thead><tr>{head}</tr></thead>'
        f'<tbody>{"".join(rows_html)}</tbody></table></div>',
        unsafe_allow_html=True)


def all_months_amounts(tables, selected_heads):
    """Invoice + order amount for every month in the whole data.

    All budget years, from Finance_Invoices (invoice month)
    and Procurement (order month); account-head filter only.
    Empty months in the range stay zero. Returns (labels, values)
    for the Used KPI card's thin candles.
    """
    frames = []
    invoices = tables["Finance_Invoices"]
    if selected_heads is not None:
        invoices = invoices[
            invoices["account_code"].astype(str).isin(selected_heads)]
    if not invoices.empty:
        frames.append(pd.DataFrame({
            "Month": pd.to_datetime(
                invoices["invoice_date"], errors="coerce").dt.to_period("M"),
            "Amount": to_number(invoices["invoice_amount_pkr_million"]),
        }))
    orders = tables["Procurement"]
    if selected_heads is not None:
        orders = orders[
            orders["account_code"].astype(str).isin(selected_heads)]
    if not orders.empty:
        frames.append(pd.DataFrame({
            "Month": pd.to_datetime(
                orders["order_date"], errors="coerce").dt.to_period("M"),
            "Amount": to_number(orders["order_value_pkr_million"]),
        }))
    if not frames:
        return [], []
    monthly = pd.concat(frames).dropna(subset=["Month"]) \
        .groupby("Month")["Amount"].sum()
    full_range = pd.period_range(monthly.index.min(),
                                 monthly.index.max(), freq="M")
    monthly = monthly.reindex(full_range, fill_value=0)
    return [str(m) for m in monthly.index], \
        [float(v) for v in monthly.values]


def mini_chart(values, kind="line", colour="#2EBD85", labels=None):
    """Small trend chart for inside a KPI card.

    Bars are thin candles side by side in one sequence with
    only a small gap, like the reference dashboard.
    """
    values = [float(v) for v in values] or [0]
    if kind == "bar":
        fig = go.Figure(go.Bar(
            y=values, marker_color=colour, width=0.7,
            text=labels, hovertemplate="%{text}: %{y:,.2f}<extra></extra>"
            if labels else "%{y:,.2f}<extra></extra>"))
    else:
        fig = go.Figure(go.Scatter(
            y=values, mode="lines", line=dict(color=colour, width=2),
            fill="tozeroy", fillcolor="rgba(46,189,133,0.15)"))
    fig.update_layout(height=64, bargap=0.2, margin=dict(l=0, r=0, t=4, b=0),
                      xaxis=dict(visible=False), yaxis=dict(visible=False),
                      paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor="rgba(0,0,0,0)", showlegend=False)
    return fig


def slim_bars(fig, height=340):
    """Slim bars side by side in sequence, like the reference.

    Small gaps so the candles sit attached next to each other
    in one sequence, while each bar stays slim.
    """
    fig.update_traces(width=0.7)
    fig.update_layout(bargap=0.2, bargroupgap=0.08, height=height,
                      margin=dict(l=10, r=10, t=40, b=10))
    return fig


def grouped_budget_chart(chart_data, title):
    """Grouped budget bars with no overlap.

    Legend sits outside above the plot, axis titles are
    clear, categories keep their order and there are no
    annotations drawn over the bars.
    """
    fig = px.bar(chart_data, x="Account Head", y="Rs. million",
                 color="Measure", barmode="group", title=title)
    fig.update_layout(
        legend=dict(orientation="h", yanchor="bottom", y=1.02,
                    xanchor="left", x=0, title_text=""),
        xaxis_title="", yaxis_title="Rs. million",
        margin=dict(l=10, r=10, t=80, b=10), height=360,
        bargap=0.25, bargroupgap=0.08)
    fig.update_xaxes(automargin=True)
    fig.update_yaxes(automargin=True, rangemode="tozero")
    fig.update_traces(width=0.7)
    return fig


def head_yearly_values(tables, code, selected_heads):
    """Revised budget per year for one head (table sparkline)."""
    budget = tables["Finance_Budget"]
    rows = budget[budget["account_code"].astype(str) == str(code)]
    rows = rows.sort_values("budget_year")
    return [float(v) for v in to_number(
        rows["revised_budget_pkr_million"])]


def stock_projection(item, days=7):
    """Projected stock over the next days at current daily use."""
    stock_now = float(item["available_stock"])
    daily = float(item["average_daily_consumption"])
    return [max(stock_now - daily * i, 0) for i in range(days + 1)]


def report_downloads(df, label, key, file_name):
    """One 'Download report' button with Excel / CSV options.

    Clicking the button opens a small dropdown (popover)
    with two options: Excel and CSV. Used below report
    tables, never above every table.
    """
    with st.popover("Download report"):
        st.download_button(
            "Excel",
            table_excel_bytes(df, file_name),
            file_name=f"{file_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument."
                 "spreadsheetml.sheet", key=f"dl_xlsx_{key}")
        st.download_button(
            "CSV",
            df.to_csv(index=False).encode("utf-8"),
            file_name=f"{file_name}.csv", mime="text/csv",
            key=f"dl_csv_{key}")


def show_chart(fig, width="stretch"):
    """Show a chart fixed in place: no zoom, pan or toolbar.

    Scrolling with a finger or cursor over a graph must scroll
    the page, not zoom the graph or draw a selection box.
    Hover values still work.
    """
    fig.update_layout(dragmode=False)
    fig.update_xaxes(fixedrange=True)
    fig.update_yaxes(fixedrange=True)
    st.plotly_chart(
        fig, width=width,
        config={"displayModeBar": False, "scrollZoom": False,
                "doubleClick": False, "showTips": False,
                "responsive": True})


# ============================================================
# AI INTEGRATION SPACE - for Member 3
# ============================================================
# Member 3 is building the AI / RAG chatbot. It will answer
# questions from all the MEDIFUND data and compare values
# (for example budget heads, months and stock items).
# Ahmad (Member 4) only provides this space in the dashboard.
#
# MEMBER 3: plug your RAG code into ask_ai() below.
# - question: the text the user typed (str)
# - data: dict of DataFrames, one per sheet, e.g.
#   data["Finance_Budget"], data["Medicine_Stock"]
# Return the answer as text (Markdown is fine). For list or
# ranking answers, return a Markdown table.

def ask_ai(question, data):
    """External AI module: data answers, compare and prediction."""
    return medifund_ai.answer_question(question, data)


def render_ai_panel(data, section_name, budget_year, selected_heads):
    """AI panel opened from the Ask AI button (top right).

    Fixed overlay panel over the content (see the
    medifund_ai_overlay CSS): context chips, suggested
    question pills, input box, close button. The main
    content underneath does not move or reflow.
    This is the AI integration space for Member 3.
    """
    head_label = ", ".join(selected_heads) if selected_heads else "No heads selected"
    title_col, close_col = st.columns([5, 1])
    with title_col:
        st.markdown("### ✨ Ask AI")
    with close_col:
        if st.button("✕", key="ai_close_button"):
            st.session_state["ai_panel_open"] = False
            st.rerun()
    st.caption(f"{section_name} page · {budget_year} · {head_label}")
    st.write("Ask about this page. Answers will use the same "
             "MEDIFUND data and your current filters.")
    suggested_questions = [
        "Which medicine is used the most?",
        "Which account head is over budget?",
        "Compare budget use of all account heads",
        "Which essential items run out first?",
    ]
    for question_text in suggested_questions:
        if st.button(question_text, key=f"ai_suggested_{question_text}"):
            st.session_state["ai_answer"] = ask_ai(question_text, data)
            st.session_state["ai_question"] = question_text
    question = st.text_input(
        "Ask about this view", key="ai_question_input",
        placeholder="Ask about this view", label_visibility="collapsed")
    if st.button("Ask AI", key="ai_ask_button") and question:
        st.session_state["ai_answer"] = ask_ai(question, data)
        st.session_state["ai_question"] = question
    if st.session_state.get("ai_answer"):
        st.markdown(f"**Q:** {st.session_state['ai_question']}")
        st.markdown(st.session_state["ai_answer"])


# ============================================================
# SECTION 4 - MENU OVERLAY (sections menu + filters)
# ============================================================
# Custom overlay panel like Ask AI. The native Streamlit
# sidebar is hidden and not used, so open/close always works
# and the main content never shifts. Control values are kept
# in plain session_state keys (menu_*) so they persist while
# the menu is closed and its widgets are not rendered.

class StoredUpload(io.BytesIO):
    """Uploaded file kept in session_state as bytes + name."""
    def __init__(self, name, data):
        super().__init__(data)
        self.name = name


for _key, _default in [
        ("menu_open", False), ("menu_section", "Overview"),
        ("menu_budget_year", None), ("menu_head_labels", None),
        ("menu_payment_statuses", None),
        ("menu_essential", "All items"), ("uploaded_data", None)]:
    if _key not in st.session_state:
        st.session_state[_key] = _default


def load_current_tables():
    """Tables from the stored upload, else the bundled file."""
    stored = st.session_state.get("uploaded_data")
    if stored:
        files = [StoredUpload(name, data) for name, data in stored]
        return (load_uploaded_files(files),
                "Uploaded file(s): " + ", ".join(n for n, _ in stored))
    if os.path.exists(DEFAULT_FILE):
        stat = os.stat(DEFAULT_FILE)
        return (load_default_file(DEFAULT_FILE, stat.st_mtime,
                                  stat.st_size),
                "Bundled file: MEDIFUND_AI.xlsx")
    return {}, "No data file found"


tables, data_source = load_current_tables()

# Header row: Menu button top-left, title, Ask AI top-right.
menu_col, title_col, ai_col = st.columns([1, 6, 1])
with menu_col:
    if st.button("☰ Menu", key="btn_menu"):
        st.session_state["menu_open"] = not st.session_state["menu_open"]
with title_col:
    st.title("MEDIFUND AI")
with ai_col:
    if st.button("✨ Ask AI", key="btn_ask_ai"):
        st.session_state["ai_panel_open"] = not st.session_state.get(
            "ai_panel_open", False)


def menu_controls(tables, data_source):
    """Render menu + filters inside the overlay; return values."""
    head_col, close_col = st.columns([5, 1])
    with head_col:
        st.markdown("### MEDIFUND AI")
    with close_col:
        if st.button("✕", key="menu_close_button"):
            st.session_state["menu_open"] = False
            st.rerun()
    st.caption("Hospital budget and stock dashboard (sample data)")
    sections = ["Overview", "Departments", "Budget", "Reports"]
    section = st.radio(
        "Sections", sections,
        index=sections.index(st.session_state["menu_section"])
        if st.session_state["menu_section"] in sections else 0,
        key="section_radio")
    st.session_state["menu_section"] = section

    st.header("Data file")
    uploaded_files = st.file_uploader(
        "Upload Excel or CSV data",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="menu_uploader",
        help="One Excel file with all sheets, or CSV files named "
             "after the sheets, for example Finance_Budget.csv.")
    if uploaded_files:
        st.session_state["uploaded_data"] = [
            (f.name, f.getvalue()) for f in uploaded_files]
        tables, data_source = load_current_tables()
    st.caption(data_source)
    if st.session_state.get("uploaded_data"):
        if st.button("Use bundled MEDIFUND_AI.xlsx",
                     key="menu_clear_upload"):
            st.session_state["uploaded_data"] = None
            st.rerun()

    problems = check_columns(tables)
    ready = not [p for p in problems
                 if p.startswith("Missing sheet")] and all(
                     sheet in tables for sheet in EXPECTED_COLUMNS)
    budget_year, selected_heads = None, []
    payment_filter, essential_filter = [], "All items"
    if ready:
        st.header("Filters")
        years = sorted(tables["Finance_Budget"]["budget_year"]
                       .astype(str).unique())
        saved_year = st.session_state["menu_budget_year"]
        budget_year = st.selectbox(
            "Budget year", years,
            index=years.index(saved_year) if saved_year in years
            else len(years) - 1, key="menu_year_widget")
        st.session_state["menu_budget_year"] = budget_year
        head_options = {f"{code} - {name}": code
                        for code, name in ACCOUNT_HEADS.items()}
        saved_heads = st.session_state["menu_head_labels"]
        chosen = st.multiselect(
            "Account heads", list(head_options),
            default=[h for h in saved_heads if h in head_options]
            if saved_heads is not None else list(head_options),
            key="menu_heads_widget")
        st.session_state["menu_head_labels"] = chosen
        selected_heads = [head_options[label] for label in chosen]
        statuses = sorted(tables["Finance_Invoices"]
                          ["payment_status"].dropna()
                          .astype(str).unique())
        saved_statuses = st.session_state["menu_payment_statuses"]
        payment_filter = st.multiselect(
            "Payment status", statuses,
            default=[x for x in saved_statuses if x in statuses]
            if saved_statuses is not None else statuses,
            key="menu_status_widget")
        st.session_state["menu_payment_statuses"] = payment_filter
        essential_options = ["All items", "Essential only",
                             "Non-essential only"]
        saved_essential = st.session_state["menu_essential"]
        essential_filter = st.selectbox(
            "Stock items", essential_options,
            index=essential_options.index(saved_essential)
            if saved_essential in essential_options else 0,
            key="menu_essential_widget")
        st.session_state["menu_essential"] = essential_filter
    return (section, tables, data_source, budget_year,
            selected_heads, payment_filter, essential_filter)


if st.session_state["menu_open"]:
    with st.container(key="medifund_menu_overlay"):
        (section, tables, data_source, budget_year, selected_heads,
         payment_filter, essential_filter) = menu_controls(
             tables, data_source)
else:
    # Menu closed: use the saved values, validated against data.
    section = st.session_state["menu_section"]
    budget_year, selected_heads = None, []
    payment_filter = []
    essential_filter = st.session_state["menu_essential"]
    _problems = check_columns(tables)
    if not [p for p in _problems if p.startswith("Missing sheet")] \
            and all(sheet in tables for sheet in EXPECTED_COLUMNS):
        years = sorted(tables["Finance_Budget"]["budget_year"]
                       .astype(str).unique())
        saved_year = st.session_state["menu_budget_year"]
        budget_year = saved_year if saved_year in years else years[-1]
        head_options = {f"{code} - {name}": code
                        for code, name in ACCOUNT_HEADS.items()}
        saved_heads = st.session_state["menu_head_labels"]
        chosen = ([h for h in saved_heads if h in head_options]
                  if saved_heads is not None else list(head_options))
        selected_heads = [head_options[label] for label in chosen]
        statuses = sorted(tables["Finance_Invoices"]
                          ["payment_status"].dropna()
                          .astype(str).unique())
        saved_statuses = st.session_state["menu_payment_statuses"]
        payment_filter = ([x for x in saved_statuses if x in statuses]
                          if saved_statuses is not None else statuses)

problems = check_columns(tables)
missing_sheets = [p for p in problems if p.startswith("Missing sheet")]
data_ready = not missing_sheets and all(
    sheet in tables for sheet in EXPECTED_COLUMNS)

# ============================================================
# SECTION 5 - MAIN SCREEN
# ============================================================

st.caption(
    "Budget alerts and stock alerts for hospital management. "
    "Amounts are in Rs. million. Sample data - the system only "
    "alerts, management makes the final decision.")

if problems:
    with st.expander("Data check: sheet and column names", expanded=not data_ready):
        st.write("The data dictionary expects fixed sheet and column "
                 "names. These do not match:")
        for problem in problems:
            st.write("- " + problem)

if not data_ready:
    st.warning(
        "The MEDIFUND sheets were not found in this data, so budget "
        "and stock charts cannot be calculated. Upload the Excel file "
        "with sheets Finance_Budget, Finance_Invoices, Procurement, "
        "Medicine_Stock, Cost_of_Other_Stores and Generator_POL, or "
        "CSV files named after those sheets. The uploaded tables are "
        "shown below.")
    for name, df in tables.items():
        st.subheader(str(name))
        show_table(df, str(name), f"raw_{name}", str(name))
    st.stop()

summary = budget_summary(tables, budget_year, selected_heads)
stock = combined_stock(tables, selected_heads, essential_filter)
stock_alerts = low_stock_alerts(stock)
unpaid = unpaid_invoices(
    tables, budget_year, selected_heads, payment_filter)
member5 = alerts_for_member5(summary, stock_alerts)
welfare_alerts = welfare_engine.get_patient_welfare_alerts(
    stock, summary)

# Main screen always keeps the full width. The Ask AI panel
# is a fixed overlay on top of it (rendered at the end), so
# opening or closing it never shifts or mixes the content.
main_col = st.container()


def render_alerts_block(key_prefix):
    """Full alerts content: budget, low-stock, unpaid, alert report.

    Shown at the end of Overview. Clicking the Active Alerts
    KPI card scrolls straight to it.
    """
    st.subheader("Budget alerts")
    st.write("🟢 Safe below 80% used, 🟠 Warning 80 to below 100%, "
             "🔴 Critical 100% and above.")
    show_table(
        summary[["Account Code", "Account Head", "Revised Budget",
                 "Exposure (Used)", "Remaining", "Used %", "Status"]],
        "", f"{key_prefix}_budget", "budget_alerts")
    fig = px.bar(summary, x="Account Head", y="Used %",
                 title="Used percent by account head", text="Status")
    fig.add_hline(y=80, line_dash="dash")
    fig.add_hline(y=100, line_dash="dash")
    fig.update_traces(textposition="outside", cliponaxis=False)
    fig.update_yaxes(range=[0, 145], title="Used %")
    fig.update_xaxes(title="", automargin=True)
    show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")

    st.subheader("Low-stock alerts")
    st.write("Items with 7 days or less of stock. Essential items "
             "are listed first. Critical is 3 days or less, "
             "Warning is 4 to 7 days.")
    if stock_alerts.empty:
        st.write("No low-stock alerts with the current filters.")
    else:
        alerts_table = stock_alerts.copy()
        alerts_table["Stock Cover (days)"] = alerts_table[
            "stock_days_remaining"]
        alerts_table["Trend"] = [stock_projection(item)
                                 for _, item in alerts_table.iterrows()]
        show_table(
            alerts_table[["item_id", "item_name", "Account Head",
                          "available_stock", "Stock Cover (days)",
                          "average_daily_consumption",
                          "essential_item_flag", "Trend",
                          "Stock Level"]],
            "", f"{key_prefix}_stock",
            "low_stock_alerts")
        fig = px.bar(
            stock_alerts.head(15), x="stock_days_remaining",
            y="item_name", orientation="h",
            title="Lowest stock items (days remaining)")
        fig.update_layout(yaxis={"categoryorder": "total descending"})
        show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")

    st.subheader("Unpaid invoices")
    if unpaid.empty:
        st.write("No unpaid invoices with the current filters.")
    else:
        show_table(
            unpaid[["invoice_id", "account_code", "invoice_date",
                    "invoice_amount_pkr_million",
                    "paid_amount_pkr_million", "unpaid_amount",
                    "payment_status"]],
            "", f"{key_prefix}_unpaid",
            "unpaid_invoices")

    st.subheader("Alert Report")
    show_table(member5, "",
               f"{key_prefix}_member5", "alert_report")
    report_downloads(member5, "Download report",
                     f"{key_prefix}_member5", "alert_report")

    st.subheader("Patient Welfare Alerts")
    st.write("Essential items with 3 days or less of stock, "
             "with priority and recommendation based on the "
             "budget position. Management makes the final "
             "decision.")
    if welfare_alerts.empty:
        st.write("No patient welfare alerts with the current "
                 "filters.")
    else:
        show_table(welfare_alerts, "",
                   f"{key_prefix}_welfare",
                   "patient_welfare_alerts")
        report_downloads(welfare_alerts, "Download report",
                         f"{key_prefix}_welfare",
                         "patient_welfare_alerts")

with main_col:
    # ---------------- Overview ----------------
    if section == "Overview":
        st.header(f"Overview - {budget_year}")

        # Overall budget KPI cards, like the reference dashboard:
        # label, big value, small comparison line, mini trend chart.
        budget_alert_count = int((summary["Status"] != "Safe").sum()) \
            if not summary.empty else 0
        active_alerts = budget_alert_count + len(stock_alerts)
        yearly_all = yearly_budget_trend(tables, selected_heads)
        yearly_totals = yearly_all.groupby("budget_year")[
            "Revised Budget"].sum().sort_index()
        # Used card candles: every month in the whole data
        # (invoices + orders), so many thin bars in sequence.
        month_labels, month_values = all_months_amounts(
            tables, selected_heads)
        remaining_by_year = []
        for year in sorted(tables["Finance_Budget"]["budget_year"]
                           .astype(str).unique()):
            year_summary = budget_summary(tables, year, selected_heads)
            remaining_by_year.append(
                float(year_summary["Remaining"].sum())
                if not year_summary.empty else 0)
        total_budget = float(summary["Revised Budget"].sum())
        total_used = float(summary["Exposure (Used)"].sum())
        total_remaining = float(summary["Remaining"].sum())
        used_pct_total = total_used / total_budget * 100 if total_budget else 0
        prev_budget = float(yearly_totals.iloc[-2]) \
            if len(yearly_totals) > 1 else total_budget
        budget_change = (total_budget - prev_budget) / prev_budget * 100 \
            if prev_budget else 0
        # Alerts card candles: how many stock items sit at each
        # exact stock-days value (1, 2, 3 ... days), from the
        # real stock sheets - many thin bars, not just 4 levels.
        if not stock.empty:
            day_counts = to_number(
                stock["stock_days_remaining"]).value_counts().sort_index()
            day_labels = [f"{int(d)} days" for d in day_counts.index]
            day_values = [float(v) for v in day_counts.values]
        else:
            day_labels, day_values = [], []
        kpi1, kpi2, kpi3, kpi4 = st.columns([1, 1, 1, 1], gap="medium")
        with kpi1:
            with st.container(border=True):
                st.metric("Total Budget", f"Rs. {total_budget:,.2f} m")
                st.caption(f"{budget_change:+.1f}% vs previous budget year")
                show_chart(mini_chart(list(yearly_totals.values)),
                                width="stretch")
        with kpi2:
            with st.container(border=True):
                st.metric("Used (Exposure)", f"Rs. {total_used:,.2f} m")
                st.caption(f"{used_pct_total:.1f}% of total budget used")
                show_chart(mini_chart(month_values, kind="bar",
                                           colour="#E5534B",
                                           labels=month_labels),
                                width="stretch")
        with kpi3:
            with st.container(border=True):
                st.metric("Remaining", f"Rs. {total_remaining:,.2f} m")
                st.caption(f"{100 - used_pct_total:.1f}% of budget remaining")
                show_chart(mini_chart(remaining_by_year,
                                           colour="#57AB5A"),
                                width="stretch")
        with kpi4:
            with st.container(border=True):
                # Simple KPI card like the others, just clickable:
                # clicking it scrolls to the alerts block at the
                # end of this Overview page. No extra button text.
                st.markdown(
                    '<a href="#medifund-alerts-block" '
                    'onclick="var el=document.getElementById('
                    "'medifund-alerts-block');if(el){el.scrollIntoView("
                    "{behavior:'smooth'});return false;}\" "
                    'style="display:block;text-decoration:none;'
                    'color:inherit;cursor:pointer">'
                    '<div style="font-size:0.875rem">Active Alerts</div>'
                    f'<div style="font-size:2.25rem;line-height:1.2">'
                    f'{active_alerts}</div></a>',
                    unsafe_allow_html=True)
                st.caption(f"{budget_alert_count} budget, "
                           f"{len(stock_alerts)} low-stock alerts")
                show_chart(mini_chart(
                    day_values, kind="bar", colour="#D29922",
                    labels=day_labels), width="stretch")

        st.subheader("Budget by account head")
        overview_table = summary.copy()
        overview_table["Trend"] = [
            head_yearly_values(tables, code, selected_heads)
            for code in overview_table["Account Code"]]
        show_table(overview_table, "", "overview_summary",
                   "budget_by_account_head")

        left, right = st.columns(2)
        with left:
            st.subheader("Budget vs used")
            chart_data = summary.melt(
                id_vars=["Account Head"],
                value_vars=["Revised Budget", "Exposure (Used)"],
                var_name="Measure", value_name="Rs. million")
            fig = grouped_budget_chart(
                chart_data, "Revised budget vs exposure (used)")
            show_chart(fig, width="stretch")
        with right:
            st.subheader("Used percent by account head")
            fig = px.bar(summary, x="Account Head", y="Used %",
                         title="Exposure as percent of revised budget",
                         text="Status")
            fig.add_hline(y=80, line_dash="dash")
            fig.add_hline(y=100, line_dash="dash")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_yaxes(range=[0, 145], title="Used %")
            fig.update_xaxes(title="", automargin=True)
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")

        left, right = st.columns(2)
        with left:
            st.subheader("Budget by account head")
            fig = px.pie(summary, names="Account Head",
                         values="Revised Budget", hole=0.62,
                         title="Revised budget share (Rs. million)")
            fig.add_annotation(text=f"Rs. {total_budget:,.0f} m",
                               showarrow=False, font_size=18)
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
        with right:
            st.subheader("Top items by daily use")
            top_items = stock.sort_values(
                "average_daily_consumption", ascending=False).head(10).copy()
            top_items["Stock Cover (days)"] = top_items[
                "stock_days_remaining"]
            top_items["Trend"] = [stock_projection(item)
                                  for _, item in top_items.iterrows()]
            show_table(top_items[["item_name", "Account Head",
                                  "average_daily_consumption",
                                  "Stock Cover (days)", "Trend",
                                  "Stock Level"]],
                       "", "overview_top_items", "top_items")

        left, right = st.columns(2)
        with left:
            st.subheader("Budget trend by account head")
            fig = px.area(yearly_all, x="budget_year", y="Revised Budget",
                          color="Account Head",
                          title="Revised budget by year, stacked by head "
                                "(Rs. million)")
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
        with right:
            st.subheader("Budget bridge")
            fig = go.Figure(go.Waterfall(
                x=["Budget", "Paid", "Unpaid", "Open commitments",
                   "Remaining"],
                y=[total_budget, -float(summary["Paid"].sum()),
                   -float(summary["Unpaid"].sum()),
                   -float(summary["Open Commitments"].sum()),
                   total_remaining],
                measure=["absolute", "relative", "relative", "relative",
                         "total"]))
            fig.update_layout(title="From budget to remaining (Rs. million)")
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")

        st.subheader("Monthly invoices and orders")
        trend = monthly_trend(tables, budget_year, selected_heads)
        if trend.empty:
            st.write("No dated invoices or orders for this selection.")
        else:
            fig = px.line(trend, x="Month", y="Amount", color="Type",
                          markers=True,
                          title="Invoice amount and order value per month "
                                "(Rs. million)")
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
            show_table(trend, "Monthly invoices and orders data",
                       "overview_trend", "monthly_trend", expanded=False)

        st.subheader("Spending by account head and month")
        heat_frames = []
        for sheet, date_col, amount_col in (
                ("Finance_Invoices", "invoice_date",
                 "invoice_amount_pkr_million"),
                ("Procurement", "order_date", "order_value_pkr_million")):
            frame = tables[sheet]
            frame = frame[frame["budget_year"].astype(str)
                          == str(budget_year)]
            if selected_heads is not None:
                frame = frame[frame["account_code"].astype(str)
                              .isin(selected_heads)]
            if not frame.empty:
                heat_frames.append(pd.DataFrame({
                    "Month": pd.to_datetime(frame[date_col],
                                            errors="coerce")
                    .dt.strftime("%Y-%m"),
                    "Account Head": frame["account_code"].astype(str).map(
                        ACCOUNT_HEADS),
                    "Amount": to_number(frame[amount_col])}))
        if heat_frames:
            heat = pd.concat(heat_frames).dropna().groupby(
                ["Account Head", "Month"], as_index=False)["Amount"].sum()
            heat_pivot = heat.pivot(index="Account Head", columns="Month",
                                    values="Amount").fillna(0)
            fig = px.imshow(heat_pivot, text_auto=".1f",
                            title="Invoice and order amount by head and "
                                  "month (Rs. million)",
                            labels=dict(color="Rs. million"))
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")

        left, right = st.columns(2)
        with left:
            st.subheader("Stock risk")
            fig = px.scatter(
                stock, x="stock_days_remaining",
                y="average_daily_consumption", size="available_stock",
                color="Account Head", hover_name="item_name",
                title="Days of stock left vs daily use "
                      "(bubble size = stock on hand)",
                labels={"stock_days_remaining": "Stock days remaining",
                        "average_daily_consumption":
                        "Average daily consumption"})
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
        with right:
            st.subheader("Running out soonest")
            soonest = stock.sort_values("stock_days_remaining").head(10).copy()
            soonest["Stock Cover (days)"] = soonest["stock_days_remaining"]
            show_table(soonest[["item_name", "Account Head",
                                "Stock Cover (days)", "Stock Level"]],
                       "", "overview_soonest", "running_out_soonest")

        st.subheader("Alert summary")
        budget_alerts = summary[summary["Status"] != "Safe"]
        if budget_alerts.empty:
            st.write("Budget alerts: none. Every account head is Safe.")
        else:
            for _, head in budget_alerts.iterrows():
                st.write(
                    f"- Budget alert: {head['Account Head']} "
                    f"({head['Account Code']}) is {head['Used %']}% used - "
                    f"Status {head['Status']}, remaining "
                    f"Rs. {head['Remaining']} million.")
        st.write(f"- Low-stock alerts: {len(stock_alerts)} item(s) with "
                 f"7 days or less of stock (essential items first, "
                 f"full list at the end of this page).")
        st.write(f"- Unpaid invoices: {len(unpaid)} invoice(s) with a "
                 f"balance of Rs. {round(unpaid['unpaid_amount'].sum(), 2) if not unpaid.empty else 0} million.")

        # Full alerts at the end of Overview.
        # The Active Alerts KPI card above scrolls straight here.
        st.markdown('<div id="medifund-alerts-block"></div>',
                    unsafe_allow_html=True)
        st.header("Alerts")
        render_alerts_block("overview_alerts")

    # ---------------- Departments ----------------
    elif section == "Departments":
        st.header(f"Departments - {budget_year}")
        for code, name in ACCOUNT_HEADS.items():
            if selected_heads is not None and code not in selected_heads:
                continue
            st.subheader(f"{code} - {name}")
            head_row = summary[summary["Account Code"] == code]
            if not head_row.empty:
                show_table(head_row, f"{name} budget",
                           f"dept_budget_{code}", f"budget_{code}")
            head_stock = stock[stock["account_code"].astype(str) == code]
            if head_stock.empty:
                st.write("No stock items for this department "
                         "with the current filters.")
                continue
            left, right = st.columns(2)
            with left:
                top_used = head_stock.sort_values(
                    "average_daily_consumption", ascending=False).head(10)
                fig = px.bar(
                    top_used, x="average_daily_consumption", y="item_name",
                    orientation="h",
                    title="Most used items (average daily consumption)")
                fig.update_layout(yaxis={"categoryorder": "total ascending"})
                show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
            with right:
                level_counts = head_stock["Stock Level"].value_counts()
                level_data = pd.DataFrame({
                    "Stock Level": level_counts.index,
                    "Items": level_counts.values})
                fig = px.bar(level_data, x="Stock Level", y="Items",
                             title="Items by stock level "
                                   "(Critical, Warning, Watch, OK)")
                show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
            dept_table = head_stock.copy()
            dept_table["Stock Cover (days)"] = dept_table[
                "stock_days_remaining"]
            dept_table["Trend"] = [stock_projection(item)
                                   for _, item in dept_table.iterrows()]
            show_table(
                dept_table[["item_id", "item_name", "unit_of_measure",
                            "available_stock", "Stock Cover (days)",
                            "average_daily_consumption",
                            "essential_item_flag", "Trend", "Stock Level"]],
                f"{name} stock", f"dept_stock_{code}", f"stock_{code}")

    # ---------------- Budget ----------------
    elif section == "Budget":
        st.header(f"Budget - {budget_year}")

        st.subheader("Budget vs exposure")
        chart_data = summary.melt(
            id_vars=["Account Head"],
            value_vars=["Approved Budget", "Revised Budget",
                        "Cash Releases", "Exposure (Used)"],
            var_name="Measure", value_name="Rs. million")
        fig = grouped_budget_chart(
            chart_data,
            "Approved, revised, cash released and exposure")
        show_chart(fig, width="stretch")
        show_table(summary, "", "budget_summary",
                   "budget_summary")

        st.subheader("Yearly budget trend")
        yearly = yearly_budget_trend(tables, selected_heads)
        fig = px.line(yearly, x="budget_year", y="Revised Budget",
                      color="Account Head", markers=True,
                      title="Revised budget by year and account head "
                            "(Rs. million)")
        show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
        show_table(yearly, "Yearly budget trend data", "budget_yearly",
                   "yearly_budget_trend", expanded=False)

        st.subheader("Monthly invoices and orders")
        st.caption(
            "Seven monthly lines from the invoice and procurement "
            "data. Months with no activity show as zero.")
        trend = monthly_line_trend(tables, budget_year, selected_heads,
                                   payment_filter)
        if trend.empty:
            st.write("No dated invoices or orders for this selection.")
        else:
            long_trend = trend.melt(
                id_vars="Month", value_vars=MONTHLY_LINE_SERIES,
                var_name="Measure", value_name="Rs. million")
            fig = px.line(
                long_trend, x="Month", y="Rs. million",
                color="Measure", markers=True,
                category_orders={"Measure": MONTHLY_LINE_SERIES},
                title="Monthly invoices, payments and orders "
                      "(Rs. million)")
            fig.update_traces(
                line=dict(width=2.5), marker=dict(size=7),
                hovertemplate="%{x}<br>%{fullData.name}: "
                              "%{y:,.2f} Rs. million<extra></extra>")
            fig.update_layout(
                legend=dict(orientation="h", yanchor="bottom", y=1.02,
                            xanchor="left", x=0, title_text=""),
                xaxis_title="Month", yaxis_title="Rs. million",
                margin=dict(l=10, r=10, t=90, b=10), height=420,
                hovermode="x unified")
            fig.update_xaxes(automargin=True, type="category")
            fig.update_yaxes(automargin=True)
            show_chart(fig, width="stretch")
            show_table(trend, "Monthly invoices and orders data",
                       "budget_trend", "monthly_trend", expanded=False)

    # ---------------- Reports ----------------
    elif section == "Reports":
        st.header(f"Reports - {budget_year}")

        st.subheader("Budget summary")
        show_table(summary, "", "report_summary", "budget_summary")
        report_downloads(summary, "Download budget summary",
                         "report_summary", "budget_summary")

        st.subheader("Alert Report")
        st.write("Budget and low-stock alerts for patient welfare "
                 "recommendations.")
        show_table(member5, "", "report_member5", "alert_report")
        report_downloads(member5, "Download report",
                         "report_member5", "alert_report")

        st.subheader("Data explorer")
        st.write("Every table in the loaded data file. Pick a sheet to "
                 "see its table and a chart of a numeric column.")
        sheet_name = st.selectbox("Sheet", list(tables.keys()))
        sheet_df = tables[sheet_name]
        show_table(sheet_df, str(sheet_name), f"explorer_{sheet_name}",
                   str(sheet_name))
        report_downloads(sheet_df, f"Download {sheet_name}",
                         f"explorer_{sheet_name}", str(sheet_name))
        numeric_cols = sheet_df.select_dtypes(include="number").columns.tolist()
        if numeric_cols:
            column = st.selectbox("Numeric column for chart", numeric_cols)
            fig = px.histogram(sheet_df, x=column,
                               title=f"Distribution of {column}")
            show_chart(slim_bars(fig) if fig.data and fig.data[0].type == "bar" else fig, width="stretch")
        st.subheader("Whole data file")
        st.write("Download every sheet together as one Excel workbook, "
                 "or the alert report as CSV.")
        with st.popover("Download report"):
            st.download_button(
                "Excel",
                excel_bytes(tables),
                file_name="MEDIFUND_AI_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument."
                     "spreadsheetml.sheet", key="dl_whole_xlsx")
            st.download_button(
                "CSV",
                member5.to_csv(index=False).encode("utf-8"),
                file_name="alert_report.csv", mime="text/csv",
                key="dl_whole_csv")


# Ask AI overlay panel: fixed over the content, rendered last.
# The main content above keeps its full width either way.
if st.session_state.get("ai_panel_open"):
    with st.container(key="medifund_ai_overlay"):
        render_ai_panel(tables, section, budget_year, selected_heads)
