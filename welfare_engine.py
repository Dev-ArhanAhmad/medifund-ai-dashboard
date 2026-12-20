# MEDIFUND AI - Patient Welfare Engine
# -------------------------------------
# Member 5 module: Patient Welfare Checks + Recommendations.
#
# The dashboard keeps its layout and design. It passes the
# already-loaded, already-filtered stock table and budget
# summary to get_patient_welfare_alerts(), so uploaded data
# and menu filters work exactly like the rest of the app.
#
# Alert rules:
# - Essential item with stock for 3 days or less.
# - Budget status: 0 to below 80% Safe, 80 to below 100%
#   Warning, 100% and above Critical.
# - Priority and recommendation combine the low stock with
#   the budget position of the item's account head.
#
# The system only alerts and recommends. Management makes
# the final decision. No order or payment is placed here.

import pandas as pd

COLUMNS = [
    "Priority", "Account Head", "Item ID", "Item",
    "Available Stock", "Unit", "Daily Use", "Stock Days Left",
    "Budget Used %", "Budget Status", "Remaining Budget (Rs. m)",
    "Recommendation",
]


def _number(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)


def _budget_lookup(budget_summary_df):
    """Map account code to (used percent, remaining Rs. million).

    Accepts the dashboard summary columns (Account Code,
    Used %, Remaining) and the original Member 5 columns
    (account_code, exposure_pct, remaining_budget).
    """
    lookup = {}
    if budget_summary_df is None or budget_summary_df.empty:
        return lookup
    frame = budget_summary_df
    code_col = ("Account Code" if "Account Code" in frame
                else "account_code")
    pct_col = "Used %" if "Used %" in frame else "exposure_pct"
    remaining_col = ("Remaining" if "Remaining" in frame
                     else "remaining_budget")
    for _, row in frame.iterrows():
        lookup[str(row[code_col]).strip()] = (
            float(pd.to_numeric(row[pct_col], errors="coerce") or 0),
            float(pd.to_numeric(row[remaining_col],
                                errors="coerce") or 0),
        )
    return lookup


def _budget_status(used_percent):
    if used_percent >= 100:
        return "🔴 Critical"
    if used_percent >= 80:
        return "🟠 Warning"
    return "🟢 Safe"


def get_patient_welfare_alerts(stock_df, budget_summary_df,
                               threshold_days=3):
    """Essential items running out, with priority + recommendation.

    stock_df: combined stock table from the dashboard (all
    three stock sheets, menu filters already applied).
    budget_summary_df: one row per account head for the
    selected budget year.
    Returns a DataFrame sorted by stock days left, then by
    budget used percent (tightest budget first).
    """
    if stock_df is None or stock_df.empty:
        return pd.DataFrame(columns=COLUMNS)

    stock = stock_df.copy()
    stock["available_stock"] = _number(stock["available_stock"])
    stock["average_daily_consumption"] = _number(
        stock["average_daily_consumption"])
    # Recalculate stock days from stock and daily use so the
    # welfare check never depends on a stale stored value.
    daily = stock["average_daily_consumption"].replace(0, pd.NA)
    stock["stock_days_left"] = (
        stock["available_stock"] / daily).astype(float).round(2)

    critical = stock[
        (stock["essential_item_flag"].astype(str).str.lower()
         == "yes")
        & (stock["stock_days_left"] <= threshold_days)
    ].copy()
    if critical.empty:
        return pd.DataFrame(columns=COLUMNS)

    budget = _budget_lookup(budget_summary_df)
    rows = []
    for _, item in critical.iterrows():
        code = str(item["account_code"]).strip()
        used_percent, remaining = budget.get(code, (0.0, 0.0))
        available = float(item["available_stock"])
        unit = str(item.get("unit_of_measure", "")).strip()
        if used_percent >= 100:
            priority = "🔴 CRITICAL"
            recommendation = (
                f"Verify physical stock ({available:g} {unit}) "
                f"immediately; expedite pending orders; request "
                f"emergency funds (budget is Critical at "
                f"{used_percent:.1f}% used).")
        elif used_percent >= 80:
            priority = "🟠 HIGH WARNING"
            recommendation = (
                f"Verify stock ({available:g} {unit}) and pending "
                f"deliveries; prioritise an essential purchase "
                f"order within the remaining Rs. {remaining:.2f} "
                f"million (budget is Warning at "
                f"{used_percent:.1f}% used).")
        else:
            priority = "🟡 URGENT REPLENISHMENT"
            recommendation = (
                f"Verify physical stock and pending deliveries; "
                f"issue an urgent replenishment purchase order "
                f"(budget is Safe at {used_percent:.1f}% used, "
                f"Rs. {remaining:.2f} million available).")
        rows.append({
            "Priority": priority,
            "Account Head": str(item.get(
                "Account Head", code)),
            "Item ID": str(item.get("item_id", "")),
            "Item": str(item.get("item_name", "")),
            "Available Stock": available,
            "Unit": unit,
            "Daily Use": float(item["average_daily_consumption"]),
            "Stock Days Left": float(item["stock_days_left"]),
            "Budget Used %": round(used_percent, 1),
            "Budget Status": _budget_status(used_percent),
            "Remaining Budget (Rs. m)": round(remaining, 2),
            "Recommendation": recommendation,
        })

    alerts = pd.DataFrame(rows, columns=COLUMNS)
    return alerts.sort_values(
        by=["Stock Days Left", "Budget Used %"],
        ascending=[True, False]).reset_index(drop=True)


if __name__ == "__main__":
    # Standalone check with the bundled sample data.
    tables = pd.read_excel("MEDIFUND_AI.xlsx", sheet_name=None)
    frames = []
    heads = {"Medicine_Stock": "Drugs & Medicines",
             "Generator_POL": "Generator POL",
             "Cost_of_Other_Stores": "Cost of Other Stores"}
    for sheet, head in heads.items():
        frame = tables[sheet].copy()
        frame["Account Head"] = head
        frames.append(frame)
    test_budget = pd.DataFrame({
        "account_code": ["A03927", "A03305", "A03942"],
        "exposure_pct": [49.9, 125.0, 98.3],
        "remaining_budget": [731.75, -0.50, 0.50],
    })
    result = get_patient_welfare_alerts(
        pd.concat(frames, ignore_index=True), test_budget)
    print(f"Total patient welfare alerts: {len(result)}\n")
    print(result[["Priority", "Item", "Stock Days Left",
                  "Budget Status"]].to_string(index=False))
