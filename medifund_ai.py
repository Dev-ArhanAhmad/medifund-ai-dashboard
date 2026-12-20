# MEDIFUND AI - External AI Assistant Module
# ------------------------------------------
# Offline, rule-based retrieval over the MEDIFUND data.
# No API key and no internet are needed.
#
# The dashboard (medifund-main.py) keeps its layout and design.
# It only calls:
#
#     answer_question(question, data)
#
# where data is a dict of pandas DataFrames, one per sheet:
# Finance_Budget, Finance_Invoices, Procurement,
# Medicine_Stock, Cost_of_Other_Stores and Generator_POL.
#
# Answers use only values found in that data. Predictions are
# simple estimates from monthly history and are labelled as
# estimates. The system only alerts and suggests; management
# makes the final decision.

import difflib
import re

import pandas as pd


ACCOUNT_HEADS = {
    "A03927": "Drugs & Medicines",
    "A03305": "Generator POL",
    "A03942": "Cost of Other Stores",
}

STOCK_SHEETS = ["Medicine_Stock", "Cost_of_Other_Stores", "Generator_POL"]


# ============================================================
# Small helpers
# ============================================================

def _num(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)


def _money(value):
    return f"Rs. {float(value):,.2f} million"


def _table(headers, rows):
    """Markdown table for list and ranking answers."""
    lines = ["| " + " | ".join(headers) + " |",
             "| " + " | ".join("---" for _ in headers) + " |"]
    for row in rows:
        lines.append("| " + " | ".join(str(cell) for cell in row) + " |")
    return "\n".join(lines)


def _latest_year(data):
    budget = data.get("Finance_Budget")
    if budget is None or budget.empty or "budget_year" not in budget:
        return None
    return sorted(budget["budget_year"].astype(str).unique())[-1]


def _stock(data):
    frames = []
    for sheet in STOCK_SHEETS:
        frame = data.get(sheet)
        if frame is not None and not frame.empty:
            copy = frame.copy()
            copy["Source Sheet"] = sheet
            frames.append(copy)
    if not frames:
        return pd.DataFrame()
    stock = pd.concat(frames, ignore_index=True)
    for column in ("stock_days_remaining", "average_daily_consumption",
                   "available_stock", "stock_value_pkr_million"):
        if column in stock:
            stock[column] = _num(stock[column])
    stock["Account Head"] = stock["account_code"].astype(str).map(
        ACCOUNT_HEADS).fillna(stock["account_code"].astype(str))
    stock["Stock Level"] = stock["stock_days_remaining"].apply(
        lambda days: "Critical" if days <= 3 else
        "Warning" if days <= 7 else "Watch" if days <= 14 else "OK")
    return stock


def _budget_summary(data, budget_year=None):
    """Budget, exposure and remaining for every account head."""
    budget = data.get("Finance_Budget", pd.DataFrame())
    invoices = data.get("Finance_Invoices", pd.DataFrame())
    orders = data.get("Procurement", pd.DataFrame())
    if budget.empty:
        return pd.DataFrame(), budget_year
    budget_year = str(budget_year or _latest_year(data))
    budget = budget[budget["budget_year"].astype(str) == budget_year]
    if not invoices.empty:
        invoices = invoices[
            invoices["budget_year"].astype(str) == budget_year]
    if not orders.empty:
        orders = orders[orders["budget_year"].astype(str) == budget_year]

    rows = []
    for _, head in budget.iterrows():
        code = str(head["account_code"]).strip()
        head_invoices = invoices[
            invoices["account_code"].astype(str) == code] \
            if not invoices.empty else invoices
        head_orders = orders[
            orders["account_code"].astype(str) == code] \
            if not orders.empty else orders
        paid = _num(head_invoices.get(
            "paid_amount_pkr_million", pd.Series(dtype=float))).sum()
        unpaid = (_num(head_invoices.get(
            "invoice_amount_pkr_million", pd.Series(dtype=float)))
            - _num(head_invoices.get(
                "paid_amount_pkr_million", pd.Series(dtype=float)))).sum()
        open_commitments = (_num(head_orders.get(
            "order_value_pkr_million", pd.Series(dtype=float)))
            - _num(head_orders.get(
                "invoiced_amount_pkr_million", pd.Series(dtype=float)))
            - _num(head_orders.get(
                "cancelled_amount_pkr_million", pd.Series(dtype=float)))
            ).clip(lower=0).sum()
        revised = float(pd.to_numeric(
            head.get("revised_budget_pkr_million"), errors="coerce") or 0)
        exposure = paid + unpaid + open_commitments
        used_percent = exposure / revised * 100 if revised else 0
        status = ("Critical" if used_percent >= 100 else
                  "Warning" if used_percent >= 80 else "Safe")
        rows.append({
            "Account Code": code,
            "Account Head": ACCOUNT_HEADS.get(
                code, str(head.get("account_head_description", code))),
            "Budget": revised,
            "Paid": paid,
            "Unpaid": unpaid,
            "Open Commitments": open_commitments,
            "Used": exposure,
            "Remaining": revised - exposure,
            "Used %": used_percent,
            "Status": status,
        })
    return pd.DataFrame(rows), budget_year


def _monthly_amounts(data, sheet, date_column, amount_column):
    frame = data.get(sheet, pd.DataFrame())
    if frame.empty:
        return pd.Series(dtype=float)
    monthly = pd.DataFrame({
        "Month": pd.to_datetime(
            frame[date_column], errors="coerce").dt.to_period("M"),
        "Amount": _num(frame[amount_column]),
    }).dropna(subset=["Month"])
    if monthly.empty:
        return pd.Series(dtype=float)
    monthly = monthly.groupby("Month")["Amount"].sum()
    full_range = pd.period_range(monthly.index.min(),
                                 monthly.index.max(), freq="M")
    return monthly.reindex(full_range, fill_value=0)


def _next_month_estimate(series):
    """Average of recent active months, adjusted by recent trend."""
    active = series[series > 0]
    if active.empty:
        return None
    recent = active.tail(6)
    average = float(recent.mean())
    if len(recent) >= 4:
        first_half = float(recent.iloc[:len(recent) // 2].mean())
        second_half = float(recent.iloc[len(recent) // 2:].mean())
        trend = second_half - first_half
        estimate = max(average + trend / 2, 0)
    else:
        estimate = average
    return estimate, average, len(recent)


# ============================================================
# Data answers
# ============================================================

def _most_used(data, question):
    stock = _stock(data)
    if stock.empty:
        return "No stock data is available in the loaded file."
    if "medicine" in question:
        stock = stock[stock["Source Sheet"] == "Medicine_Stock"]
    top = stock.sort_values(
        "average_daily_consumption", ascending=False).head(10)
    rows = [[item["item_name"], item["Account Head"],
             f"{item['average_daily_consumption']:,.2f}",
             f"{item['stock_days_remaining']:.0f}", item["Stock Level"]]
            for _, item in top.iterrows()]
    first = top.iloc[0]
    return (f"{first['item_name']} is used the most, at "
            f"{first['average_daily_consumption']:,.2f} units per day.\n\n"
            + _table(["Item", "Account Head", "Daily Use",
                      "Stock Days", "Level"], rows))


def _sales_history(data, question):
    """Honest answer for medicine sales / last-month use.

    The loaded file has invoice and order amounts by account
    head, but no item-level sales or issue history by date.
    Stock is a one-day snapshot with average daily use, so a
    last-month best-selling medicine cannot be calculated.
    Show current highest daily use instead, clearly labelled.
    """
    return ("The loaded file does not contain item-level medicine "
            "sales or issue history by date, so last month's "
            "most-sold medicine cannot be calculated from this "
            "data. Invoices and orders only show amounts by "
            "account head. Stock is a one-day snapshot.\n\n"
            "From the current stock snapshot, highest daily use "
            "is:\n\n" + _most_used(data, "medicine"))


def _compare_heads(data):
    summary, year = _budget_summary(data)
    if summary.empty:
        return "No budget data is available in the loaded file."
    rows = [[row["Account Head"], f"{row['Budget']:,.2f}",
             f"{row['Used']:,.2f}", f"{row['Remaining']:,.2f}",
             f"{row['Used %']:.1f}%", row["Status"]]
            for _, row in summary.iterrows()]
    return (f"Budget comparison for {year} (Rs. million):\n\n"
            + _table(["Account Head", "Budget", "Used", "Remaining",
                      "Used %", "Status"], rows))


def _cost_head(data, lowest=True):
    """Lowest/highest-cost account head, amount and percent."""
    summary, year = _budget_summary(data)
    if summary.empty:
        return "No budget data is available in the loaded file."
    by_amount = summary.sort_values("Used", ascending=lowest)
    by_percent = summary.sort_values("Used %", ascending=lowest)
    lowest_amount = by_amount.iloc[0]
    lowest_percent = by_percent.iloc[0]
    rows = [[row["Account Head"], _money(row["Budget"]),
             _money(row["Used"]), _money(row["Remaining"]),
             f"{row['Used %']:.1f}%", row["Status"]]
            for _, row in by_amount.iterrows()]
    label = "lowest-cost" if lowest else "highest-cost"
    percent_label = "lowest" if lowest else "highest"
    return (f"For {year}, the {label} account head by used "
            f"amount is {lowest_amount['Account Head']}, with "
            f"{_money(lowest_amount['Used'])} used. By budget "
            f"used percent, {lowest_percent['Account Head']} is "
            f"{percent_label} at {lowest_percent['Used %']:.1f}% used.\n\n"
            + _table(["Account Head", "Budget", "Used",
                      "Remaining", "Used %", "Status"], rows))


def _over_budget(data):
    summary, year = _budget_summary(data)
    if summary.empty:
        return "No budget data is available in the loaded file."
    critical = summary[summary["Status"] == "Critical"]
    warning = summary[summary["Status"] == "Warning"]
    if critical.empty and warning.empty:
        return f"No account head is over budget in {year}. All heads are Safe."
    rows = [[row["Account Head"], f"{row['Used %']:.1f}%",
             _money(row["Remaining"]), row["Status"]]
            for _, row in pd.concat([critical, warning]).iterrows()]
    return (f"These account heads need attention in {year}:\n\n"
            + _table(["Account Head", "Used %", "Remaining", "Status"],
                     rows))


def _budget_totals(data):
    summary, year = _budget_summary(data)
    if summary.empty:
        return "No budget data is available in the loaded file."
    return (f"For {year}, the total revised budget is "
            f"{_money(summary['Budget'].sum())}. Used exposure is "
            f"{_money(summary['Used'].sum())}, and the remaining budget "
            f"is {_money(summary['Remaining'].sum())}.")


def _running_out(data, essential_only=False):
    stock = _stock(data)
    if stock.empty:
        return "No stock data is available in the loaded file."
    if essential_only:
        stock = stock[stock["essential_item_flag"].astype(str) == "Yes"]
    top = stock.sort_values("stock_days_remaining").head(10)
    rows = [[item["item_name"], item["Account Head"],
             f"{item['stock_days_remaining']:.0f}",
             item["essential_item_flag"], item["Stock Level"]]
            for _, item in top.iterrows()]
    title = ("Essential items running out first:\n\n" if essential_only
             else "Items running out first:\n\n")
    return title + _table(
        ["Item", "Account Head", "Stock Days", "Essential", "Level"], rows)


def _stock_out(data, text):
    """Stock-out question, answered honestly from stock snapshots.

    The bundled stock sheets are one snapshot (stock_as_of_date),
    with no last-month stock history, so a last-month stock-out
    cannot be named from this data. If the data ever holds zero
    stock or several snapshot dates, those are reported instead.
    Either way the medicines/items that will stock out soonest
    (critical, 3 days or less, essential first) are listed.
    """
    stock = _stock(data)
    if stock.empty:
        return "No stock data is available in the loaded file."
    medicine_only = any(word in text for word in
                        ("medicine", "medicines", "drug", "drugs"))
    if medicine_only:
        stock = stock[stock["Source Sheet"] == "Medicine_Stock"]
    subject = "medicine" if medicine_only else "item"
    dates = pd.to_datetime(stock.get("stock_as_of_date"),
                           errors="coerce").dropna()
    snapshots = sorted(dates.dt.normalize().unique())
    stock = stock.assign(_snapshot=pd.to_datetime(
        stock.get("stock_as_of_date"), errors="coerce").dt.normalize())

    def rows_for(frame):
        ordered = frame.assign(
            _essential_rank=(
                frame["essential_item_flag"].astype(str) != "Yes"
            ).astype(int)).sort_values(
                ["_essential_rank", "stock_days_remaining"])
        return [[item["item_name"], item["Account Head"],
                 f"{item['available_stock']:,.2f}",
                 f"{item['stock_days_remaining']:.0f}",
                 item["essential_item_flag"], item["Stock Level"]]
                for _, item in ordered.iterrows()]

    headers = ["Item", "Account Head", "Available Stock",
               "Stock Days Left", "Essential", "Level"]
    if len(snapshots) > 1:
        latest, previous = snapshots[-1], snapshots[-2]
        now = stock[stock["_snapshot"] == latest]
        before = stock[stock["_snapshot"] == previous]
        before_stock = dict(zip(before["item_id"].astype(str),
                                before["available_stock"]))
        gone = now[(now["available_stock"] <= 0) & now["item_id"]
                   .astype(str).map(before_stock).fillna(0).gt(0)]
        missing_ids = set(before.loc[before["available_stock"] > 0,
                                     "item_id"].astype(str)) - set(
                                         now["item_id"].astype(str))
        missing = before[before["item_id"].astype(str).isin(missing_ids)]
        stocked_out = pd.concat([gone, missing], ignore_index=True)
        intro = (f"Comparing the stock snapshots of "
                 f"{pd.Timestamp(previous):%d %B %Y} and "
                 f"{pd.Timestamp(latest):%d %B %Y}: ")
        if stocked_out.empty:
            return intro + (f"no {subject} stocked out between "
                            "those dates.")
        return (intro + f"these {subject}s stocked out:\n\n"
                + _table(headers, rows_for(stocked_out)))

    snapshot_text = (f"{pd.Timestamp(snapshots[0]):%d %B %Y}"
                     if snapshots else "the loaded file")
    zero = stock[stock["available_stock"] <= 0]
    if not zero.empty:
        return (f"These {subject}s are out of stock in the "
                f"{snapshot_text} snapshot:\n\n"
                + _table(headers, rows_for(zero)))
    critical = stock[stock["stock_days_remaining"] <= 3]
    answer = (
        f"The stock data is a single snapshot dated {snapshot_text}. "
        "It has no last-month stock history, so it cannot say which "
        f"{subject} stocked out last month. No {subject} is at zero "
        "stock in this snapshot.\n\n")
    if critical.empty:
        return answer + (f"No {subject} is critical (3 days or less) "
                         "right now.")
    return (answer + f"These {len(critical)} {subject}s are critical "
            "(3 days or less left, essential first) and will stock "
            "out soonest:\n\n" + _table(headers, rows_for(critical)))


def _low_stock_count(data):
    stock = _stock(data)
    if stock.empty:
        return "No stock data is available in the loaded file."
    low = stock[stock["stock_days_remaining"] <= 7]
    critical = stock[stock["stock_days_remaining"] <= 3]
    essential_critical = critical[
        critical["essential_item_flag"].astype(str) == "Yes"]
    return (f"There are {len(low)} low-stock items with 7 days or less "
            f"of stock. Critical items (3 days or less) are "
            f"{len(critical)} in total, of which "
            f"{len(essential_critical)} are essential.")


def _unpaid(data):
    invoices = data.get("Finance_Invoices", pd.DataFrame())
    year = _latest_year(data)
    if invoices.empty:
        return "No invoice data is available in the loaded file."
    invoices = invoices[invoices["budget_year"].astype(str) == str(year)].copy()
    invoices["unpaid_amount"] = (
        _num(invoices["invoice_amount_pkr_million"])
        - _num(invoices["paid_amount_pkr_million"]))
    unpaid = invoices[invoices["unpaid_amount"] > 0].sort_values(
        "unpaid_amount", ascending=False)
    if unpaid.empty:
        return f"There are no unpaid invoices in {year}."
    rows = [[row["invoice_id"],
             ACCOUNT_HEADS.get(str(row["account_code"]),
                               str(row["account_code"])),
             f"{row['invoice_amount_pkr_million']:,.2f}",
             f"{row['paid_amount_pkr_million']:,.2f}",
             f"{row['unpaid_amount']:,.2f}", row["payment_status"]]
            for _, row in unpaid.head(10).iterrows()]
    return (f"In {year}, {len(unpaid)} invoices have an unpaid balance "
            f"of {_money(unpaid['unpaid_amount'].sum())} in total.\n\n"
            + _table(["Invoice", "Account Head", "Invoice Amount",
                      "Paid", "Unpaid", "Status"], rows))


def _compare_years(data, question):
    budget = data.get("Finance_Budget", pd.DataFrame())
    if budget.empty:
        return "No budget data is available in the loaded file."
    years = sorted(budget["budget_year"].astype(str).unique())
    named = [year for year in years if year in question]
    chosen = named if len(named) >= 2 else years[-2:]
    rows = []
    for year in chosen:
        summary, _ = _budget_summary(data, year)
        rows.append([year, f"{summary['Budget'].sum():,.2f}",
                     f"{summary['Used'].sum():,.2f}",
                     f"{summary['Remaining'].sum():,.2f}"])
    return ("Year comparison (Rs. million). Used means paid + unpaid + "
            "open commitments for that budget year:\n\n"
            + _table(["Budget Year", "Budget", "Used", "Remaining"], rows))


def _compare_items(data, question):
    stock = _stock(data)
    if stock.empty:
        return None
    named = [row for _, row in stock.iterrows()
             if str(row["item_name"]).lower() in question]
    if len(named) < 2:
        return None
    rows = [[item["item_name"], item["Account Head"],
             f"{item['available_stock']:,.2f}",
             f"{item['average_daily_consumption']:,.2f}",
             f"{item['stock_days_remaining']:.0f}", item["Stock Level"]]
            for item in named]
    return "Item comparison:\n\n" + _table(
        ["Item", "Account Head", "Available Stock", "Daily Use",
         "Stock Days", "Level"], rows)


def _find_item(data, question):
    stock = _stock(data)
    if stock.empty:
        return None
    matches = [row for _, row in stock.iterrows()
               if str(row["item_name"]).lower() in question]
    if not matches:
        return None
    item = matches[0]
    return (f"{item['item_name']} ({item['Account Head']}) has "
            f"{item['available_stock']:,.2f} {item['unit_of_measure']} "
            f"in stock. At {item['average_daily_consumption']:,.2f} "
            f"units per day, it will last about "
            f"{item['stock_days_remaining']:.0f} days "
            f"({item['Stock Level']}).")


# ============================================================
# Prediction answers (labelled estimates)
# ============================================================

def _predict_next_month(data):
    invoices = _monthly_amounts(
        data, "Finance_Invoices", "invoice_date",
        "invoice_amount_pkr_million")
    orders = _monthly_amounts(
        data, "Procurement", "order_date", "order_value_pkr_million")
    invoice_estimate = _next_month_estimate(invoices)
    order_estimate = _next_month_estimate(orders)
    if not invoice_estimate and not order_estimate:
        return "There is not enough monthly history to make an estimate."
    lines = ["Next month estimate (simple estimate from monthly history, "
             "not a guaranteed figure):"]
    if invoice_estimate:
        estimate, average, months = invoice_estimate
        lines.append(f"- Invoice amount: about {_money(estimate)} "
                     f"(recent monthly average {_money(average)} "
                     f"over {months} active months).")
    if order_estimate:
        estimate, average, months = order_estimate
        lines.append(f"- Order value: about {_money(estimate)} "
                     f"(recent monthly average {_money(average)} "
                     f"over {months} active months).")
    lines.append("Actual amounts can differ. Management should confirm "
                 "before committing funds.")
    return "\n".join(lines)


def _predict_season(data):
    invoices = _monthly_amounts(
        data, "Finance_Invoices", "invoice_date",
        "invoice_amount_pkr_million")
    orders = _monthly_amounts(
        data, "Procurement", "order_date", "order_value_pkr_million")
    combined = invoices.add(orders, fill_value=0)
    if combined.empty:
        return "There is not enough monthly history for a seasonal estimate."
    summer = combined[[month.month in (5, 6, 7, 8)
                       for month in combined.index]]
    winter = combined[[month.month in (11, 12, 1, 2)
                       for month in combined.index]]
    summer_active = summer[summer > 0]
    winter_active = winter[winter > 0]
    if summer_active.empty or winter_active.empty:
        return ("The loaded data does not have enough summer and winter "
                "months for a reliable seasonal estimate.")
    return ("Seasonal estimate from invoice + order history "
            "(simple estimate, not a guaranteed figure): average "
            f"summer month (May-August) is about "
            f"{_money(summer_active.mean())}, and average winter month "
            f"(November-February) is about {_money(winter_active.mean())}. "
            "Use this only for early planning.")


def _predict_budget_exhaustion(data):
    summary, year = _budget_summary(data)
    if summary.empty:
        return "No budget data is available in the loaded file."
    invoices = _monthly_amounts(
        data, "Finance_Invoices", "invoice_date",
        "invoice_amount_pkr_million")
    estimate = _next_month_estimate(invoices)
    if not estimate:
        return "There is not enough monthly history to estimate exhaustion."
    monthly_rate = estimate[0]
    remaining = float(summary["Remaining"].sum())
    if remaining <= 0:
        return (f"The {year} budget is already fully used or over budget. "
                f"Remaining budget is {_money(remaining)}.")
    if monthly_rate <= 0:
        return "The recent monthly invoice rate is zero, so no exhaustion estimate can be made."
    months = remaining / monthly_rate
    return (f"Estimate only: remaining budget for {year} is "
            f"{_money(remaining)}. At the recent invoice rate of about "
            f"{_money(monthly_rate)} per month, it may last about "
            f"{months:.1f} months. Open commitments and new orders can "
            "change this, so treat it as an early warning, not a promise.")


def _low_cost_head(data):
    return _cost_head(data, lowest=True)


def _high_cost_head(data):
    return _cost_head(data, lowest=False)


def _normalize_question(text):
    """Add closest known keywords so small spelling mistakes
    and similar wording still match a data topic."""
    known = [
        "budget", "head", "account", "cost", "critical",
        "warning", "safe", "stock", "medicine", "item",
        "essential", "unpaid", "invoice", "order", "payment",
        "remaining", "total", "compare", "predict", "forecast",
        "summer", "winter", "alert", "low", "lowest", "cheap",
        "high", "highest", "expensive", "used", "use", "sell",
        "sold", "month", "year", "department", "spending",
    ]
    words = re.findall(r"[a-z]+", text)
    additions = []
    for word in words:
        if word not in known and len(word) >= 4:
            match = difflib.get_close_matches(
                word, known, n=1, cutoff=0.78)
            if match:
                additions.append(match[0])
    return text + (" " + " ".join(additions) if additions else "")


def _similar_answer(data, text):
    """Closest matching loaded-data answer for similar wording.

    Exact supported questions are handled earlier. This layer
    recognises related words and combinations, for example
    "critical low cost", and returns the nearest budget and
    stock data instead of only listing sample questions.
    """
    has = lambda words: any(word in text for word in words)
    cost_topic = has(("cost", "kharcha", "spending", "expense",
                      "budget", "head", "account", "department"))
    low_cost = has(("low", "lowest", "cheap", "cheapest",
                    "minimum", "kam")) and cost_topic
    high_cost = has(("high", "highest", "expensive", "maximum",
                     "zyada")) and cost_topic
    critical = has(("critical", "danger", "risk", "khatra"))
    stock_topic = has(("stock", "medicine", "medicines", "drug",
                       "item", "items", "essential"))

    if critical and (low_cost or high_cost):
        parts = ["Closest matching data from the loaded file:",
                 _over_budget(data)]
        parts.append(_low_cost_head(data) if low_cost
                     else _high_cost_head(data))
        parts.append(_low_stock_count(data))
        parts.append(_running_out(data, essential_only=True))
        return "\n\n".join(parts)
    if low_cost:
        return _low_cost_head(data)
    if high_cost:
        return _high_cost_head(data)
    if critical and stock_topic:
        return (_low_stock_count(data) + "\n\n"
                + _running_out(data, essential_only=True))
    if critical or has(("warning", "safe", "over budget",
                        "exceed")):
        return _over_budget(data) + "\n\n" + _compare_heads(data)
    if has(("alert", "alerts")):
        return (_over_budget(data) + "\n\n"
                + _low_stock_count(data) + "\n\n"
                + _running_out(data, essential_only=True))
    if stock_topic and has(("low", "less", "kam", "finish",
                            "khatam", "run out", "running out",
                            "soon", "days")):
        return _running_out(
            data, essential_only="essential" in text)
    if stock_topic and has(("use", "used", "usage", "daily",
                            "top", "most", "highest", "zyada")):
        return _most_used(data, text)
    if has(("unpaid", " pending ", "payment", "invoice",
            "invoices", "bill", "bills")):
        return _unpaid(data)
    if has(("remaining", "bacha", "left")) and cost_topic:
        return _budget_totals(data)
    if cost_topic:
        return _compare_heads(data)
    if stock_topic:
        return _running_out(
            data, essential_only="essential" in text)
    if has(("year", "saal", "annual")):
        return _compare_years(data, text)
    return None


# ============================================================
# Main entry point used by medifund-main.py
# ============================================================

def answer_question(question, data):
    """Answer one question from the loaded MEDIFUND data.

    question: text typed by the user.
    data: dict of DataFrames, one per sheet.
    Returns Markdown text. Lists and rankings are tables;
    single answers are short paragraphs.
    """
    if not question or not str(question).strip():
        return "Please type a question about the MEDIFUND data."
    text = _normalize_question(str(question).lower().strip())
    data = data or {}

    if any(word in text for word in
           ("sell", "sold", "sale", "sales", "biki", "bikri")) or (
            any(phrase in text for phrase in
                ("last month", "previous month", "pichle mahine",
                 "pichlay mahine"))
            and any(word in text for word in
                    ("use", "used", "mostly", "most", "zyada"))):
        return _sales_history(data, text)

    # Stock-out first: "last month which medicine stock out"
    # must not fall through to prediction or the fallback list.
    if any(phrase in text for phrase in
           ("stock out", "stocked out", "out of stock", "stockout",
            "khatam")) or (
            any(phrase in text for phrase in
                ("last month", "previous month", "pichle mahine",
                 "pichlay mahine"))
            and any(word in text for word in
                    ("stock", "medicine", "drug", "item"))):
        return _stock_out(data, text)

    # Prediction first, so "predict next month" is not treated
    # as a plain monthly data question.
    if any(word in text for word in
           ("predict", "forecast", "next month", "estimate",
            "budget finish", "budget last", "exhaust")):
        if any(word in text for word in ("summer", "winter", "season")):
            return _predict_season(data)
        if any(word in text for word in
               ("exhaust", "run out of budget", "budget last",
                "budget finish")):
            return _predict_budget_exhaustion(data)
        return _predict_next_month(data)
    if any(word in text for word in ("summer", "winter", "season")):
        return _predict_season(data)

    item_comparison = _compare_items(data, text)
    if item_comparison:
        return item_comparison
    if "compare" in text and re.search(r"\d{4}-\d{2}", text):
        return _compare_years(data, text)
    if "compare" in text and "year" in text:
        return _compare_years(data, text)
    if "compare" in text:
        return _compare_heads(data)

    if any(phrase in text for phrase in
           ("most used", "used the most", "highest use", "top item",
            "top items", "top medicine")):
        return _most_used(data, text)
    if any(phrase in text for phrase in
           ("low cost", "lowest cost", "cheapest", "kam kharcha",
            "sab se kam kharcha", "minimum cost")):
        if "critical" not in text:
            return _low_cost_head(data)
    if any(phrase in text for phrase in
           ("high cost", "highest cost", "most expensive",
            "zyada kharcha", "maximum cost")):
        if "critical" not in text:
            return _high_cost_head(data)
    if any(phrase in text for phrase in
           ("over budget", "over-budget", "exceed")):
        return _over_budget(data)
    if any(phrase in text for phrase in
           ("essential",)) and any(word in text for word in
                                   ("run out", "running out", "first",
                                    "low", "critical")):
        if "how many" in text or "count" in text:
            return _low_stock_count(data)
        return _running_out(data, essential_only=True)
    if any(phrase in text for phrase in
           ("how many", "count")) and any(word in text for word in
                                          ("critical", "low stock",
                                           "low-stock", "alert")):
        return _low_stock_count(data)
    if any(phrase in text for phrase in
           ("running out", "run out first", "lowest stock",
            "low stock", "low-stock")):
        return _running_out(data)
    if "unpaid" in text or "pending invoice" in text:
        return _unpaid(data)
    if any(phrase in text for phrase in
           ("total budget", "remaining budget", "budget remaining",
            "how much budget", "budget total")):
        return _budget_totals(data)
    if "budget" in text and any(word in text for word in
                                 ("status", "used", "head")):
        return _compare_heads(data)

    item_answer = _find_item(data, text)
    if item_answer:
        return item_answer

    similar = _similar_answer(data, text)
    if similar:
        return similar

    return (
        "I can answer from the loaded MEDIFUND data. Try asking:\n"
        "- Which medicine is used the most?\n"
        "- Which account head is over budget?\n"
        "- Compare budget use of all account heads\n"
        "- Which essential items run out first?\n"
        "- Which medicines will stock out soonest?\n"
        "- How many critical items are there?\n"
        "- What is the remaining budget?\n"
        "- Show unpaid invoices\n"
        "- Predict next month invoice and order amount\n"
        "- Compare summer and winter spending\n"
        "- When will the budget finish?")
