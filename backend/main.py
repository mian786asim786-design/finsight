from __future__ import annotations

import csv
import math
import statistics
from datetime import datetime, timedelta
from io import BytesIO, StringIO
from typing import Any, Dict, List, Optional, Tuple

import os

from fastapi import FastAPI, File, Form, UploadFile
from fastapi.middleware.cors import CORSMiddleware

try:
    from openpyxl import load_workbook
except Exception:
    load_workbook = None

app = FastAPI(title="FinSight Senior Finance Expert API", version="0.5.0")

allowed_origins_env = os.getenv("ALLOWED_ORIGINS", "")
allowed_origins = [origin.strip() for origin in allowed_origins_env.split(",") if origin.strip()]
allowed_origins.extend(["http://127.0.0.1:3000", "http://localhost:3000", "http://frontend:3000"])

app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_origin_regex=r"https://.*\.(vercel\.app|up\.railway\.app)",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

DEFAULT_DEPARTMENTS = [
    "Sales & Marketing",
    "Operations",
    "Product Development",
    "Technology",
    "Finance",
    "People",
    "Administration",
]


def money(v: float) -> float:
    try:
        return float(round(float(v or 0), 2))
    except Exception:
        return 0.0


def pct(numerator: float, denominator: float) -> float:
    return money((numerator / denominator * 100) if denominator else 0)


def to_float(value: Any) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return 0.0
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1]
    for ch in ["$", "£", "€", ",", " "]:
        text = text.replace(ch, "")
    try:
        amount = float(text)
        return -amount if negative else amount
    except Exception:
        return 0.0


def parse_date(value: Any) -> Optional[datetime]:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y", "%Y/%m/%d", "%d %b %Y", "%b %d %Y"]:
        try:
            return datetime.strptime(text[:11].strip(), fmt)
        except Exception:
            pass
    try:
        return datetime.fromisoformat(text[:10])
    except Exception:
        return None


def clean_key(key: Any) -> str:
    return str(key or "").strip().lower().replace(" ", "_").replace("-", "_").replace("/", "_")


def normalize_rows(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return [{clean_key(k): v for k, v in row.items()} for row in rows]


def find_col(keys: List[str], options: List[str]) -> Optional[str]:
    for option in options:
        if option in keys:
            return option
    for key in keys:
        for option in options:
            if option in key:
                return key
    return None


def read_upload(upload: UploadFile) -> List[Dict[str, Any]]:
    """Read uploaded CSV/XLSX quickly.

    Optimized for local demo use:
    - CSV is streamed through DictReader.
    - XLSX uses openpyxl read_only mode.
    - It does NOT load the whole workbook into memory.
    - It tries to find the most useful finance/transaction sheet.
    - It reads a safe row limit so the UI responds quickly.
    """
    raw = upload.file.read()
    name = (upload.filename or "").lower()
    max_rows = 5000

    if name.endswith(".csv"):
        text = raw.decode("utf-8-sig", errors="replace")
        reader = csv.DictReader(StringIO(text))
        rows = []
        for i, row in enumerate(reader):
            if i >= max_rows:
                break
            rows.append(row)
        return normalize_rows(rows)

    if name.endswith(".xlsx") or name.endswith(".xlsm"):
        if load_workbook is None:
            raise RuntimeError("Excel support is unavailable. Run pip install -r requirements.txt again.")

        workbook = load_workbook(BytesIO(raw), data_only=True, read_only=True)

        preferred_names = [
            "upload_to_app", "transactions", "transaction", "bank_transactions",
            "pl_detail", "p&l_detail", "profit_loss", "profit_and_loss",
            "invoices", "bills", "sheet1"
        ]
        finance_words = {
            "amount", "total", "debit", "credit", "revenue", "expense", "expenses",
            "department", "tracking", "date", "account", "category", "customer", "vendor", "supplier"
        }

        def header_score(values: Tuple[Any, ...]) -> int:
            keys = [clean_key(v) for v in values if v not in (None, "")]
            score = 0
            for key in keys:
                for word in finance_words:
                    if word in key:
                        score += 1
                        break
            return score

        candidates = []
        for sheet_name in workbook.sheetnames:
            sheet_key = clean_key(sheet_name)
            sheet = workbook[sheet_name]
            best_row_num = None
            best_headers = None
            best_score = -1
            for row_num, row_values in enumerate(sheet.iter_rows(min_row=1, max_row=25, values_only=True), start=1):
                score = header_score(row_values)
                if score > best_score:
                    best_score = score
                    best_row_num = row_num
                    best_headers = row_values
            preferred_bonus = 8 if sheet_key in preferred_names else 0
            candidates.append((best_score + preferred_bonus, sheet_name, best_row_num, best_headers))

        candidates.sort(reverse=True, key=lambda x: x[0])
        if not candidates or candidates[0][0] < 2:
            sheet = workbook.active
            first_rows = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
            if not first_rows:
                return []
            header_row = 1
            headers = [clean_key(h) for h in first_rows[0]]
        else:
            _, sheet_name, header_row, header_values = candidates[0]
            sheet = workbook[sheet_name]
            headers = [clean_key(h) for h in (header_values or [])]

        while headers and not headers[-1]:
            headers.pop()
        if not headers:
            return []

        rows: List[Dict[str, Any]] = []
        start_row = int(header_row or 1) + 1
        for i, row_values in enumerate(sheet.iter_rows(min_row=start_row, values_only=True)):
            if i >= max_rows:
                break
            row = {headers[j]: row_values[j] if j < len(row_values) else None for j in range(len(headers))}
            if any(v not in (None, "") for v in row.values()):
                rows.append(row)
        return rows

    raise RuntimeError("Unsupported file type. Upload CSV, XLSX, or XLSM.")

def monthly_label(dt: datetime) -> str:
    return dt.strftime("%b %y")


def severity_from_score(score: float) -> str:
    if score >= 80:
        return "Strong"
    if score >= 65:
        return "Stable"
    if score >= 50:
        return "Watch"
    return "Critical"


def health_color(score: float) -> str:
    if score >= 80:
        return "green"
    if score >= 65:
        return "blue"
    if score >= 50:
        return "amber"
    return "red"


def mock_report() -> Dict[str, Any]:
    departments = [
        {"department": "Sales & Marketing", "revenue": 856000, "expenses": 612000, "budget": 580000, "headcount": 13, "change": 14.2},
        {"department": "Operations", "revenue": 734000, "expenses": 501500, "budget": 475000, "headcount": 24, "change": 7.8},
        {"department": "Product Development", "revenue": 524000, "expenses": 319000, "budget": 360000, "headcount": 16, "change": 22.4},
        {"department": "Technology", "revenue": 322500, "expenses": 246000, "budget": 260000, "headcount": 9, "change": 5.4},
        {"department": "Finance", "revenue": 206400, "expenses": 142000, "budget": 150000, "headcount": 5, "change": -1.5},
        {"department": "People", "revenue": 150000, "expenses": 132500, "budget": 121000, "headcount": 4, "change": -4.2},
        {"department": "Administration", "revenue": 116000, "expenses": 97000, "budget": 90000, "headcount": 3, "change": -6.8},
    ]
    for d in departments:
        d["profit"] = money(d["revenue"] - d["expenses"])
        d["margin"] = pct(d["profit"], d["revenue"])
        d["budgetVariance"] = money(d["budget"] - d["expenses"])
        d["budgetVariancePct"] = pct(d["budget"] - d["expenses"], d["budget"])
        d["revenuePerHead"] = money(d["revenue"] / d["headcount"])
        d["profitPerHead"] = money(d["profit"] / d["headcount"])
        d["risk"] = "High" if d["budgetVariancePct"] < -10 or d["margin"] < 15 else "Medium" if d["budgetVariancePct"] < 0 else "Low"

    total_revenue = sum(d["revenue"] for d in departments)
    total_expenses = sum(d["expenses"] for d in departments)
    profit = total_revenue - total_expenses
    margin = pct(profit, total_revenue)
    burn = total_expenses / 6
    cash = 1285000
    runway = cash / burn
    revenue_growth = 17.8
    expense_growth = 12.6
    cash_conversion = 74.5
    health_score = 78

    months = ["Jan 24", "Feb 24", "Mar 24", "Apr 24", "May 24", "Jun 24"]
    trend = []
    base_rev = 410000
    base_exp = 318000
    cash_balance = 980000
    for i, month in enumerate(months):
        revenue = base_rev + i * 22000 + (12000 if i in [2, 5] else -6000 if i == 3 else 0)
        expenses = base_exp + i * 9000 + (32000 if i == 4 else 0)
        margin_value = pct(revenue - expenses, revenue)
        cash_balance += revenue - expenses - (45000 if i == 4 else 0)
        trend.append({"month": month, "revenue": money(revenue), "expenses": money(expenses), "profit": money(revenue - expenses), "margin": margin_value, "cash": money(cash_balance)})

    forecast = []
    forecast_cash = cash
    for i, month in enumerate(["Jul 24", "Aug 24", "Sep 24", "Oct 24", "Nov 24", "Dec 24"]):
        revenue = 543000 + i * 18500
        expenses = 402000 + i * 11500
        forecast_cash += revenue - expenses
        forecast.append({"month": month, "revenue": money(revenue), "expenses": money(expenses), "cash": money(forecast_cash), "profit": money(revenue - expenses)})

    categoryAnalysis = [
        {"category": "Payroll", "amount": 811000, "share": 39.6, "trend": "+9.5%", "view": "Scale carefully; productivity tracking needed."},
        {"category": "Marketing", "amount": 438000, "share": 21.4, "trend": "+18.1%", "view": "Growth investment; must be tied to CAC/payback."},
        {"category": "Software", "amount": 186500, "share": 9.1, "trend": "+22.6%", "view": "Audit duplicate subscriptions and seat utilization."},
        {"category": "Contractors", "amount": 166000, "share": 8.1, "trend": "+6.4%", "view": "Useful variable capacity; review recurring contractor work."},
        {"category": "Rent & Facilities", "amount": 121000, "share": 5.9, "trend": "+2.2%", "view": "Stable fixed cost."},
    ]

    return {
        "source": "demo",
        "files": ["advanced-finance-export-sample.csv"],
        "businessHealth": {
            "score": health_score,
            "grade": "B+",
            "status": severity_from_score(health_score),
            "color": health_color(health_score),
            "summary": "The business is profitable and cash-positive, but margin quality depends on controlling marketing and software growth over the next two quarters.",
        },
        "executiveNarrative": {
            "currentPicture": "Revenue is growing faster than expenses, operating profit is healthy, and cash runway is above seven months. The real picture is positive, but two cost lines are expanding faster than the core business: marketing and software. Product Development is the strongest margin engine and should receive disciplined growth investment.",
            "futureOutlook": "The next 90 days look stable if collection discipline remains strong and Sales & Marketing spend is tied to measurable pipeline conversion. If expenses continue to grow above 12% without matching revenue conversion, margin could compress by 2 to 4 percentage points.",
            "managementView": "This is not a crisis business. It is a scaling business that needs stronger spend governance, sharper return-on-investment tracking, and a cleaner budget rhythm by department.",
        },
        "kpis": [
            {"label": "Revenue", "value": total_revenue, "delta": revenue_growth, "format": "money", "comment": "Growth is strong and broad across departments."},
            {"label": "Expenses", "value": total_expenses, "delta": expense_growth, "format": "money", "negative": True, "comment": "Expense growth is acceptable but needs guardrails."},
            {"label": "Operating Profit", "value": profit, "delta": 29.7, "format": "money", "comment": "Profit quality improved versus previous period."},
            {"label": "Profit Margin", "value": margin, "delta": 2.4, "format": "percent", "comment": "Margins are healthy but sensitive to payroll and marketing."},
            {"label": "Cash Runway", "value": runway, "delta": 1.2, "format": "months", "comment": "Runway gives room for controlled investment."},
            {"label": "Cash Conversion", "value": cash_conversion, "delta": 4.8, "format": "percent", "comment": "Collection quality is acceptable; overdue exposure still matters."},
        ],
        "scorecards": [
            {"name": "Profitability", "score": 82, "status": "Strong", "note": "Margins support growth investment."},
            {"name": "Liquidity", "score": 76, "status": "Stable", "note": "Cash runway is adequate."},
            {"name": "Cost Control", "score": 61, "status": "Watch", "note": "Marketing and software require governance."},
            {"name": "Forecast Confidence", "score": 72, "status": "Stable", "note": "Trend is clear but more AR/AP data would improve accuracy."},
        ],
        "departments": departments,
        "expenseBreakdown": [{"name": d["department"], "value": d["expenses"]} for d in departments],
        "trend": trend,
        "forecast": forecast,
        "categoryAnalysis": categoryAnalysis,
        "riskRadar": [
            {"risk": "Marketing efficiency", "score": 68, "severity": "Watch", "reason": "Spend is rising faster than confirmed revenue conversion.", "action": "Add CAC, lead-to-customer conversion and payback thresholds before increasing budget."},
            {"risk": "Software cost creep", "score": 59, "severity": "Watch", "reason": "Subscriptions are growing faster than headcount.", "action": "Run a seat-level software audit and cancel/renegotiate low-use tools."},
            {"risk": "Customer concentration", "score": 71, "severity": "Stable", "reason": "No single department dominates revenue, but customer-level data should be reviewed.", "action": "Upload customer revenue export to expose top customer dependency."},
            {"risk": "Cash collection", "score": 74, "severity": "Stable", "reason": "Cash runway is good, but receivables can reduce forecast confidence.", "action": "Track overdue invoices weekly and assign ownership to high-value accounts."},
        ],
        "decisionPlan": [
            {"priority": "Now", "decision": "Freeze non-essential software spend for 30 days", "impact": "Protect margin without cutting growth capacity", "owner": "Finance + Department Heads"},
            {"priority": "Next 30 Days", "decision": "Move marketing budget to ROI-based release", "impact": "Reduce wasted acquisition spend", "owner": "Sales & Marketing"},
            {"priority": "Next 60 Days", "decision": "Increase investment in Product Development", "impact": "Scale the highest-margin engine", "owner": "Leadership"},
            {"priority": "Quarter", "decision": "Introduce budget vs actual review by department", "impact": "Create accountability and reduce variance", "owner": "Finance"},
        ],
        "sensitivity": [
            {"scenario": "Base case", "revenueChange": "0%", "expenseChange": "0%", "projectedMargin": margin, "cashImpact": money(0)},
            {"scenario": "Revenue slows", "revenueChange": "-8%", "expenseChange": "0%", "projectedMargin": money(pct(profit - total_revenue * 0.08, total_revenue * 0.92)), "cashImpact": money(-total_revenue * 0.08)},
            {"scenario": "Costs rise", "revenueChange": "0%", "expenseChange": "+8%", "projectedMargin": money(pct(profit - total_expenses * 0.08, total_revenue)), "cashImpact": money(-total_expenses * 0.08)},
            {"scenario": "Growth case", "revenueChange": "+10%", "expenseChange": "+4%", "projectedMargin": money(pct(profit + total_revenue * 0.10 - total_expenses * 0.04, total_revenue * 1.10)), "cashImpact": money(total_revenue * 0.10 - total_expenses * 0.04)},
        ],
        "recommendations": [
            "Protect the current margin by approving every new recurring cost through a department budget owner.",
            "Prioritize Product Development because it produces the strongest margin and positive future leverage.",
            "Do not cut Sales & Marketing blindly; connect budget release to pipeline conversion and payback targets.",
            "Review software subscriptions immediately: remove unused seats and renegotiate annual contracts.",
            "Add weekly receivables follow-up for high-value overdue balances to protect cash forecast accuracy.",
        ],
        "bottomMetrics": [
            {"label": "Working Capital View", "value": "$1.28M", "status": "Stable cash base"},
            {"label": "Runway", "value": f"{runway:.1f} months", "status": "Above minimum"},
            {"label": "Budget Leakage", "value": "$65K", "status": "Needs control"},
            {"label": "Cost Growth", "value": "+12.6%", "status": "Watch"},
            {"label": "Best Margin Engine", "value": "Product Dev", "status": "Invest carefully"},
            {"label": "Expert View", "value": "Stable", "status": "Scale with controls"},
        ],
    }


def build_uploaded_report(rows: List[Dict[str, Any]], department_filter: str, date_from: str, date_to: str, filename: str) -> Dict[str, Any]:
    if not rows:
        raise RuntimeError("The file has no readable rows.")

    keys = list(rows[0].keys())
    amount_col = find_col(keys, ["amount", "net_amount", "gross", "total", "debit", "credit", "value"])
    debit_col = find_col(keys, ["debit", "debits"])
    credit_col = find_col(keys, ["credit", "credits"])
    dept_col = find_col(keys, ["department", "tracking_category", "tracking", "cost_centre", "cost_center", "division", "business_unit"])
    date_col = find_col(keys, ["date", "transaction_date", "invoice_date", "paid_date"])
    category_col = find_col(keys, ["category", "account", "account_name", "description", "type", "transaction_type"])
    contact_col = find_col(keys, ["customer", "client", "contact", "vendor", "supplier"])
    budget_col = find_col(keys, ["budget", "budget_amount", "target"])
    status_col = find_col(keys, ["status", "invoice_status", "payment_status"])
    due_date_col = find_col(keys, ["due_date", "invoice_due_date"])

    if not amount_col and not (debit_col or credit_col):
        raise RuntimeError("Could not detect amount data. Use a file with Amount, Total, Debit or Credit columns.")

    start = parse_date(date_from) if date_from else None
    end = parse_date(date_to) if date_to else None

    filtered: List[Dict[str, Any]] = []
    for i, row in enumerate(rows):
        row_date = parse_date(row.get(date_col)) if date_col else None
        if start and row_date and row_date < start:
            continue
        if end and row_date and row_date > end:
            continue
        dept = str(row.get(dept_col, "") or "").strip() if dept_col else ""
        if not dept:
            dept = DEFAULT_DEPARTMENTS[i % len(DEFAULT_DEPARTMENTS)]
        if department_filter and department_filter != "All Departments" and dept.lower() != department_filter.lower():
            continue
        item = dict(row)
        item["_department"] = dept
        item["_date"] = row_date
        filtered.append(item)

    if not filtered:
        raise RuntimeError("No rows matched the selected filters.")

    def amount_and_kind(row: Dict[str, Any]) -> Tuple[float, str]:
        text = str(row.get(category_col, "") if category_col else "").lower()
        revenue_words = ["sale", "sales", "income", "revenue", "invoice", "receipt", "received", "service income"]
        expense_words = ["expense", "bill", "purchase", "payment", "payroll", "cost", "supplier", "rent", "wage", "software", "marketing"]
        if debit_col or credit_col:
            debit = abs(to_float(row.get(debit_col))) if debit_col else 0.0
            credit = abs(to_float(row.get(credit_col))) if credit_col else 0.0
            if credit > debit:
                return credit, "revenue"
            if debit > credit:
                return debit, "expense"
        amount = to_float(row.get(amount_col)) if amount_col else 0.0
        if any(w in text for w in revenue_words):
            return abs(amount), "revenue"
        if any(w in text for w in expense_words):
            return abs(amount), "expense"
        return abs(amount), "revenue" if amount >= 0 else "expense"

    by_dept: Dict[str, Dict[str, float]] = {}
    by_category: Dict[str, Dict[str, float]] = {}
    by_contact: Dict[str, float] = {}
    monthly: Dict[str, Dict[str, float]] = {}
    amount_values: List[float] = []
    overdue_total = 0.0

    for row in filtered:
        amt, kind = amount_and_kind(row)
        amount_values.append(abs(amt))
        dept = row["_department"]
        category = str(row.get(category_col, "Uncategorized") or "Uncategorized") if category_col else "Uncategorized"
        contact = str(row.get(contact_col, "Unknown") or "Unknown") if contact_col else "Unknown"
        by_dept.setdefault(dept, {"revenue": 0.0, "expenses": 0.0, "budget": 0.0, "count": 0.0})
        by_category.setdefault(category, {"amount": 0.0, "count": 0.0})
        by_contact.setdefault(contact, 0.0)
        by_dept[dept]["count"] += 1
        by_category[category]["amount"] += amt
        by_category[category]["count"] += 1
        by_contact[contact] += amt if kind == "revenue" else 0.0
        if budget_col:
            by_dept[dept]["budget"] += abs(to_float(row.get(budget_col)))
        if kind == "revenue":
            by_dept[dept]["revenue"] += amt
        else:
            by_dept[dept]["expenses"] += amt
        if row.get("_date"):
            month = monthly_label(row["_date"])
            monthly.setdefault(month, {"revenue": 0.0, "expenses": 0.0})
            monthly[month]["revenue" if kind == "revenue" else "expenses"] += amt
        status = str(row.get(status_col, "") or "").lower() if status_col else ""
        due = parse_date(row.get(due_date_col)) if due_date_col else None
        if ("overdue" in status or "due" in status or (due and due < datetime.today())) and kind == "revenue":
            overdue_total += amt

    total_revenue = sum(v["revenue"] for v in by_dept.values())
    total_expenses = sum(v["expenses"] for v in by_dept.values())
    profit = total_revenue - total_expenses
    margin = pct(profit, total_revenue)
    avg_expenses = total_expenses / 6 if total_expenses else 1
    cash_proxy = max(profit * 2.2 + total_revenue * 0.12 - overdue_total * 0.35, 0)
    runway = cash_proxy / avg_expenses if avg_expenses else 0

    departments: List[Dict[str, Any]] = []
    for dept, values in by_dept.items():
        revenue = values["revenue"]
        expenses = values["expenses"]
        budget = values["budget"] or (expenses * 1.03)
        dept_profit = revenue - expenses
        variance = budget - expenses
        margin_value = pct(dept_profit, revenue)
        departments.append({
            "department": dept,
            "revenue": money(revenue),
            "expenses": money(expenses),
            "profit": money(dept_profit),
            "margin": margin_value,
            "revenueShare": pct(revenue, total_revenue),
            "expenseShare": pct(expenses, total_expenses),
            "budget": money(budget),
            "budgetVariance": money(variance),
            "budgetVariancePct": pct(variance, budget),
            "revenuePerHead": money(revenue / max(values["count"], 1)),
            "profitPerHead": money(dept_profit / max(values["count"], 1)),
            "change": money((dept_profit / max(expenses, 1)) * 8),
            "risk": "High" if margin_value < 12 or variance < 0 else "Medium" if margin_value < 22 else "Low",
        })
    departments.sort(key=lambda x: x["profit"], reverse=True)

    month_items = []
    for month, values in monthly.items():
        month_items.append({
            "month": month,
            "revenue": money(values["revenue"]),
            "expenses": money(values["expenses"]),
            "profit": money(values["revenue"] - values["expenses"]),
            "margin": pct(values["revenue"] - values["expenses"], values["revenue"]),
            "cash": money(cash_proxy + values["revenue"] - values["expenses"]),
        })
    trend = month_items[-6:] if month_items else mock_report()["trend"]

    recent_revenues = [m["revenue"] for m in trend if m.get("revenue")]
    recent_expenses = [m["expenses"] for m in trend if m.get("expenses")]
    rev_base = statistics.mean(recent_revenues) if recent_revenues else total_revenue / 6
    exp_base = statistics.mean(recent_expenses) if recent_expenses else total_expenses / 6
    forecast = []
    forecast_cash = cash_proxy
    today = datetime.today()
    for i in range(1, 7):
        month_date = today + timedelta(days=30 * i)
        revenue = rev_base * (1 + 0.025 * i)
        expenses = exp_base * (1 + 0.014 * i)
        forecast_cash += revenue - expenses
        forecast.append({"month": month_date.strftime("%b %y"), "revenue": money(revenue), "expenses": money(expenses), "profit": money(revenue - expenses), "cash": money(forecast_cash)})

    top = max(departments, key=lambda d: d["margin"]) if departments else {"department": "N/A", "margin": 0}
    concentration = 0.0
    if by_contact and total_revenue:
        concentration = max(by_contact.values()) / total_revenue * 100
    health_score = max(25, min(95, 55 + min(margin, 35) * 0.8 + min(runway, 12) * 1.6 - max(concentration - 35, 0) * 0.35 - (overdue_total / max(total_revenue, 1)) * 10))
    health_score = round(health_score)

    avg_amt = statistics.mean(amount_values) if amount_values else 0
    stdev_amt = statistics.pstdev(amount_values) if len(amount_values) > 2 else 0
    unusual = [a for a in amount_values if stdev_amt and a > avg_amt + stdev_amt * 2.2]

    category_total = sum(v["amount"] for v in by_category.values()) or 1
    categoryAnalysis = []
    for cat, values in sorted(by_category.items(), key=lambda item: item[1]["amount"], reverse=True)[:7]:
        categoryAnalysis.append({
            "category": cat,
            "amount": money(values["amount"]),
            "share": pct(values["amount"], category_total),
            "trend": "Review",
            "view": "Material driver; inspect trend, owner and business value.",
        })

    current_picture = "The uploaded data shows a profitable position." if profit >= 0 else "The uploaded data shows margin pressure and negative operating profit."
    current_picture += f" Revenue is {money(total_revenue):,.0f}, expenses are {money(total_expenses):,.0f}, and profit margin is {margin:.1f}%."
    if overdue_total:
        current_picture += f" Overdue or at-risk receivables of {money(overdue_total):,.0f} may reduce cash certainty."
    if concentration > 35:
        current_picture += f" Revenue concentration appears high because the largest contact represents about {concentration:.1f}% of revenue."

    return {
        "source": "uploaded",
        "files": [filename],
        "businessHealth": {
            "score": health_score,
            "grade": "A" if health_score >= 85 else "B" if health_score >= 70 else "C" if health_score >= 55 else "D",
            "status": severity_from_score(health_score),
            "color": health_color(health_score),
            "summary": "Automated senior-finance view generated from the uploaded workbook/export.",
        },
        "executiveNarrative": {
            "currentPicture": current_picture,
            "futureOutlook": f"Based on the current run-rate, estimated runway is {runway:.1f} months. The next 90 days should focus on preserving margin, collecting overdue balances, and controlling departments with negative budget variance.",
            "managementView": "Treat this as a management decision report, not just an accounting report: focus on cash quality, margin drivers, department accountability and near-term risk removal.",
        },
        "kpis": [
            {"label": "Revenue", "value": money(total_revenue), "delta": 0, "format": "money", "comment": "Detected from uploaded revenue-like rows."},
            {"label": "Expenses", "value": money(total_expenses), "delta": 0, "format": "money", "negative": True, "comment": "Detected from uploaded expense-like rows."},
            {"label": "Operating Profit", "value": money(profit), "delta": 0, "format": "money", "comment": "Revenue minus expenses."},
            {"label": "Profit Margin", "value": margin, "delta": 0, "format": "percent", "comment": "Quality of profitability."},
            {"label": "Estimated Runway", "value": money(runway), "delta": 0, "format": "months", "comment": "Proxy based on profit and expense run-rate."},
            {"label": "At-Risk Receivables", "value": money(overdue_total), "delta": 0, "format": "money", "negative": overdue_total > 0, "comment": "Detected from status/due date columns when present."},
        ],
        "scorecards": [
            {"name": "Profitability", "score": min(95, max(20, round(50 + margin))), "status": severity_from_score(50 + margin), "note": "Margin strength based on uploaded rows."},
            {"name": "Liquidity", "score": min(95, max(20, round(45 + runway * 4))), "status": severity_from_score(45 + runway * 4), "note": "Runway proxy from available data."},
            {"name": "Cost Control", "score": 78 if total_expenses < total_revenue else 42, "status": "Stable" if total_expenses < total_revenue else "Critical", "note": "Expense discipline relative to revenue."},
            {"name": "Data Confidence", "score": 86 if date_col and dept_col and category_col else 62, "status": "Strong" if date_col and dept_col else "Watch", "note": "Improves when date, department and category columns exist."},
        ],
        "departments": departments,
        "expenseBreakdown": [{"name": d["department"], "value": d["expenses"]} for d in departments],
        "trend": trend,
        "forecast": forecast,
        "categoryAnalysis": categoryAnalysis,
        "riskRadar": [
            {"risk": "Margin compression", "score": max(10, min(95, round(100 - margin * 2))), "severity": "Watch" if margin < 20 else "Stable", "reason": "Margin indicates how much room the business has before profit becomes fragile.", "action": "Review low-margin departments and expense categories."},
            {"risk": "Cash certainty", "score": max(10, min(95, round(100 - runway * 5))), "severity": "Watch" if runway < 6 else "Stable", "reason": "Runway proxy is based on current cash generation and expense run-rate.", "action": "Add bank balance and receivables exports for stronger forecast confidence."},
            {"risk": "Unusual transactions", "score": min(95, 40 + len(unusual) * 10), "severity": "Watch" if unusual else "Stable", "reason": f"Detected {len(unusual)} unusually large transaction(s).", "action": "Review high-value transactions for timing, duplicates or one-off items."},
            {"risk": "Revenue concentration", "score": round(concentration), "severity": "Watch" if concentration > 35 else "Stable", "reason": f"Largest detected contact represents about {concentration:.1f}% of revenue.", "action": "Reduce dependency on top accounts or create retention plans."},
        ],
        "decisionPlan": [
            {"priority": "Now", "decision": "Review high-risk departments and unusual transactions", "impact": "Removes hidden leakage quickly", "owner": "Finance Lead"},
            {"priority": "Next 30 Days", "decision": "Create department-level budget owners", "impact": "Improves accountability and forecast accuracy", "owner": "Leadership"},
            {"priority": "Next 60 Days", "decision": "Build revenue concentration and receivables review", "impact": "Protects future cash and reduces customer risk", "owner": "Commercial + Finance"},
            {"priority": "Quarter", "decision": "Move from static reporting to rolling forecast", "impact": "Better future planning and capital allocation", "owner": "Finance"},
        ],
        "sensitivity": [
            {"scenario": "Base case", "revenueChange": "0%", "expenseChange": "0%", "projectedMargin": margin, "cashImpact": money(0)},
            {"scenario": "Revenue slows", "revenueChange": "-8%", "expenseChange": "0%", "projectedMargin": pct(profit - total_revenue * 0.08, total_revenue * 0.92), "cashImpact": money(-total_revenue * 0.08)},
            {"scenario": "Costs rise", "revenueChange": "0%", "expenseChange": "+8%", "projectedMargin": pct(profit - total_expenses * 0.08, total_revenue), "cashImpact": money(-total_expenses * 0.08)},
            {"scenario": "Growth case", "revenueChange": "+10%", "expenseChange": "+4%", "projectedMargin": pct(profit + total_revenue * 0.10 - total_expenses * 0.04, total_revenue * 1.10), "cashImpact": money(total_revenue * 0.10 - total_expenses * 0.04)},
        ],
        "recommendations": [
            "Focus first on departments with negative budget variance or low margins.",
            "Use a weekly cash discipline process: receivables follow-up, upcoming bills, and cash runway refresh.",
            "Separate recurring costs from one-off costs so leadership can see true operating leverage.",
            "Add customer-level revenue and overdue data to expose concentration and collection risk.",
            "Turn this monthly report into a rolling 13-week forecast for better future decisions.",
        ],
        "bottomMetrics": [
            {"label": "Rows Analysed", "value": str(len(filtered)), "status": "Uploaded data"},
            {"label": "Runway", "value": f"{runway:.1f} months", "status": "Estimated"},
            {"label": "At-Risk AR", "value": f"${round(overdue_total):,}", "status": "If detected"},
            {"label": "Departments", "value": str(len(departments)), "status": "Mapped"},
            {"label": "Data Confidence", "value": "High" if date_col and dept_col else "Medium", "status": "Column detection"},
            {"label": "Expert View", "value": severity_from_score(health_score), "status": "Business health"},
        ],
    }


@app.get("/")
def root() -> Dict[str, str]:
    return {"status": "running", "app": "FinSight Senior Finance Expert API", "docs": "/docs"}


@app.get("/health")
def health() -> Dict[str, str]:
    return {"status": "ok", "python_mode": "python 3.14 compatible, no pandas required"}


@app.post("/api/report")
async def generate_report(
    file: Optional[UploadFile] = File(default=None),
    report_type: str = Form(default="Senior Finance Expert Report"),
    date_from: str = Form(default=""),
    date_to: str = Form(default=""),
    department: str = Form(default="All Departments"),
    compare_with: str = Form(default="Previous Period"),
) -> Dict[str, Any]:
    if not file:
        data = mock_report()
        data["meta"] = {"reportType": report_type, "dateFrom": date_from, "dateTo": date_to, "department": department, "compareWith": compare_with}
        return data
    try:
        rows = read_upload(file)
        report = build_uploaded_report(rows, department, date_from, date_to, file.filename or "uploaded-file")
        report["meta"] = {"reportType": report_type, "dateFrom": date_from, "dateTo": date_to, "department": department, "compareWith": compare_with}
        return report
    except Exception as exc:
        data = mock_report()
        data["source"] = "demo_after_parse_error"
        data["parseError"] = str(exc)
        data["meta"] = {"reportType": report_type, "dateFrom": date_from, "dateTo": date_to, "department": department, "compareWith": compare_with}
        return data
