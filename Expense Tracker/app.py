from __future__ import annotations

import json
import math
from datetime import date, timedelta
from io import BytesIO
from pathlib import Path
from uuid import uuid4
from xml.sax.saxutils import escape

import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    LongTable,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
import streamlit as st


st.set_page_config(
    page_title="ExpenseFlow | Personal finance",
    page_icon=":material/account_balance_wallet:",
    layout="wide",
)

INCOME_CATEGORIES = ["Salary", "Freelance", "Investment", "Other income"]
EXPENSE_CATEGORIES = [
    "Housing",
    "Groceries",
    "Transport",
    "Dining",
    "Utilities",
    "Health",
    "Shopping",
    "Entertainment",
    "Other expense",
]
TRANSACTION_COLUMNS = ["id", "type", "amount", "category", "date", "description"]
DATA_DIRECTORY = Path(__file__).resolve().parent / "data"
TRANSACTIONS_FILE = DATA_DIRECTORY / "transactions.csv"
BUDGET_FILE = DATA_DIRECTORY / "monthly_budget.json"
NAVY = "#16324F"
TEAL = "#0F766E"
ORANGE = "#A95410"
CHART_TEXT = "#536A80"
CHART_GRID = "#E6EDF3"
CHART_COLORS = [
    NAVY,
    TEAL,
    ORANGE,
    "#3B648A",
    "#2B7771",
    "#8C542A",
    "#49617A",
    "#4F746F",
    "#7A4A25",
]
EXCEL_CURRENCY_FORMAT = '"₹"#,##0.00;[Red]-"₹"#,##0.00'


def create_sample_transactions() -> list[dict[str, object]]:
    """Create realistic sample activity with dates relative to today."""
    today = date.today()
    samples = [
        ("Income", 5200.00, "Salary", -2, "Monthly salary"),
        ("Expense", 1450.00, "Housing", -3, "Monthly rent"),
        ("Expense", 86.40, "Groceries", -1, "Weekly groceries"),
        ("Expense", 32.50, "Dining", -4, "Lunch with friends"),
        ("Expense", 48.00, "Transport", -6, "Fuel and parking"),
        ("Income", 420.00, "Freelance", -12, "Website design project"),
        ("Expense", 112.75, "Utilities", -17, "Electricity and internet"),
        ("Expense", 64.20, "Health", -24, "Pharmacy"),
        ("Expense", 129.99, "Shopping", -38, "Everyday essentials"),
        ("Income", 5200.00, "Salary", -34, "Monthly salary"),
        ("Expense", 1450.00, "Housing", -35, "Monthly rent"),
        ("Expense", 73.80, "Groceries", -42, "Weekly groceries"),
        ("Expense", 28.00, "Entertainment", -53, "Movie tickets"),
        ("Income", 310.00, "Freelance", -68, "Editing project"),
        ("Expense", 1450.00, "Housing", -65, "Monthly rent"),
        ("Expense", 95.35, "Groceries", -73, "Weekly groceries"),
        ("Income", 5200.00, "Salary", -66, "Monthly salary"),
        ("Expense", 56.00, "Transport", -91, "Transit pass"),
        ("Expense", 1450.00, "Housing", -96, "Monthly rent"),
        ("Income", 5200.00, "Salary", -98, "Monthly salary"),
        ("Expense", 91.25, "Groceries", -105, "Weekly groceries"),
        ("Expense", 68.00, "Dining", -121, "Dinner out"),
    ]
    return [
        {
            "id": uuid4().hex,
            "type": transaction_type,
            "amount": amount,
            "category": category,
            "date": today + timedelta(days=day_offset),
            "description": description,
        }
        for transaction_type, amount, category, day_offset, description in samples
    ]


def ensure_storage_directory() -> None:
    DATA_DIRECTORY.mkdir(parents=True, exist_ok=True)


def load_monthly_budget() -> tuple[float | None, str | None]:
    if not BUDGET_FILE.exists():
        return None, None

    try:
        budget_data = json.loads(BUDGET_FILE.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return None, "The saved budget file is invalid. Save a new budget to replace it."

    if not isinstance(budget_data, dict):
        return None, "The saved budget must contain a monthly_budget value."

    saved_budget = budget_data.get("monthly_budget")
    if isinstance(saved_budget, bool) or not isinstance(saved_budget, (int, float)):
        return None, "The saved monthly budget must be a positive number."

    try:
        monthly_budget = float(saved_budget)
    except OverflowError:
        return None, "The saved monthly budget must be a finite positive number."

    if not math.isfinite(monthly_budget) or monthly_budget <= 0:
        return None, "The saved monthly budget must be a finite positive number."

    return monthly_budget, None


def save_monthly_budget(monthly_budget: float) -> None:
    if not math.isfinite(monthly_budget) or monthly_budget <= 0:
        raise ValueError("Monthly budget must be a finite number greater than zero.")

    ensure_storage_directory()
    BUDGET_FILE.write_text(
        json.dumps({"monthly_budget": monthly_budget}, indent=2) + "\n",
        encoding="utf-8",
    )


def read_saved_transactions() -> list[dict[str, object]]:
    ensure_storage_directory()
    if not TRANSACTIONS_FILE.exists() or TRANSACTIONS_FILE.stat().st_size == 0:
        return []

    try:
        frame = pd.read_csv(TRANSACTIONS_FILE, dtype={"id": "string"})
    except pd.errors.EmptyDataError:
        return []

    if frame.empty:
        return []

    missing_columns = [column for column in TRANSACTION_COLUMNS if column not in frame]
    if missing_columns:
        raise ValueError(
            "The transaction CSV is missing required columns: "
            + ", ".join(missing_columns)
        )

    frame = frame[TRANSACTION_COLUMNS].copy()
    frame["id"] = frame["id"].astype(str)
    frame["type"] = frame["type"].astype(str)
    frame["amount"] = pd.to_numeric(frame["amount"], errors="raise")
    frame["date"] = pd.to_datetime(frame["date"], errors="raise").dt.date
    frame["category"] = frame["category"].astype(str)
    frame["description"] = frame["description"].fillna("").astype(str)
    return frame.to_dict(orient="records")


def save_transactions(transactions: list[dict[str, object]]) -> None:
    ensure_storage_directory()
    pd.DataFrame(transactions, columns=TRANSACTION_COLUMNS).to_csv(
        TRANSACTIONS_FILE,
        index=False,
    )


def load_transactions() -> list[dict[str, object]]:
    ensure_storage_directory()
    if not TRANSACTIONS_FILE.exists():
        sample_transactions = create_sample_transactions()
        save_transactions(sample_transactions)
        return sample_transactions
    return read_saved_transactions()


def append_transaction(
    transaction: dict[str, object],
    existing_transactions: list[dict[str, object]],
) -> None:
    ensure_storage_directory()
    if not existing_transactions:
        save_transactions([transaction])
        return

    pd.DataFrame([transaction], columns=TRANSACTION_COLUMNS).to_csv(
        TRANSACTIONS_FILE,
        mode="a",
        header=False,
        index=False,
    )


def delete_transaction(transaction_id: str) -> bool:
    transactions = read_saved_transactions()
    remaining = [
        transaction
        for transaction in transactions
        if str(transaction["id"]) != transaction_id
    ]
    if len(remaining) == len(transactions):
        st.session_state.transactions = transactions
        return False

    save_transactions(remaining)
    st.session_state.transactions = remaining
    return True


def get_transactions_frame() -> pd.DataFrame:
    """Return session transactions as a consistently typed DataFrame."""
    transactions = st.session_state.transactions
    if not transactions:
        return pd.DataFrame(
            {
                "id": pd.Series(dtype="string"),
                "type": pd.Series(dtype="string"),
                "amount": pd.Series(dtype="float64"),
                "category": pd.Series(dtype="string"),
                "date": pd.Series(dtype="datetime64[ns]"),
                "description": pd.Series(dtype="string"),
            },
            columns=TRANSACTION_COLUMNS,
        )

    frame = pd.DataFrame(transactions, columns=TRANSACTION_COLUMNS)
    frame["date"] = pd.to_datetime(frame["date"])
    frame["amount"] = pd.to_numeric(frame["amount"], errors="raise")
    return frame


def format_currency(amount: float) -> str:
    amount = float(amount)
    sign = "-" if amount < 0 else ""
    whole, decimals = f"{abs(amount):.2f}".split(".")
    if len(whole) > 3:
        final_group = whole[-3:]
        leading_digits = whole[:-3]
        groups = []
        while leading_digits:
            groups.insert(0, leading_digits[-2:])
            leading_digits = leading_digits[:-2]
        whole = ",".join([*groups, final_group])
    decimal_part = f".{decimals}" if decimals != "00" else ""
    return f"{sign}₹{whole}{decimal_part}"


def style_chart_axis(axis) -> None:
    axis.set_facecolor("#FFFFFF")
    axis.tick_params(axis="both", colors=CHART_TEXT, labelsize=8, length=0, pad=7)
    axis.grid(axis="y", color=CHART_GRID, linewidth=1, zorder=0)
    axis.set_axisbelow(True)
    axis.spines[["top", "right", "left", "bottom"]].set_visible(False)


def render_pie_chart(expenses: pd.DataFrame) -> None:
    if expenses.empty or expenses["amount"].sum() <= 0:
        st.info(
            "Add an expense to see how your spending is split by category.",
            icon=":material/pie_chart:",
        )
        return

    category_totals = (
        expenses.groupby("category")["amount"].sum().sort_values(ascending=False)
    )
    colors = [
        CHART_COLORS[index % len(CHART_COLORS)]
        for index in range(len(category_totals))
    ]
    figure, axis = plt.subplots(figsize=(6, 3.8), facecolor="#FFFFFF")
    axis.set_facecolor("#FFFFFF")
    wedges, _, _ = axis.pie(
        category_totals.values,
        colors=colors,
        startangle=90,
        counterclock=False,
        autopct=lambda value: f"{value:.0f}%" if value >= 5 else "",
        pctdistance=0.82,
        wedgeprops={"width": 0.42, "linewidth": 2, "edgecolor": "#FFFFFF"},
        textprops={"color": "#FFFFFF", "fontsize": 9, "weight": "bold"},
    )
    axis.text(
        0,
        0,
        format_currency(float(category_totals.sum())),
        ha="center",
        va="center",
        color=NAVY,
        fontsize=10,
        fontweight="bold",
    )
    axis.legend(
        wedges,
        [
            f"{category}  ·  {format_currency(amount)}"
            for category, amount in category_totals.items()
        ],
        loc="center left",
        bbox_to_anchor=(0.98, 0.5),
        frameon=False,
        fontsize=8,
        labelcolor=CHART_TEXT,
    )
    axis.set_aspect("equal")
    figure.subplots_adjust(left=0, right=0.72, top=1, bottom=0)
    st.pyplot(
        figure,
        clear_figure=True,
        alt="Expense breakdown by category, with each slice showing its share of total spending.",
    )


def render_monthly_chart(frame: pd.DataFrame, end_month: pd.Period) -> None:
    if frame.empty:
        st.info(
            "Add transactions to see your monthly income and expenses.",
            icon=":material/bar_chart:",
        )
        return

    months = pd.period_range(end=end_month, periods=4, freq="M")
    monthly_totals = (
        frame.assign(month=frame["date"].dt.to_period("M"))
        .pivot_table(
            index="month",
            columns="type",
            values="amount",
            aggfunc="sum",
            fill_value=0,
        )
        .reindex(months, fill_value=0)
    )
    income = (
        monthly_totals["Income"]
        if "Income" in monthly_totals
        else pd.Series(0.0, index=months)
    )
    expenses = (
        monthly_totals["Expense"]
        if "Expense" in monthly_totals
        else pd.Series(0.0, index=months)
    )
    labels = [month.strftime("%b") for month in months]
    positions = range(len(months))
    width = 0.34
    figure, axis = plt.subplots(figsize=(6, 3.8), facecolor="#FFFFFF")
    style_chart_axis(axis)
    axis.bar(
        [position - width / 2 for position in positions],
        income.to_numpy(),
        width,
        label="Income",
        color=TEAL,
        zorder=3,
    )
    axis.bar(
        [position + width / 2 for position in positions],
        expenses.to_numpy(),
        width,
        label="Expenses",
        color=ORANGE,
        zorder=3,
    )
    axis.set_xticks(list(positions), labels)
    axis.yaxis.set_major_formatter(
        FuncFormatter(lambda value, _: format_currency(value))
    )
    axis.tick_params(axis="x", labelsize=9, pad=9)
    axis.legend(frameon=False, loc="upper right", labelcolor=CHART_TEXT)
    figure.tight_layout()
    st.pyplot(
        figure,
        clear_figure=True,
        alt="Monthly income and expense comparison for the last four months.",
    )


def build_monthly_summary(
    frame: pd.DataFrame,
    range_start: date,
    range_end: date,
) -> pd.DataFrame:
    columns = ["Month", "Income", "Expenses", "Net"]
    if frame.empty:
        return pd.DataFrame(columns=columns)

    months = pd.period_range(
        start=pd.Period(range_start, freq="M"),
        end=pd.Period(range_end, freq="M"),
        freq="M",
    )
    monthly_totals = (
        frame.assign(month=frame["date"].dt.to_period("M"))
        .pivot_table(
            index="month",
            columns="type",
            values="amount",
            aggfunc="sum",
            fill_value=0,
        )
        .reindex(months, fill_value=0)
    )
    income = monthly_totals["Income"] if "Income" in monthly_totals else 0.0
    expenses = monthly_totals["Expense"] if "Expense" in monthly_totals else 0.0
    return pd.DataFrame(
        {
            "Month": [month.strftime("%b %Y") for month in months],
            "Income": income,
            "Expenses": expenses,
            "Net": income - expenses,
        }
    )


def build_transaction_type_summary(
    transactions: pd.DataFrame,
    transaction_type: str,
    total_column: str,
) -> pd.DataFrame:
    selected = transactions.loc[transactions["type"] == transaction_type]
    grouped = (
        selected.groupby("category", as_index=False)
        .agg(Transactions=("id", "count"), Total=("amount", "sum"))
        .rename(columns={"category": "Category", "Total": total_column})
    )
    total_row = pd.DataFrame(
        [
            {
                "Category": "Grand Total",
                "Transactions": len(selected),
                total_column: float(selected["amount"].sum()),
            }
        ]
    )
    return pd.concat([grouped, total_row], ignore_index=True)


def build_report_sheets(
    transactions: pd.DataFrame,
    report_month: pd.Period,
) -> tuple[dict[str, pd.DataFrame], float, float]:
    month_transactions = transactions.loc[
        transactions["date"].dt.to_period("M") == report_month
    ].copy()
    total_income = float(
        month_transactions.loc[
            month_transactions["type"] == "Income", "amount"
        ].sum()
    )
    total_expenses = float(
        month_transactions.loc[
            month_transactions["type"] == "Expense", "amount"
        ].sum()
    )

    all_transactions = month_transactions[
        ["date", "type", "category", "description", "amount"]
    ].sort_values("date", ascending=False).copy()
    all_transactions["date"] = all_transactions["date"].dt.date
    all_transactions = all_transactions.rename(
        columns={
            "date": "Date",
            "type": "Type",
            "category": "Category",
            "description": "Description",
            "amount": "Amount",
        }
    )

    income_summary = build_transaction_type_summary(
        month_transactions,
        "Income",
        "Total Income",
    )
    expense_summary = build_transaction_type_summary(
        month_transactions,
        "Expense",
        "Total Expenses",
    )

    category_columns = [
        "Category",
        "Income",
        "Expenses",
        "Net",
        "Transactions",
    ]
    if month_transactions.empty:
        category_analysis = pd.DataFrame(columns=category_columns)
    else:
        category_totals = (
            month_transactions.pivot_table(
                index="category",
                columns="type",
                values="amount",
                aggfunc="sum",
                fill_value=0,
            )
            .reindex(columns=["Income", "Expense"], fill_value=0)
            .rename(columns={"Expense": "Expenses"})
            .reset_index()
            .rename(columns={"category": "Category"})
        )
        category_totals["Net"] = (
            category_totals["Income"] - category_totals["Expenses"]
        )
        category_totals["Transactions"] = category_totals["Category"].map(
            month_transactions["category"].value_counts()
        )
        category_analysis = (
            category_totals[category_columns]
            .sort_values("Expenses", ascending=False)
            .reset_index(drop=True)
        )
    category_total_row = pd.DataFrame(
        [
            {
                "Category": "Grand Total",
                "Income": total_income,
                "Expenses": total_expenses,
                "Net": total_income - total_expenses,
                "Transactions": len(month_transactions),
            }
        ]
    )
    category_analysis = pd.concat(
        [category_analysis, category_total_row],
        ignore_index=True,
    )

    month_label = report_month.strftime("%B %Y")
    monthly_summary = pd.DataFrame(
        [
            {
                "Month": month_label,
                "Income": total_income,
                "Expenses": total_expenses,
                "Available Balance": total_income - total_expenses,
                "Transactions": len(month_transactions),
            },
        ]
    )

    report_sheets = {
        "All Transactions": all_transactions,
        "Income Summary": income_summary,
        "Expense Summary": expense_summary,
        "Category Analysis": category_analysis,
        "Monthly Summary": monthly_summary,
    }
    return report_sheets, total_income, total_expenses


def build_excel_report(
    report_sheets: dict[str, pd.DataFrame],
    report_month: pd.Period,
) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, sheet_frame in report_sheets.items():
            sheet_frame.to_excel(writer, sheet_name=sheet_name, index=False)

    workbook = load_workbook(BytesIO(output.getvalue()))
    workbook.properties.title = (
        f"ExpenseFlow report - {report_month.strftime('%B %Y')}"
    )
    workbook.properties.subject = "Monthly income, expenses, and transactions"
    workbook.properties.creator = "ExpenseFlow"

    header_fill = PatternFill(fill_type="solid", fgColor=NAVY.lstrip("#"))
    total_fill = PatternFill(fill_type="solid", fgColor="E6F4F1")
    currency_columns = {
        "amount",
        "income",
        "expenses",
        "net",
        "available balance",
        "total income",
        "total expenses",
    }

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.sheet_view.showGridLines = False
        worksheet.row_dimensions[1].height = 24
        if worksheet.max_row > 1:
            worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.font = Font(name="Aptos", bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for column_cells in worksheet.iter_cols():
            header = str(column_cells[0].value or "")
            header_key = header.casefold()
            column_letter = column_cells[0].column_letter
            max_length = max(
                (
                    len(str(cell.value))
                    for cell in column_cells
                    if cell.value is not None
                ),
                default=0,
            )
            if header_key == "description":
                width = min(max(max_length + 2, 28), 56)
            else:
                width = min(max(max_length + 2, 12), 42)
            worksheet.column_dimensions[column_letter].width = width

            for cell in column_cells[1:]:
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=header_key == "description",
                )
                if header_key == "date":
                    cell.number_format = "dd-mmm-yyyy"
                elif header_key in currency_columns:
                    cell.number_format = EXCEL_CURRENCY_FORMAT

        for row in worksheet.iter_rows(min_row=2):
            is_summary_row = (
                row
                and (
                    row[0].value == "Grand Total"
                    or worksheet.title == "Monthly Summary"
                )
            )
            if is_summary_row:
                for cell in row:
                    cell.fill = total_fill
                    cell.font = Font(name="Aptos", bold=True, color="0B625B")

    formatted_output = BytesIO()
    workbook.save(formatted_output)
    return formatted_output.getvalue()


def format_pdf_currency(amount: float) -> str:
    return format_currency(amount).replace("₹", "INR ")


def build_budget_status(total_expenses: float, monthly_budget: float | None) -> str:
    if monthly_budget is None:
        return "Not set"
    if total_expenses > monthly_budget:
        return f"Exceeded by {format_currency(total_expenses - monthly_budget)}"
    usage_percentage = total_expenses / monthly_budget * 100
    return f"Within budget ({usage_percentage:.1f}% used)"


def build_pdf_report(
    report_sheets: dict[str, pd.DataFrame],
    report_month: pd.Period,
    total_income: float,
    total_expenses: float,
    budget_status: str,
) -> bytes:
    output = BytesIO()
    document = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=15 * mm,
        leftMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=18 * mm,
        title=f"ExpenseFlow report - {report_month.strftime('%B %Y')}",
        author="ExpenseFlow",
    )
    styles = getSampleStyleSheet()
    styles.add(
        ParagraphStyle(
            name="ExpenseFlowTitle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=20,
            leading=24,
            textColor=colors.HexColor(NAVY),
            alignment=0,
            spaceAfter=5,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ExpenseFlowSection",
            parent=styles["Heading2"],
            fontName="Helvetica-Bold",
            fontSize=12,
            leading=15,
            textColor=colors.HexColor(NAVY),
            spaceBefore=12,
            spaceAfter=6,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ExpenseFlowBody",
            parent=styles["BodyText"],
            fontName="Helvetica",
            fontSize=8,
            leading=10,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ExpenseFlowTableHeader",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=8,
            leading=10,
            textColor=colors.white,
            alignment=1,
        )
    )
    styles.add(
        ParagraphStyle(
            name="ExpenseFlowMetric",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=8,
            leading=10,
            alignment=1,
        )
    )

    story = [
    Paragraph("ExpenseFlow Monthly Report", styles["ExpenseFlowTitle"]),
        Paragraph(
            f"{report_month.strftime('%B %Y')} · Generated {date.today():%d %b %Y}",
            styles["ExpenseFlowBody"],
        ),
        Spacer(1, 10),
    ]
    metric_labels = [
        "Total Income",
        "Total Expenses",
        "Available Balance",
        "Budget Status",
    ]
    metric_values = [
        format_pdf_currency(total_income),
        format_pdf_currency(total_expenses),
        format_pdf_currency(total_income - total_expenses),
        budget_status.replace("₹", "INR "),
    ]
    metric_table = Table(
        [
            [
                Paragraph(escape(label), styles["ExpenseFlowTableHeader"])
                for label in metric_labels
            ],
            [
                Paragraph(escape(value), styles["ExpenseFlowMetric"])
                for value in metric_values
            ],
        ],
        colWidths=[45 * mm] * 4,
    )
    metric_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#EAF4F2")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#D8E5E3")),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D8E5E3")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    story.extend(
        [
            metric_table,
            Paragraph("Expense breakdown", styles["ExpenseFlowSection"]),
        ]
    )

    expense_summary = report_sheets["Expense Summary"]
    expense_categories = expense_summary.loc[
        expense_summary["Category"] != "Grand Total"
    ]
    if expense_categories.empty:
        story.append(
            Paragraph("No expenses were recorded for this month.", styles["ExpenseFlowBody"])
        )
    else:
        category_rows = [
            [
                Paragraph("Category", styles["ExpenseFlowTableHeader"]),
                Paragraph("Transactions", styles["ExpenseFlowTableHeader"]),
                Paragraph("Total Expenses", styles["ExpenseFlowTableHeader"]),
            ]
        ]
        for _, row in expense_categories.iterrows():
            category_rows.append(
                [
                    Paragraph(escape(str(row["Category"])), styles["ExpenseFlowBody"]),
                    str(row["Transactions"]),
                    format_pdf_currency(float(row["Total Expenses"])),
                ]
            )
        category_table = Table(
            category_rows,
            colWidths=[78 * mm, 42 * mm, 60 * mm],
            repeatRows=1,
        )
        category_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D8E5E3")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F8FC")]),
                    ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]
            )
        )
        story.append(category_table)

    story.append(Paragraph("Transactions", styles["ExpenseFlowSection"]))
    transaction_frame = report_sheets["All Transactions"]
    if transaction_frame.empty:
        story.append(
            Paragraph("No transactions were recorded for this month.", styles["ExpenseFlowBody"])
        )
    else:
        transaction_rows = [
            [
                Paragraph("Date", styles["ExpenseFlowTableHeader"]),
                Paragraph("Type", styles["ExpenseFlowTableHeader"]),
                Paragraph("Category", styles["ExpenseFlowTableHeader"]),
                Paragraph("Description", styles["ExpenseFlowTableHeader"]),
                Paragraph("Amount", styles["ExpenseFlowTableHeader"]),
            ]
        ]
        for row in transaction_frame.itertuples(index=False):
            description = escape(str(row.Description)).replace("\n", "<br/>")
            transaction_rows.append(
                [
                    row.Date.strftime("%d %b %Y"),
                    escape(str(row.Type)),
                    escape(str(row.Category)),
                    Paragraph(description, styles["ExpenseFlowBody"]),
                    format_pdf_currency(float(row.Amount)),
                ]
            )
        transaction_table = LongTable(
            transaction_rows,
            colWidths=[23 * mm, 22 * mm, 31 * mm, 72 * mm, 32 * mm],
            repeatRows=1,
        )
        transaction_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D8E5E3")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F8FC")]),
                    ("ALIGN", (-1, 1), (-1, -1), "RIGHT"),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]
            )
        )
        story.append(transaction_table)

    def draw_page_number(canvas, doc) -> None:
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#D8E5E3"))
        canvas.line(15 * mm, 13 * mm, A4[0] - 15 * mm, 13 * mm)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawRightString(A4[0] - 15 * mm, 8 * mm, f"Page {doc.page}")
        canvas.restoreState()

    document.build(story, onFirstPage=draw_page_number, onLaterPages=draw_page_number)
    return output.getvalue()


def render_analytics_monthly_chart(monthly_summary: pd.DataFrame) -> None:
    if monthly_summary.empty:
        st.info(
            "No transactions in this date range to chart.",
            icon=":material/bar_chart:",
        )
        return

    figure, axis = plt.subplots(figsize=(8, 3.8), facecolor="#FFFFFF")
    style_chart_axis(axis)
    bars = axis.bar(
        monthly_summary["Month"],
        monthly_summary["Expenses"],
        color=ORANGE,
        width=0.58,
        zorder=3,
    )
    axis.yaxis.set_major_formatter(
        FuncFormatter(lambda value, _: format_currency(value))
    )
    axis.tick_params(axis="x", labelsize=8, pad=9, rotation=25)
    axis.margins(x=0.08, y=0.18)
    for bar, value in zip(bars, monthly_summary["Expenses"]):
        if value > 0:
            axis.annotate(
                format_currency(value),
                (bar.get_x() + bar.get_width() / 2, bar.get_height()),
                xytext=(0, 5),
                textcoords="offset points",
                ha="center",
                fontsize=8,
                color=CHART_TEXT,
            )
    figure.tight_layout()
    st.pyplot(
        figure,
        clear_figure=True,
        alt="Expense totals for each month in the selected date range.",
    )


def render_analytics_donut(expenses: pd.DataFrame) -> None:
    if expenses.empty or expenses["amount"].sum() <= 0:
        st.info(
            "No expense transactions in this date range to chart.",
            icon=":material/donut_small:",
        )
        return

    category_totals = expenses.groupby("category")["amount"].sum().sort_values(
        ascending=False
    )
    colors = [
        CHART_COLORS[index % len(CHART_COLORS)]
        for index in range(len(category_totals))
    ]
    figure, axis = plt.subplots(figsize=(7, 3.8), facecolor="#FFFFFF")
    axis.set_facecolor("#FFFFFF")
    wedges, _, _ = axis.pie(
        category_totals.values,
        colors=colors,
        startangle=90,
        counterclock=False,
        autopct=lambda value: f"{value:.0f}%" if value >= 5 else "",
        pctdistance=0.82,
        wedgeprops={"width": 0.42, "linewidth": 2, "edgecolor": "#FFFFFF"},
        textprops={"color": "#FFFFFF", "fontsize": 9, "weight": "bold"},
    )
    axis.text(
        0,
        0,
        format_currency(float(category_totals.sum())),
        ha="center",
        va="center",
        color=NAVY,
        fontsize=10,
        fontweight="bold",
    )
    axis.legend(
        wedges,
        [
            f"{category} · {format_currency(float(amount))}"
            for category, amount in category_totals.items()
        ],
        loc="center left",
        bbox_to_anchor=(0.98, 0.5),
        frameon=False,
        fontsize=8,
        labelcolor=CHART_TEXT,
    )
    axis.set_aspect("equal")
    figure.subplots_adjust(left=0, right=0.72, top=1, bottom=0)
    st.pyplot(
        figure,
        clear_figure=True,
        alt="Expense distribution by category for the selected date range.",
    )


def render_income_expense_chart(monthly_summary: pd.DataFrame) -> None:
    if monthly_summary.empty:
        st.info(
            "No transactions in this date range to compare.",
            icon=":material/compare_arrows:",
        )
        return

    positions = range(len(monthly_summary))
    width = 0.36
    figure, axis = plt.subplots(figsize=(10, 4), facecolor="#FFFFFF")
    style_chart_axis(axis)
    axis.bar(
        [position - width / 2 for position in positions],
        monthly_summary["Income"],
        width,
        label="Income",
        color=TEAL,
        zorder=3,
    )
    axis.bar(
        [position + width / 2 for position in positions],
        monthly_summary["Expenses"],
        width,
        label="Expenses",
        color=ORANGE,
        zorder=3,
    )
    axis.set_xticks(list(positions), monthly_summary["Month"], rotation=25, ha="right")
    axis.yaxis.set_major_formatter(
        FuncFormatter(lambda value, _: format_currency(value))
    )
    axis.tick_params(axis="x", labelsize=8, pad=9)
    axis.legend(frameon=False, loc="upper right", labelcolor=CHART_TEXT)
    figure.tight_layout()
    st.pyplot(
        figure,
        clear_figure=True,
        alt="Monthly income and expense totals compared side by side.",
    )


def render_analytics_page(frame: pd.DataFrame) -> None:
    st.title("Analytics", icon=":material/analytics:")
    st.caption(
        "Explore spending patterns and monthly finances from your saved transactions."
    )

    today = date.today()
    if frame.empty:
        default_range = (today - timedelta(days=30), today)
        date_filter_key = "analytics_date_range_empty"
        min_date = None
        max_date = None
    else:
        min_date = frame["date"].min().date()
        max_date = frame["date"].max().date()
        default_range = (min_date, max_date)
        data_signature = hash(tuple(sorted(frame["id"].astype(str))))
        date_filter_key = f"analytics_date_range_{data_signature}"

    with st.container(border=True):
        st.subheader("Date range", icon=":material/calendar_month:")
        date_range = st.date_input(
            "Choose a start and end date",
            value=default_range,
            min_value=min_date,
            max_value=max_date,
            key=date_filter_key,
        )

    if (
        not isinstance(date_range, tuple)
        or len(date_range) != 2
        or date_range[0] is None
        or date_range[1] is None
    ):
        st.info(
            "Select both a start date and an end date to view analytics.",
            icon=":material/calendar_month:",
        )
        return

    range_start, range_end = date_range
    if range_start > range_end:
        st.error(
            "The start date must be on or before the end date.",
            icon=":material/error:",
        )
        return

    if frame.empty:
        filtered = frame.copy()
    else:
        transaction_dates = frame["date"].dt.date
        filtered = frame.loc[
            (transaction_dates >= range_start) & (transaction_dates <= range_end)
        ].copy()

    expenses = filtered.loc[filtered["type"] == "Expense"].copy()
    income_total = float(filtered.loc[filtered["type"] == "Income", "amount"].sum())
    expense_total = float(expenses["amount"].sum())
    average_expense = float(expenses["amount"].mean()) if not expenses.empty else 0.0
    highest_expense = (
        expenses.loc[expenses["amount"].idxmax()] if not expenses.empty else None
    )

    with st.container(horizontal=True):
        st.metric(
            "Total income",
            format_currency(income_total),
            icon=":material/trending_up:",
            border=True,
        )
        st.metric(
            "Total expenses",
            format_currency(expense_total),
            icon=":material/trending_down:",
            border=True,
        )
        st.metric(
            "Average expense",
            format_currency(average_expense),
            icon=":material/calculate:",
            border=True,
            help="Average amount per expense transaction in the selected date range.",
        )
        st.metric(
            "Highest expense",
            format_currency(float(highest_expense["amount"]))
            if highest_expense is not None
            else format_currency(0),
            icon=":material/payments:",
            border=True,
        )

    if highest_expense is None:
        with st.container(border=True):
            st.subheader("Highest expense transaction", icon=":material/trending_up:")
            st.info(
                "No expense transactions were recorded in this date range.",
                icon=":material/receipt_long:",
            )
    else:
        with st.container(border=True):
            st.subheader("Highest expense transaction", icon=":material/trending_up:")
            detail_col, amount_col = st.columns([0.72, 0.28], vertical_alignment="center")
            with detail_col:
                st.write(f"**{highest_expense['category']}** · {highest_expense['date']:%b %d, %Y}")
                st.write(highest_expense["description"] or "No description")
            with amount_col:
                st.metric("Amount", format_currency(float(highest_expense["amount"])))

    monthly_summary = build_monthly_summary(filtered, range_start, range_end)
    monthly_col, category_col = st.columns(2)
    with monthly_col:
        with st.container(border=True):
            st.subheader("Monthly expenses", icon=":material/bar_chart:")
            st.caption("Expense totals for each month in the selected range.")
            render_analytics_monthly_chart(monthly_summary)

    with category_col:
        with st.container(border=True):
            st.subheader("Expenses by category", icon=":material/donut_small:")
            st.caption("How your expenses are distributed across categories.")
            render_analytics_donut(expenses)

    with st.container(border=True):
        st.subheader("Income vs expenses", icon=":material/compare_arrows:")
        st.caption("Compare monthly income and spending over the selected period.")
        render_income_expense_chart(monthly_summary)

    with st.container(border=True):
        st.subheader("Monthly financial summary", icon=":material/table_chart:")
        if monthly_summary.empty:
            st.info(
                "No monthly totals are available for this date range.",
                icon=":material/table_chart:",
            )
        else:
            st.dataframe(
                monthly_summary,
                column_config={
                    "Month": st.column_config.TextColumn("Month"),
                    "Income": st.column_config.NumberColumn("Income", format="₹%,.2f"),
                    "Expenses": st.column_config.NumberColumn(
                        "Expenses", format="₹%,.2f"
                    ),
                    "Net": st.column_config.NumberColumn(
                        "Net balance", format="₹%,.2f"
                    ),
                },
                hide_index=True,
                alt="Monthly income, expenses, and net balance for the selected date range.",
            )


def render_dashboard(frame: pd.DataFrame, selected_month: pd.Period) -> None:
    st.title("Dashboard", icon=":material/dashboard:")
    st.caption(
        f"Know where every rupee goes · {selected_month.strftime('%B %Y')}."
    )

    month_frame = frame.loc[
        frame["date"].dt.to_period("M") == selected_month
    ].copy()
    income = month_frame.loc[month_frame["type"] == "Income", "amount"].sum()
    expenses = month_frame.loc[month_frame["type"] == "Expense", "amount"].sum()
    balance = income - expenses
    expense_frame = month_frame.loc[month_frame["type"] == "Expense"].copy()

    metric_columns = st.columns(2, gap="small")
    with metric_columns[0]:
        st.metric(
            "Total income",
            format_currency(income),
            icon=":material/trending_up:",
            border=True,
        )
    with metric_columns[1]:
        st.metric(
            "Total expenses",
            format_currency(expenses),
            icon=":material/trending_down:",
            border=True,
        )
    metric_columns = st.columns(2, gap="small")
    with metric_columns[0]:
        st.metric(
            "Available balance",
            format_currency(balance),
            icon=":material/account_balance_wallet:",
            border=True,
        )
    with metric_columns[1]:
        st.metric(
            "Total transactions",
            f"{len(month_frame):,}",
            icon=":material/receipt_long:",
            border=True,
        )

    savings_rate = (balance / income * 100) if income > 0 else 0.0
    savings_label = (
        f"Savings rate: {savings_rate:.0f}% of income saved"
        if income > 0
        else "Savings rate: no income recorded yet"
    )
    st.caption(savings_label)
    st.progress(max(0.0, min(savings_rate / 100, 1.0)))

    chart_col, monthly_col = st.columns(2)
    with chart_col:
        with st.container(border=True):
            st.subheader("Spending by category", icon=":material/donut_small:")
            st.caption("See where your expenses are going.")
            render_pie_chart(expense_frame)

    with monthly_col:
        with st.container(border=True):
            st.subheader("Monthly income vs expenses", icon=":material/bar_chart:")
            st.caption("Compare your income and spending over the last four months.")
            render_monthly_chart(frame, selected_month)

    with st.container(border=True):
        title_col, link_col = st.columns([0.7, 0.3], vertical_alignment="center")
        with title_col:
            st.subheader("Recent transactions", icon=":material/receipt_long:")
            st.caption("Your latest activity at a glance.")
        with link_col:
            st.caption("See History for all transactions.")

        recent = month_frame.sort_values("date", ascending=False).head(5)
        if recent.empty:
            st.info(
                f"No transactions recorded for {selected_month.strftime('%B %Y')}.",
                icon=":material/receipt_long:",
            )
        else:
            for transaction in recent.itertuples(index=False):
                category_col, description_col, amount_col = st.columns([0.8, 2, 1])
                with category_col:
                    st.write(transaction.category)
                with description_col:
                    st.caption(
                        f"{transaction.description or 'No description'} · "
                        f"{transaction.date:%b %d}"
                    )
                with amount_col:
                    amount_text = format_currency(float(transaction.amount))
                    if transaction.type == "Income":
                        st.markdown(f":green[+{amount_text}]")
                    else:
                        st.markdown(f":orange[−{amount_text}]")
                st.space("small")


def render_budget_page(frame: pd.DataFrame) -> None:
    current_month = pd.Period(date.today(), freq="M")
    month_frame = frame.loc[frame["date"].dt.to_period("M") == current_month]
    total_spent = float(
        month_frame.loc[month_frame["type"] == "Expense", "amount"].sum()
    )
    monthly_budget, budget_error = load_monthly_budget()

    st.title("Monthly budget", icon=":material/savings:")
    st.caption(f"Track your spending for {current_month.strftime('%B %Y')}.")

    if budget_error:
        st.warning(budget_error, icon=":material/warning:")

    with st.container(border=True):
        st.subheader("Set your monthly budget", icon=":material/edit:")
        with st.form("monthly_budget_form"):
            new_budget = st.number_input(
                "Monthly budget (₹)",
                min_value=0.01,
                value=monthly_budget if monthly_budget is not None else 1000.0,
                step=500.0,
                format="%.2f",
                help="Enter a budget greater than zero. Your budget is saved on this device.",
                key="monthly_budget_input",
            )
            submitted = st.form_submit_button(
                "Save budget",
                type="primary",
                icon=":material/check:",
                width="stretch",
                key="save_monthly_budget",
            )

        if submitted:
            if not math.isfinite(new_budget) or new_budget <= 0:
                st.error(
                    "Monthly budget must be a finite number greater than zero.",
                    icon=":material/error:",
                )
            else:
                try:
                    save_monthly_budget(float(new_budget))
                except OSError as error:
                    st.error(
                        f"Could not save the monthly budget: {error}",
                        icon=":material/error:",
                    )
                else:
                    monthly_budget = float(new_budget)
                    st.success(
                        "Monthly budget saved.",
                        icon=":material/check_circle:",
                    )

    usage_percentage = (
        total_spent / monthly_budget * 100 if monthly_budget is not None else None
    )
    remaining_budget = (
        monthly_budget - total_spent if monthly_budget is not None else None
    )

    metric_columns = st.columns(2, gap="small")
    with metric_columns[0]:
        st.metric(
            "Monthly budget",
            format_currency(monthly_budget) if monthly_budget is not None else "Not set",
            icon=":material/savings:",
            border=True,
        )
    with metric_columns[1]:
        st.metric(
            "Total spent",
            format_currency(total_spent),
            icon=":material/payments:",
            border=True,
        )
    metric_columns = st.columns(2, gap="small")
    with metric_columns[0]:
        st.metric(
            "Remaining budget",
            format_currency(remaining_budget)
            if remaining_budget is not None
            else "—",
            icon=":material/account_balance_wallet:",
            border=True,
        )
    with metric_columns[1]:
        st.metric(
            "Budget usage",
            f"{usage_percentage:.1f}%" if usage_percentage is not None else "—",
            icon=":material/donut_small:",
            border=True,
        )

    if usage_percentage is None:
        st.info(
            "Set a monthly budget to track your usage and remaining balance.",
            icon=":material/savings:",
        )
        return

    st.progress(
        max(0.0, min(usage_percentage / 100, 1.0)),
        text=f"{usage_percentage:.1f}% of your monthly budget used",
    )

    if total_spent > monthly_budget:
        st.error(
            f"You have exceeded your budget by {format_currency(total_spent - monthly_budget)}.",
            icon=":material/error:",
        )
    elif usage_percentage >= 80:
        st.warning(
            "You have used at least 80% of your monthly budget.",
            icon=":material/warning:",
        )
    else:
        st.success(
            "Your spending is within your monthly budget.",
            icon=":material/check_circle:",
        )


def render_reports_page(frame: pd.DataFrame) -> None:
    st.title("Reports", icon=":material/description:")
    st.caption("Create formatted Excel and PDF reports from your saved transactions.")

    current_month = pd.Period(date.today(), freq="M")
    available_months = (
        list(frame["date"].dt.to_period("M").unique()) if not frame.empty else []
    )
    month_options = sorted(set([*available_months, current_month]))
    default_month = max(available_months) if available_months else current_month
    month_values = [str(month) for month in month_options]
    with st.container(border=True):
        selected_month_value = st.selectbox(
            "Report month",
            options=month_values,
            index=month_values.index(str(default_month)),
            format_func=lambda value: pd.Period(value, freq="M").strftime("%B %Y"),
            key="reports_month",
        )
        st.caption("Both downloads include transactions and summaries for this month.")

    selected_month = pd.Period(selected_month_value, freq="M")
    report_sheets, total_income, total_expenses = build_report_sheets(
        frame,
        selected_month,
    )
    if report_sheets["All Transactions"].empty:
        st.info(
            f"No transactions were recorded in {selected_month.strftime('%B %Y')}. "
            "The downloads will still include a zero-value summary.",
            icon=":material/receipt_long:",
        )
    monthly_budget, budget_error = load_monthly_budget()
    if budget_error:
        st.warning(
            f"Saved monthly budget could not be used: {budget_error}",
            icon=":material/warning:",
        )
    budget_status = build_budget_status(total_expenses, monthly_budget)
    available_balance = total_income - total_expenses

    metric_columns = st.columns(2, gap="small")
    with metric_columns[0]:
        st.metric(
            "Total income",
            format_currency(total_income),
            icon=":material/trending_up:",
            border=True,
        )
    with metric_columns[1]:
        st.metric(
            "Total expenses",
            format_currency(total_expenses),
            icon=":material/trending_down:",
            border=True,
        )
    metric_columns = st.columns(2, gap="small")
    with metric_columns[0]:
        st.metric(
            "Available balance",
            format_currency(available_balance),
            icon=":material/account_balance_wallet:",
            border=True,
        )
    with metric_columns[1]:
        st.metric(
            "Budget status",
            budget_status,
            icon=":material/savings:",
            border=True,
        )

    if monthly_budget is not None:
        st.caption(
            "Budget status compares this month with your saved monthly limit of "
            f"{format_currency(monthly_budget)}."
        )

    with st.spinner("Preparing your monthly reports..."):
        excel_data = build_excel_report(report_sheets, selected_month)
        pdf_data = build_pdf_report(
            report_sheets,
            selected_month,
            total_income,
            total_expenses,
            budget_status,
        )
    report_stem = f"expenseflow_report_{selected_month}"
    with st.container(border=True):
        st.subheader("Download reports", icon=":material/download:")
        with st.container(horizontal=True):
            st.download_button(
                "Download Excel workbook",
                data=excel_data,
                file_name=f"{report_stem}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/table_view:",
                key="download_excel_report",
            )
            st.download_button(
                "Download PDF report",
                data=pdf_data,
                file_name=f"{report_stem}.pdf",
                mime="application/pdf",
                icon=":material/picture_as_pdf:",
                key="download_pdf_report",
            )


def render_add_transaction_form() -> None:
    with st.container(border=True):
        st.subheader("Add a transaction", icon=":material/add_circle:")
        transaction_type = st.segmented_control(
            "Transaction type",
            options=["Expense", "Income"],
            default="Expense",
            key="transaction_type",
        )
        category_options = (
            INCOME_CATEGORIES if transaction_type == "Income" else EXPENSE_CATEGORIES
        )
        with st.form("add_transaction", clear_on_submit=True):
            amount_col, category_col, date_col = st.columns(3)
            with amount_col:
                amount = st.number_input(
                    "Amount (₹)",
                    min_value=0.01,
                    value=25.00,
                    step=1.00,
                    format="%.2f",
                    help="Enter an amount greater than zero.",
                )
            with category_col:
                category = st.selectbox("Category", category_options)
            with date_col:
                transaction_date = st.date_input("Date", value=date.today())

            description = st.text_input(
                "Description",
                placeholder="e.g. Weekly groceries or monthly salary",
                max_chars=120,
            )
            submitted = st.form_submit_button(
                "Save transaction",
                type="primary",
                icon=":material/check:",
                width="stretch",
            )

        if submitted:
            valid_categories = (
                INCOME_CATEGORIES if transaction_type == "Income" else EXPENSE_CATEGORIES
            )
            if transaction_type not in {"Income", "Expense"}:
                st.error("Choose either Income or Expense.", icon=":material/error:")
            elif amount <= 0:
                st.error("Amount must be greater than zero.", icon=":material/error:")
            elif category not in valid_categories:
                st.error(
                    "Choose a valid category for this transaction type.",
                    icon=":material/error:",
                )
            else:
                transaction = {
                    "id": uuid4().hex,
                    "type": transaction_type,
                    "amount": float(amount),
                    "category": category,
                    "date": transaction_date,
                    "description": description.strip() or "—",
                }
                existing_transactions = read_saved_transactions()
                append_transaction(transaction, existing_transactions)
                st.session_state.transactions = [*existing_transactions, transaction]
                st.toast("Transaction saved.", icon=":material/check_circle:")
                st.rerun()


def render_transaction_history(frame: pd.DataFrame) -> None:
    st.write("")
    with st.container(border=True):
        st.subheader("Transaction history", icon=":material/history:")
        st.caption(f"{len(frame):,} transactions in your account.")
        filter_col, category_col, search_col = st.columns([0.8, 1, 1.4])
        with filter_col:
            type_filter = st.selectbox("Type", ["All", "Income", "Expense"])
        with category_col:
            available_categories = sorted(frame["category"].dropna().unique().tolist())
            category_filter = st.selectbox(
                "Category", ["All categories", *available_categories]
            )
        with search_col:
            search_term = st.text_input(
                "Search",
                placeholder="Find a description or category",
                icon=":material/search:",
            )

        filtered = frame.copy()
        if type_filter != "All":
            filtered = filtered.loc[filtered["type"] == type_filter]
        if category_filter != "All categories":
            filtered = filtered.loc[filtered["category"] == category_filter]
        if search_term.strip():
            search_value = search_term.strip().casefold()
            matching_text = (
                filtered["description"].fillna("").str.casefold().str.contains(search_value)
                | filtered["category"].fillna("").str.casefold().str.contains(search_value)
            )
            filtered = filtered.loc[matching_text]
        filtered = filtered.sort_values("date", ascending=False)

        if filtered.empty:
            st.info(
                "No transactions match these filters.",
                icon=":material/search_off:",
            )
        else:
            display = filtered[
                ["date", "type", "category", "description", "amount"]
            ].copy()
            display["date"] = display["date"].dt.date
            st.dataframe(
                display,
                column_config={
                    "date": st.column_config.DateColumn("Date", format="MMM D, YYYY"),
                    "type": st.column_config.TextColumn("Type"),
                    "category": st.column_config.TextColumn("Category"),
                    "description": st.column_config.TextColumn("Description"),
                    "amount": st.column_config.NumberColumn("Amount", format="₹%,.2f"),
                },
                hide_index=True,
                alt="Filtered transaction history with dates, types, categories, descriptions, and amounts.",
            )
            csv_data = display.to_csv(index=False).encode("utf-8")
            st.download_button(
                "Download filtered history",
                data=csv_data,
                file_name="expenseflow-transactions.csv",
                mime="text/csv",
                icon=":material/download:",
            )

        if not filtered.empty:
            with st.expander("Delete a transaction", icon=":material/delete:"):
                delete_labels = {
                    str(row.id): (
                        f"{row.date:%b %d, %Y} · {row.type} · {row.category} · "
                        f"{format_currency(float(row.amount))}"
                    )
                    for row in filtered.itertuples(index=False)
                }
                selected_id = st.selectbox(
                    "Choose a transaction",
                    options=list(delete_labels),
                    format_func=lambda transaction_id: delete_labels[transaction_id],
                    key="delete_transaction_selection",
                )
                confirmed = st.checkbox(
                    "I understand this permanently deletes the selected transaction.",
                    key=f"confirm_delete_{selected_id}",
                )
                if st.button(
                    "Delete selected transaction",
                    icon=":material/delete:",
                    disabled=not confirmed,
                    key="delete_selected_transaction",
                ):
                    if delete_transaction(selected_id):
                        st.toast("Transaction deleted.", icon=":material/check_circle:")
                        st.rerun()
                    else:
                        st.warning(
                            "That transaction was already removed. History refreshed.",
                            icon=":material/warning:",
                        )
                        st.rerun()


def render_transactions_page(frame: pd.DataFrame, section: str) -> None:
    if section == "Add transaction":
        st.title("Add transaction", icon=":material/add_circle:")
        st.caption("Record income or expenses and keep your finances up to date.")
        render_add_transaction_form()
    else:
        st.title("History", icon=":material/history:")
        st.caption("Search, review, download, or remove individual transactions.")
        render_transaction_history(frame)


def main() -> None:
    if "transactions" not in st.session_state:
        st.session_state.transactions = load_transactions()

    frame = get_transactions_frame()
    with st.sidebar:
        st.title("ExpenseFlow", icon=":material/account_balance_wallet:")
        st.caption("PERSONAL FINANCE")
        st.space("small")
        navigation_icons = {
            "Dashboard": ":material/dashboard:",
            "Add transaction": ":material/add_circle:",
            "Analytics": ":material/analytics:",
            "Reports": ":material/description:",
            "Budget": ":material/savings:",
            "History": ":material/history:",
        }
        page = st.radio(
            "Navigate",
            list(navigation_icons),
            key="main_navigation",
            label_visibility="collapsed",
            format_func=lambda item: f"{navigation_icons[item]} {item}",
        )
        selected_month = pd.Period(date.today(), freq="M")
        if page == "Dashboard":
            data_months = (
                sorted(frame["date"].dt.to_period("M").unique())
                if not frame.empty
                else []
            )
            if not data_months:
                data_months = [selected_month]
            month_options = sorted(set([*data_months, selected_month]))
            default_month = max(data_months)
            month_values = [str(month) for month in month_options]
            default_month_index = month_values.index(str(default_month))
            selected_month_value = st.selectbox(
                "Month",
                options=month_values,
                index=default_month_index,
                format_func=lambda value: pd.Period(value, freq="M").strftime(
                    "%B %Y"
                ),
                key="dashboard_month",
            )
            selected_month = pd.Period(selected_month_value, freq="M")
        st.caption("YOUR FINANCES, SIMPLIFIED")
        st.caption("Amounts in ₹ · Saved locally in the data folder.")
        if st.button(
            "Restore demo transactions",
            icon=":material/restart_alt:",
            help="Replace saved transactions with fresh demo data.",
            width="stretch",
        ):
            demo_transactions = create_sample_transactions()
            save_transactions(demo_transactions)
            st.session_state.transactions = demo_transactions
            st.rerun()

    if page == "Dashboard":
        render_dashboard(frame, selected_month)
    elif page in {"Add transaction", "History"}:
        render_transactions_page(frame, page)
    elif page == "Reports":
        st.session_state.transactions = read_saved_transactions()
        render_reports_page(get_transactions_frame())
    elif page == "Budget":
        st.session_state.transactions = read_saved_transactions()
        render_budget_page(get_transactions_frame())
    else:
        st.session_state.transactions = read_saved_transactions()
        render_analytics_page(get_transactions_frame())


if __name__ == "__main__":
    main()