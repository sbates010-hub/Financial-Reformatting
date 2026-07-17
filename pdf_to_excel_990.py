import re
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import pdfplumber
import pandas as pd


# ============================================================
# FOLDER PATHS
# ============================================================

INPUT_FOLDER = r"C:\Users\sbate\Documents\Personal Docs\PyCharm-PyThon Projects\Pycharm_PDF_to_Excel\PDF Inputs"
OUTPUT_FOLDER = r"C:\Users\sbate\Documents\Personal Docs\PyCharm-PyThon Projects\Pycharm_PDF_to_Excel\Excel Outputs"

OTHER_THRESHOLD = 0.03
NET_ASSET_TOLERANCE = 5.00
BALANCE_SHEET_TOLERANCE = 5.00

PL_MAJOR_SECTIONS = {
    "Income": "Income",
    "Cost of Goods Sold": "Cost of Goods Sold",
    "Expenses": "Expenses",
    "Other Income": "Other Income",
    "Other Expenses": "Other Expenses",
}

BS_MAJOR_SECTION_PATTERNS = [
    (re.compile(r"^assets?$", re.I), "Assets"),
    (re.compile(r"^current assets?$", re.I), "Assets"),
    (re.compile(r"^fixed assets?$", re.I), "Assets"),
    (re.compile(r"^other assets?$", re.I), "Assets"),
    (re.compile(r"^liabilities?$", re.I), "Liabilities"),
    (re.compile(r"^current liabilities?$", re.I), "Liabilities"),
    (re.compile(r"^long[- ]term liabilities?$", re.I), "Liabilities"),
    (re.compile(r"^equity$", re.I), "Net Assets"),
    (re.compile(r"^net assets?$", re.I), "Net Assets"),
    (re.compile(r"^fund balance$", re.I), "Net Assets"),
    (re.compile(r"^retained earnings$", re.I), "Net Assets"),
]

SKIP_LINE_PATTERNS = [
    re.compile(r"^\d+/\d+$"),
    re.compile(r"^accrual basis\b", re.I),
    re.compile(r"^cash basis\b", re.I),
    re.compile(r"^distribution account total\b", re.I),
    re.compile(r"^profit and loss\b", re.I),
    re.compile(r"^balance sheet\b", re.I),
    re.compile(r"^[A-Z][A-Z\s&,\-\.]{8,}$"),
    re.compile(r"^[A-Za-z]+day,\s+[A-Za-z]+\s+\d{1,2},\s+\d{4}"),
    re.compile(r"^[A-Za-z]+\s+\d{1,2},\s+\d{4}\s*-\s*[A-Za-z]+\s+\d{1,2},\s+\d{4}$"),
]

AMOUNT_LINE_RE = re.compile(
    r"^(.*?)(-?\$?\(?\d[\d,]*\.?\d{0,2}\)?|-?\$?\(?\d+\)?)(?:\s*)$"
)

LOAN_KEYWORDS = [
    "loan",
    "note payable",
    "ppp",
    "eidl",
    "line of credit",
    "loc",
]

FIXED_ASSET_KEYWORDS = [
    "equipment",
    "computer",
    "vehicle",
    "furniture",
    "fixture",
    "camera",
    "trailer",
    "capital",
    "fixed asset",
]

PLACEHOLDER_KEYWORDS = [
    "uncategorized",
    "ask my accountant",
    "misc asset",
    "misc liability",
]


# ============================================================
# HELPERS
# ============================================================

def clean_line(line: str) -> str:
    return " ".join(line.replace("\t", " ").split()).strip()


def should_skip_line(line: str) -> bool:
    if not line:
        return True
    for pat in SKIP_LINE_PATTERNS:
        if pat.match(line):
            return True
    return False


def parse_amount(amount_text: str):
    text = amount_text.strip().replace("$", "").replace(",", "")
    negative = False

    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1]

    if text.startswith("-"):
        negative = True
        text = text[1:]

    try:
        value = float(text)
        return -value if negative else value
    except ValueError:
        return None


def looks_like_amount_line(line: str):
    m = AMOUNT_LINE_RE.match(line)
    if not m:
        return None, None
    label = m.group(1).strip()
    amount_text = m.group(2).strip()
    amount = parse_amount(amount_text)
    if amount is None:
        return None, None
    return label, amount


def read_pdf_lines(pdf_path: str):
    lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            for raw in text.splitlines():
                line = clean_line(raw)
                if should_skip_line(line):
                    continue
                lines.append({
                    "Page": page_num,
                    "Raw Line": line,
                })
    return lines


def safe_div(numerator, denominator):
    if denominator in (0, None):
        return None
    return numerator / denominator


def contains_any_keyword(text: str, keywords: list[str]) -> bool:
    low = text.lower()
    return any(k in low for k in keywords)


# ============================================================
# P&L PARSER
# ============================================================

def parse_pl(pdf_path: str):
    raw_lines = read_pdf_lines(pdf_path)

    rows = []
    current_major = None
    current_category = None

    for item in raw_lines:
        line = item["Raw Line"]
        page = item["Page"]

        if line in PL_MAJOR_SECTIONS:
            current_major = PL_MAJOR_SECTIONS[line]
            current_category = None
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": "",
                "Account": "",
                "Amount": None,
                "Row Type": "Major Section Header",
                "Raw Line": line,
            })
            continue

        label, amount = looks_like_amount_line(line)

        if label is None:
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": line,
                "Amount": None,
                "Row Type": "Unparsed",
                "Raw Line": line,
            })
            continue

        lower_label = label.lower()

        if lower_label.startswith("total for "):
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": label,
                "Amount": amount,
                "Row Type": "Subtotal",
                "Raw Line": line,
            })
            continue

        if lower_label.startswith("gross profit"):
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": label,
                "Amount": amount,
                "Row Type": "Gross Profit",
                "Raw Line": line,
            })
            continue

        if lower_label.startswith("net operating income") or lower_label.startswith("net other income") or lower_label.startswith("net income"):
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": label,
                "Amount": amount,
                "Row Type": "Net",
                "Raw Line": line,
            })
            continue

        if lower_label.startswith("total "):
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": label,
                "Amount": amount,
                "Row Type": "Section Total",
                "Raw Line": line,
            })
            continue

        if amount == 0:
            current_category = label
            rows.append({
                "Statement": "PL",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": "",
                "Amount": amount,
                "Row Type": "Category Header",
                "Raw Line": line,
            })
            continue

        rows.append({
            "Statement": "PL",
            "Page": page,
            "Major Section": current_major,
            "Source Category": current_category,
            "Account": label,
            "Amount": amount,
            "Row Type": "Detail",
            "Raw Line": line,
        })

    df = pd.DataFrame(rows)
    detail_df = df[df["Row Type"] == "Detail"].copy()
    detail_df["Flag"] = ""
    detail_df["Suggested 990 Area"] = detail_df["Major Section"].map({
        "Income": "Revenue",
        "Other Income": "Revenue",
        "Expenses": "Expense",
        "Other Expenses": "Expense",
        "Cost of Goods Sold": "Expense",
    }).fillna("Review")

    return df, detail_df


# ============================================================
# BALANCE SHEET PARSER
# ============================================================

def detect_bs_major_section(line: str):
    for pattern, section in BS_MAJOR_SECTION_PATTERNS:
        if pattern.match(line):
            return section
    return None


def parse_bs(pdf_path: str):
    raw_lines = read_pdf_lines(pdf_path)

    rows = []
    current_major = None
    current_category = None

    for item in raw_lines:
        line = item["Raw Line"]
        page = item["Page"]

        detected_major = detect_bs_major_section(line)
        if detected_major:
            current_major = detected_major
            current_category = None
            rows.append({
                "Statement": "BS",
                "Page": page,
                "Major Section": current_major,
                "Source Category": "",
                "Account": "",
                "Amount": None,
                "Row Type": "Major Section Header",
                "Raw Line": line,
            })
            continue

        label, amount = looks_like_amount_line(line)

        if label is None:
            rows.append({
                "Statement": "BS",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": line,
                "Amount": None,
                "Row Type": "Unparsed",
                "Raw Line": line,
            })
            continue

        lower_label = label.lower()

        if lower_label.startswith("total "):
            rows.append({
                "Statement": "BS",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": label,
                "Amount": amount,
                "Row Type": "Section Total",
                "Raw Line": line,
            })
            continue

        if amount == 0:
            current_category = label
            rows.append({
                "Statement": "BS",
                "Page": page,
                "Major Section": current_major,
                "Source Category": current_category,
                "Account": "",
                "Amount": amount,
                "Row Type": "Category Header",
                "Raw Line": line,
            })
            continue

        rows.append({
            "Statement": "BS",
            "Page": page,
            "Major Section": current_major,
            "Source Category": current_category,
            "Account": label,
            "Amount": amount,
            "Row Type": "Detail",
            "Raw Line": line,
        })

    df = pd.DataFrame(rows)
    detail_df = df[df["Row Type"] == "Detail"].copy()
    detail_df["Flag"] = ""
    detail_df["Suggested 990 Area"] = detail_df["Major Section"].map({
        "Assets": "Asset",
        "Liabilities": "Liability",
        "Net Assets": "Net Assets",
    }).fillna("Review")

    return df, detail_df


# ============================================================
# DIAGNOSTICS
# ============================================================

def build_diagnostics(pl_detail: pd.DataFrame, pl_all: pd.DataFrame, bs_detail: pd.DataFrame, bs_all: pd.DataFrame):
    diagnostics = []

    def add_issue(issue_type, statement, category, account, amount, base_total, percent, comment):
        diagnostics.append({
            "Issue Type": issue_type,
            "Statement": statement,
            "Category": category or "",
            "Account": account or "",
            "Amount": amount,
            "Base Total": base_total,
            "Percent": percent,
            "Comment": comment,
        })

    income_total = pl_all.loc[
        (pl_all["Row Type"] == "Section Total") &
        (pl_all["Account"].str.lower() == "total for income"),
        "Amount"
    ]
    income_total = income_total.iloc[0] if not income_total.empty else None

    expense_total = pl_all.loc[
        (pl_all["Row Type"] == "Section Total") &
        (pl_all["Account"].str.lower() == "total for expenses"),
        "Amount"
    ]
    expense_total = expense_total.iloc[0] if not expense_total.empty else None

    other_income_total = pl_all.loc[
        (pl_all["Row Type"] == "Section Total") &
        (pl_all["Account"].str.lower() == "total for other income"),
        "Amount"
    ]
    other_income_total = other_income_total.iloc[0] if not other_income_total.empty else 0.0

    other_expense_total = pl_all.loc[
        (pl_all["Row Type"] == "Section Total") &
        (pl_all["Account"].str.lower() == "total for other expenses"),
        "Amount"
    ]
    other_expense_total = other_expense_total.iloc[0] if not other_expense_total.empty else 0.0

    net_income = pl_all.loc[
        (pl_all["Row Type"] == "Net") &
        (pl_all["Account"].str.lower() == "net income"),
        "Amount"
    ]
    net_income = net_income.iloc[0] if not net_income.empty else None

    if income_total not in (None, 0):
        pct = safe_div(other_income_total, income_total)
        if pct is not None and pct > OTHER_THRESHOLD:
            add_issue(
                "Other Income > 3%",
                "PL",
                "Other Income",
                "Total for Other Income",
                other_income_total,
                income_total,
                pct,
                "Other income exceeds 3% of total income."
            )

    if expense_total not in (None, 0):
        pct = safe_div(other_expense_total, expense_total)
        if pct is not None and pct > OTHER_THRESHOLD:
            add_issue(
                "Other Expense > 3%",
                "PL",
                "Other Expenses",
                "Total for Other Expenses",
                other_expense_total,
                expense_total,
                pct,
                "Other expense exceeds 3% of total expenses."
            )

    revenue_lines = pl_detail[pl_detail["Major Section"].isin(["Income", "Other Income"])].copy()
    for _, row in revenue_lines.iterrows():
        text = f"{row['Source Category']} {row['Account']}"
        if contains_any_keyword(text, LOAN_KEYWORDS):
            add_issue(
                "Possible Loan in Revenue",
                "PL",
                row["Source Category"],
                row["Account"],
                row["Amount"],
                None,
                None,
                "Loan-like wording appears in revenue."
            )

    expense_lines = pl_detail[pl_detail["Major Section"].isin(["Expenses", "Other Expenses", "Cost of Goods Sold"])].copy()
    for _, row in expense_lines.iterrows():
        text = f"{row['Source Category']} {row['Account']}"
        if contains_any_keyword(text, FIXED_ASSET_KEYWORDS):
            add_issue(
                "Possible Fixed Asset Expensed",
                "PL",
                row["Source Category"],
                row["Account"],
                row["Amount"],
                None,
                None,
                "Fixed-asset-looking item appears in expense."
            )

    if bs_detail.empty:
        diag_df = pd.DataFrame(diagnostics)
        note_row = pd.DataFrame([{
            "Issue Type": "",
            "Statement": "",
            "Category": "",
            "Account": "",
            "Amount": "",
            "Base Total": "",
            "Percent": "",
            "Comment": "No Balance Sheet provided. Limited diagnostics."
        }])
        if diag_df.empty:
            return note_row
        return pd.concat([diag_df, note_row], ignore_index=True)

    bs_asset_lines = bs_detail[bs_detail["Major Section"] == "Assets"].copy()
    for _, row in bs_asset_lines.iterrows():
        if pd.notna(row["Amount"]) and row["Amount"] < 0:
            add_issue(
                "Negative Asset",
                "BS",
                row["Source Category"],
                row["Account"],
                row["Amount"],
                None,
                None,
                "Asset balance is negative."
            )

    for _, row in bs_detail.iterrows():
        text = f"{row['Source Category']} {row['Account']}"
        if contains_any_keyword(text, PLACEHOLDER_KEYWORDS):
            add_issue(
                "Placeholder / Review Account",
                "BS",
                row["Source Category"],
                row["Account"],
                row["Amount"],
                None,
                None,
                "Placeholder-style account name found."
            )

    asset_total = bs_all.loc[
        (bs_all["Row Type"] == "Section Total") &
        (bs_all["Account"].str.lower().str.contains("total assets", na=False)),
        "Amount"
    ]
    asset_total = asset_total.iloc[0] if not asset_total.empty else None

    liab_equity_total = bs_all.loc[
        (bs_all["Row Type"] == "Section Total") &
        (
            bs_all["Account"].str.lower().str.contains("total liabilities and", na=False) |
            bs_all["Account"].str.lower().str.contains("total liabilities &", na=False) |
            bs_all["Account"].str.lower().str.contains("total liabilities and net assets", na=False) |
            bs_all["Account"].str.lower().str.contains("total liabilities and equity", na=False)
        ),
        "Amount"
    ]
    liab_equity_total = liab_equity_total.iloc[0] if not liab_equity_total.empty else None

    if asset_total is None:
        asset_total = bs_detail.loc[bs_detail["Major Section"] == "Assets", "Amount"].sum()

    liabilities_total = bs_detail.loc[bs_detail["Major Section"] == "Liabilities", "Amount"].sum()
    net_assets_total = bs_detail.loc[bs_detail["Major Section"] == "Net Assets", "Amount"].sum()

    if liab_equity_total is None:
        liab_equity_total = liabilities_total + net_assets_total

    if asset_total is not None and liab_equity_total is not None:
        diff = asset_total - liab_equity_total
        if abs(diff) > BALANCE_SHEET_TOLERANCE:
            add_issue(
                "Balance Sheet Out of Balance",
                "BS",
                "",
                "Assets vs Liabilities + Net Assets",
                diff,
                asset_total,
                None,
                f"Balance sheet does not balance. Difference: {diff:,.2f}"
            )

    if net_income is not None:
        equity_like = bs_detail[bs_detail["Major Section"] == "Net Assets"].copy()

        begin_candidates = equity_like[
            equity_like["Account"].str.lower().str.contains("begin|opening|prior year", na=False)
        ]
        end_candidates = equity_like[
            equity_like["Account"].str.lower().str.contains("end|closing|current year|current earnings|net income", na=False)
        ]

        if not begin_candidates.empty and not end_candidates.empty:
            begin_total = begin_candidates["Amount"].sum()
            end_total = end_candidates["Amount"].sum()
            change = end_total - begin_total

            if abs(change - net_income) > NET_ASSET_TOLERANCE:
                add_issue(
                    "Net Income / Net Assets Mismatch",
                    "Cross-Check",
                    "Net Assets",
                    "Change in Net Assets vs Net Income",
                    change - net_income,
                    net_income,
                    None,
                    f"Change in net assets ({change:,.2f}) does not match net income ({net_income:,.2f})."
                )

    diag_df = pd.DataFrame(diagnostics)

    if diag_df.empty:
        diag_df = pd.DataFrame([{
            "Issue Type": "",
            "Statement": "",
            "Category": "",
            "Account": "",
            "Amount": "",
            "Base Total": "",
            "Percent": "",
            "Comment": "No issues flagged by the current conservative rules."
        }])

    return diag_df


# ============================================================
# OUTPUT
# ============================================================

def save_workbook(output_path, pl_detail, bs_detail, diagnostics, raw_extract):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # P&L export with separate income / expense columns
        pl_export = pl_detail[[
            "Statement", "Major Section", "Source Category",
            "Account", "Amount", "Suggested 990 Area", "Flag"
        ]].copy()

        pl_export["Income Amount"] = pl_export.apply(
            lambda row: row["Amount"] if row["Major Section"] in ["Income", "Other Income"] else "",
            axis=1
        )

        pl_export["Expense Amount"] = pl_export.apply(
            lambda row: row["Amount"] if row["Major Section"] in ["Expenses", "Other Expenses", "Cost of Goods Sold"] else "",
            axis=1
        )

        pl_export["Section Order"] = pl_export["Major Section"].map({
            "Income": 1,
            "Other Income": 2,
            "Cost of Goods Sold": 3,
            "Expenses": 4,
            "Other Expenses": 5
        }).fillna(99)

        pl_export = pl_export.sort_values(
            by=["Section Order", "Source Category", "Account"],
            kind="stable"
        ).drop(columns=["Section Order", "Amount"])

        pl_export = pl_export[[
            "Statement",
            "Major Section",
            "Source Category",
            "Account",
            "Income Amount",
            "Expense Amount",
            "Suggested 990 Area",
            "Flag"
        ]]

        pl_export.to_excel(writer, sheet_name="PL_For_990", index=False)

        # Balance Sheet export
        if not bs_detail.empty:
            bs_export = bs_detail[[
                "Statement", "Major Section", "Source Category",
                "Account", "Amount", "Suggested 990 Area", "Flag"
            ]].copy()
            bs_export.to_excel(writer, sheet_name="BS_For_990", index=False)
        else:
            pd.DataFrame([{"Note": "No Balance Sheet provided"}]).to_excel(
                writer, sheet_name="BS_For_990", index=False
            )

        diagnostics.to_excel(writer, sheet_name="Diagnostics", index=False)
        raw_extract.to_excel(writer, sheet_name="Raw_Extract", index=False)

        # Formatting
        ws_pl = writer.sheets["PL_For_990"]
        for col_name in ["Income Amount", "Expense Amount"]:
            col_idx = list(pl_export.columns).index(col_name) + 1
            for row_num in range(2, len(pl_export) + 2):
                ws_pl.cell(row=row_num, column=col_idx).number_format = '#,##0.00'

        ws_diag = writer.sheets["Diagnostics"]
        if "Percent" in diagnostics.columns:
            percent_col_idx = list(diagnostics.columns).index("Percent") + 1
            for row_num in range(2, len(diagnostics) + 2):
                ws_diag.cell(row=row_num, column=percent_col_idx).number_format = "0.00%"

        for sheet_name, df in [("Diagnostics", diagnostics)]:
            ws = writer.sheets[sheet_name]
            for col_name in ["Amount", "Base Total"]:
                if col_name in df.columns:
                    col_idx = list(df.columns).index(col_name) + 1
                    for row_num in range(2, len(df) + 2):
                        ws.cell(row=row_num, column=col_idx).number_format = '#,##0.00'

        if not bs_detail.empty:
            ws_bs = writer.sheets["BS_For_990"]
            col_idx = list(bs_export.columns).index("Amount") + 1
            for row_num in range(2, len(bs_export) + 2):
                ws_bs.cell(row=row_num, column=col_idx).number_format = '#,##0.00'


# ============================================================
# MAIN
# ============================================================

def main():
    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo("Step 1", "Select the Profit & Loss PDF.")
    pl_path = filedialog.askopenfilename(
        title="Select Profit & Loss PDF",
        initialdir=INPUT_FOLDER,
        filetypes=[("PDF files", "*.pdf")]
    )
    if not pl_path:
        messagebox.showinfo("Cancelled", "No Profit & Loss PDF selected.")
        return

    messagebox.showinfo("Step 2", "Select the Balance Sheet PDF (Cancel to skip).")
    bs_path = filedialog.askopenfilename(
        title="Select Balance Sheet PDF (Optional)",
        initialdir=INPUT_FOLDER,
        filetypes=[("PDF files", "*.pdf")]
    )

    if not bs_path:
        messagebox.showinfo("Notice", "No Balance Sheet selected. Continuing with P&L only.")
        bs_path = None

    default_name = f"{Path(pl_path).stem}_to_990.xlsx"
    output_path = filedialog.asksaveasfilename(
        title="Save Excel workbook as",
        initialdir=OUTPUT_FOLDER,
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
        initialfile=default_name
    )
    if not output_path:
        messagebox.showinfo("Cancelled", "No output file selected.")
        return

    try:
        pl_all, pl_detail = parse_pl(pl_path)

        if bs_path:
            bs_all, bs_detail = parse_bs(bs_path)
        else:
            bs_all = pd.DataFrame()
            bs_detail = pd.DataFrame()

        if not bs_all.empty:
            raw_extract = pd.concat([pl_all, bs_all], ignore_index=True)
        else:
            raw_extract = pl_all.copy()

        diagnostics = build_diagnostics(pl_detail, pl_all, bs_detail, bs_all)

        save_workbook(output_path, pl_detail, bs_detail, diagnostics, raw_extract)

        messagebox.showinfo("Done", f"Workbook created successfully:\n\n{output_path}")

    except Exception as exc:
        messagebox.showerror("Error", f"Something broke:\n\n{exc}")
        raise


if __name__ == "__main__":
    main()