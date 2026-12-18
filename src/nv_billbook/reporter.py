"""Generate monthly Excel reports from classified transactions."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from nv_billbook.config import Config
from nv_billbook.flats_registry import FlatsRegistry
from nv_billbook.parser import ParsedStatement
from nv_billbook.reconciliation import build_maintenance_reconciliation

MONEY_COLUMNS = ("debit", "credit", "amount", "balance")
SUMMARY_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
ALT_ROW_FILL = PatternFill("solid", fgColor="F7F9FB")
GREEN_FILL = PatternFill("solid", fgColor="E2F0D9")
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
RED_FILL = PatternFill("solid", fgColor="FCE4D6")
BLUE_FILL = PatternFill("solid", fgColor="DDEBF7")
TITLE_FONT = Font(bold=True, size=14, color="FFFFFF")
HEADER_FONT = Font(bold=True)
MUTED_FONT = Font(color="666666")
THIN = Side(style="thin", color="D9D9D9")
MED = Side(style="medium", color="B0B0B0")
THIN_GREY = Side(style="thin", color="D9E1F2")
CARD_BORDER = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
SECTION_FILL = PatternFill("solid", fgColor="F2F4F7")
TOTAL_FILL = PatternFill("solid", fgColor="E8EEF7")
CREDIT_TINT = PatternFill("solid", fgColor="F3FAF1")
DEBIT_TINT = PatternFill("solid", fgColor="FFF8F6")
AMOUNT_TINT = PatternFill("solid", fgColor="F5F8FF")
MONEY_HEADERS = {"Debit (₹)", "Credit (₹)", "Amount (₹)", "Balance (₹)", "Expected Maintenance", "Water Bill", "Expected", "Paid", "Amount Due", "Extra Paid"}


def _format_sheet_columns(writer: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame) -> None:
    worksheet = writer.sheets[sheet_name]
    max_widths = {"Narration": 55, "Payee": 35, "Purpose / Type": 30, "Reference": 22}
    for idx, column in enumerate(df.columns, start=1):
        values = [str(column)] + [
            str(value)
            for value in df[column].tolist()
            if value is not None and str(value) != "nan"
        ]
        raw = max(len(value) for value in values) + 2
        cap = max_widths.get(str(column), 28)
        width = min(max(raw, 10), cap)
        worksheet.column_dimensions[get_column_letter(idx)].width = width

    worksheet.freeze_panes = "A2"
    worksheet.sheet_view.showGridLines = False
    if worksheet.max_row >= 1 and worksheet.max_column >= 1:
        worksheet.auto_filter.ref = worksheet.dimensions
        for cell in worksheet[1]:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.border = CARD_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row_number in range(2, worksheet.max_row + 1):
            for cell in worksheet[row_number]:
                header = worksheet.cell(row=1, column=cell.column).value
                cell.border = CELL_BORDER
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=header in {"Narration", "Payee", "Purpose / Type"},
                    horizontal="right" if header in MONEY_HEADERS or header == "SBA (sqft)" else "left",
                )
                if row_number % 2 == 0:
                    cell.fill = ALT_ROW_FILL
                if isinstance(cell.value, (int, float)) and header in MONEY_HEADERS:
                    cell.number_format = "#,##0.00"
                if header == "Credit (₹)" and isinstance(cell.value, (int, float)) and cell.value:
                    cell.fill = CREDIT_TINT if row_number % 2 else PatternFill("solid", fgColor="ECF7E8")
                    cell.font = Font(color="1E6B1E")
                if header == "Debit (₹)" and isinstance(cell.value, (int, float)) and cell.value:
                    cell.fill = DEBIT_TINT if row_number % 2 else PatternFill("solid", fgColor="FFF1EE")
                    cell.font = Font(color="9C0006")
                if header == "Amount Due" and isinstance(cell.value, (int, float)) and cell.value > 0:
                    cell.font = Font(color="9C0006", bold=True)
                if header == "Extra Paid" and isinstance(cell.value, (int, float)) and cell.value > 0:
                    cell.font = Font(color="1F4E79", bold=True)
        worksheet.sheet_properties.pageSetUpPr.fitToPage = True
        worksheet.page_setup.fitToWidth = 1
        worksheet.page_setup.fitToHeight = 0
        worksheet.print_title_rows = "1:1"


def _add_summary_cards(
    worksheet,
    summary_df: pd.DataFrame,
    reconciliation_df: pd.DataFrame | None = None,
) -> None:
    """Add a compact visual snapshot beside the detailed summary table."""
    metrics = {
        str(row["Metric"]): row["Value"]
        for _, row in summary_df.iterrows()
        if str(row["Metric"]).strip()
    }
    if reconciliation_df is not None and "Status" in reconciliation_df:
        metrics["Pending Flats"] = int(
            (reconciliation_df["Status"] == "Pending").sum()
        )
    cards = [
        ("Total Credits (₹)", "Total Credits", BLUE_FILL),
        ("Total Debits (₹)", "Total Debits", RED_FILL),
        ("Closing Balance (₹)", "Closing Balance", GREEN_FILL),
        ("Pending Flats", "Pending Flats", YELLOW_FILL),
    ]
    for index, (metric_key, label, fill) in enumerate(cards):
        start_col = 4 + index * 2
        end_col = start_col + 1
        start_letter = get_column_letter(start_col)
        end_letter = get_column_letter(end_col)
        worksheet.merge_cells(f"{start_letter}2:{end_letter}2")
        worksheet.merge_cells(f"{start_letter}3:{end_letter}4")
        label_cell = worksheet[f"{start_letter}2"]
        value_cell = worksheet[f"{start_letter}3"]
        label_cell.value = label
        value_cell.value = metrics.get(metric_key, 0)
        label_cell.fill = fill
        value_cell.fill = fill
        label_cell.font = Font(bold=True, color="1F4E79")
        value_cell.font = Font(bold=True, size=14)
        label_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
        label_cell.border = CARD_BORDER
        value_cell.border = CARD_BORDER
        if metric_key.endswith("(₹)"):
            value_cell.number_format = "#,##0.00"
        worksheet.column_dimensions[start_letter].width = 16
        worksheet.column_dimensions[end_letter].width = 16


def _add_reconciliation_conditional_formatting(worksheet) -> None:
    headers = {
        cell.value: cell.column
        for cell in worksheet[1]
        if cell.value is not None
    }
    status_col = headers.get("Status")
    flat_col = headers.get("Flat")
    last_row = max(2, worksheet.max_row)
    last_col = get_column_letter(max(1, worksheet.max_column))
    if status_col:
        letter = get_column_letter(status_col)
        full_range = f"A2:{last_col}{last_row}"
        worksheet.conditional_formatting.add(
            full_range,
            FormulaRule(formula=[f'${letter}2="Paid"'], fill=GREEN_FILL),
        )
        worksheet.conditional_formatting.add(
            full_range,
            FormulaRule(formula=[f'${letter}2="Excess"'], fill=BLUE_FILL),
        )
        worksheet.conditional_formatting.add(
            full_range,
            FormulaRule(formula=[f'${letter}2="Pending"'], fill=YELLOW_FILL),
        )
        worksheet.conditional_formatting.add(
            full_range,
            FormulaRule(formula=[f'${letter}2="Short"'], fill=RED_FILL),
        )
        status_range = f"{letter}2:{letter}{last_row}"
        worksheet.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'{letter}2="Paid"'], font=Font(color="1E6B1E", bold=True)),
        )
        worksheet.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'{letter}2="Excess"'], font=Font(color="1F4E79", bold=True)),
        )
        worksheet.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'{letter}2="Pending"'], font=Font(color="9C6500", bold=True)),
        )
        worksheet.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'{letter}2="Short"'], font=Font(color="9C0006", bold=True)),
        )
    if flat_col:
        letter = get_column_letter(flat_col)
        flat_range = f"{letter}2:{letter}{last_row}"
        worksheet.conditional_formatting.add(
            flat_range,
            FormulaRule(formula=[f'{letter}2=""'], fill=PatternFill("solid", fgColor="FFF2CC")),
        )


def _prepare_display_frame(df: pd.DataFrame, txn_type: str) -> pd.DataFrame:
    if df.empty:
        if txn_type == "credit":
            return pd.DataFrame(
                columns=["Date", "Narration", "Reference", "Flat No", "SBA (sqft)", "Payee", "Credit (₹)", "Balance (₹)"]
            )
        if txn_type == "debit":
            return pd.DataFrame(
                columns=["Date", "Narration", "Reference", "Payee", "Purpose / Type", "Debit (₹)", "Balance (₹)"]
            )
        return pd.DataFrame(
            columns=["Date", "Narration", "Reference", "Payee", "Purpose / Type", "Debit (₹)", "Credit (₹)", "Amount (₹)", "Balance (₹)"]
        )

    def _format_date(row: pd.Series) -> str:
        if isinstance(row["date"], date):
            return row["date"].strftime("%d/%m/%Y")
        return str(row.get("date_str", ""))

    if txn_type == "credit":
        display = pd.DataFrame(
            {
                "Date": df.apply(_format_date, axis=1),
                "Narration": df["narration"],
                "Reference": df["reference"],
                "Flat No": df["flat_no"].fillna(""),
                "SBA (sqft)": df.get("sqft", pd.Series(index=df.index, dtype="object")).apply(
                    lambda v: int(v) if pd.notna(v) and str(v).strip() not in ("", "nan") else ""
                ),
                "Payee": df["counterparty"].fillna(""),
            }
        )
        display["Credit (₹)"] = df["credit"]
        display["Balance (₹)"] = df["balance"]
    elif txn_type == "debit":
        display = pd.DataFrame(
            {
                "Date": df.apply(_format_date, axis=1),
                "Narration": df["narration"],
                "Reference": df["reference"],
                "Payee": df["counterparty"].fillna(""),
                "Purpose / Type": df["purpose"].fillna(""),
            }
        )
        display["Debit (₹)"] = df["debit"]
        display["Balance (₹)"] = df["balance"]
    else:
        display = pd.DataFrame(
            {
                "Date": df.apply(_format_date, axis=1),
                "Narration": df["narration"],
                "Reference": df["reference"],
                "Payee": df["counterparty"].fillna(""),
                "Purpose / Type": df["purpose"].fillna(""),
            }
        )
        display["Debit (₹)"] = df["debit"]
        display["Credit (₹)"] = df["credit"]
        display["Amount (₹)"] = df["amount"]
        display["Balance (₹)"] = df["balance"]

    return display


def _build_defaulters_frame(reconciliation_df: pd.DataFrame) -> pd.DataFrame:
    if reconciliation_df.empty:
        return pd.DataFrame(
            columns=["Flat", "Sqft", "Expected", "Paid", "Amount Due", "Status"]
        )
    defaulters = reconciliation_df[
        reconciliation_df["Status"].isin(["Pending", "Short"])
    ].copy()
    if defaulters.empty:
        return pd.DataFrame(
            columns=["Flat", "Sqft", "Expected", "Paid", "Amount Due", "Status"]
        )
    defaulters = defaulters[
        ["Flat", "Sqft", "Expected", "Paid", "Amount Due", "Status"]
    ].sort_values(by=["Flat"], ascending=[True])
    return defaulters.reset_index(drop=True)


def _build_summary_rows(
    parsed: ParsedStatement,
    split: dict[str, pd.DataFrame],
    report_label: str | None = None,
) -> pd.DataFrame:
    all_txn = split["all"]
    credits = split["credits"]
    debits = split["debits"]
    other = split["other"]

    opening_balance = None
    if not all_txn.empty and all_txn.iloc[0]["balance"] is not None:
        first = all_txn.iloc[0]
        opening_balance = (first["balance"] or 0) - first["credit"] + first["debit"]

    closing_balance = None
    if not all_txn.empty:
        closing_balance = all_txn.iloc[-1]["balance"]

    period_label = ""
    if parsed.meta.period_start and parsed.meta.period_end:
        period_label = (
            f"{parsed.meta.period_start.strftime('%d/%m/%Y')} to "
            f"{parsed.meta.period_end.strftime('%d/%m/%Y')}"
        )

    rows = [
        (
            "Report Month",
            report_label
            or (parsed.meta.period_start.strftime("%B %Y") if parsed.meta.period_start else ""),
        ),
        ("Statement Period", period_label),
        ("Source File", parsed.meta.source_file.name),
        ("Account No", parsed.meta.account_no or ""),
        ("", ""),
        ("Opening Balance (₹)", opening_balance),
        ("Total Credits (₹)", credits["credit"].sum() if not credits.empty else 0),
        ("Total Debits (₹)", debits["debit"].sum() if not debits.empty else 0),
        ("Other / Charges (₹)", other["debit"].sum() - other["credit"].sum() if not other.empty else 0),
        ("Net Movement (₹)", all_txn["amount"].sum() if not all_txn.empty else 0),
        ("Closing Balance (₹)", closing_balance),
        ("", ""),
        ("Credit Transactions", len(credits)),
        ("Debit Transactions", len(debits)),
        ("Other Transactions", len(other)),
        ("Total Transactions", len(all_txn)),
    ]

    summary = pd.DataFrame(rows, columns=["Metric", "Value"])

    if not debits.empty:
        summary = pd.concat(
            [summary, pd.DataFrame([("", ""), ("Expense Breakdown", "")], columns=["Metric", "Value"])],
            ignore_index=True,
        )
        category_totals = (
            debits.groupby("category", dropna=False)["debit"]
            .sum()
            .sort_values(ascending=False)
            .reset_index()
        )
        category_totals.columns = ["Metric", "Value"]
        category_totals["Metric"] = "Expense: " + category_totals["Metric"].astype(str)
        summary = pd.concat([summary, category_totals], ignore_index=True)

    if not credits.empty:
        summary = pd.concat(
            [summary, pd.DataFrame([("", ""), ("Income Breakdown", "")], columns=["Metric", "Value"])],
            ignore_index=True,
        )
        income_totals = (
            credits.groupby("category", dropna=False)["credit"]
            .sum()
            .sort_values(ascending=False)
            .reset_index()
        )
        income_totals.columns = ["Metric", "Value"]
        income_totals["Metric"] = "Income: " + income_totals["Metric"].astype(str)
        summary = pd.concat([summary, income_totals], ignore_index=True)

    return summary


def _style_summary_sheet(writer: pd.ExcelWriter, sheet_name: str, summary_df: pd.DataFrame) -> None:
    ws = writer.sheets[sheet_name]
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 6
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = CARD_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    max_abs = 0.0
    for _, row in summary_df.iterrows():
        v = row["Value"]
        if isinstance(v, (int, float)):
            max_abs = max(max_abs, abs(float(v)))

    section = None
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=3):
        label_cell, value_cell, bar_cell = row
        label = label_cell.value
        value = value_cell.value
        is_blank = (label is None or str(label).strip() == "") and (value is None or str(value).strip() == "")
        if is_blank:
            section = None
            continue
        if isinstance(label, str) and label.startswith("Expense: "):
            section = "expense"
            label_cell.value = label.replace("Expense: ", "", 1)
            label_cell.font = Font(color="7A1E1E")
        elif isinstance(label, str) and label.startswith("Income: "):
            section = "income"
            label_cell.value = label.replace("Income: ", "", 1)
            label_cell.font = Font(color="1E5B1E")
        elif isinstance(label, str) and label in ("Metric",):
            section = None
        else:
            if isinstance(label, str) and label.endswith("(₹)"):
                label_cell.font = Font(bold=True)
            if label in ("Net Movement (₹)", "Closing Balance (₹)", "Total Credits (₹)", "Total Debits (₹)"):
                label_cell.font = Font(bold=True, color="1F4E79")

        for cell in row[:2]:
            cell.border = CELL_BORDER
            cell.alignment = Alignment(vertical="center")
        value_cell.alignment = Alignment(horizontal="right", vertical="center")
        if isinstance(value, (int, float)):
            value_cell.number_format = "#,##0.00"
        # row banding / section tint
        row_fill = None
        if section == "expense":
            row_fill = PatternFill("solid", fgColor="FFF7F5")
            label_cell.fill = row_fill
            value_cell.fill = row_fill
        elif section == "income":
            row_fill = PatternFill("solid", fgColor="F6FBF4")
            label_cell.fill = row_fill
            value_cell.fill = row_fill
        elif label_cell.row % 2 == 0:
            row_fill = ALT_ROW_FILL
            label_cell.fill = row_fill
            value_cell.fill = row_fill

        # color key metrics
        if label == "Net Movement (₹)" and isinstance(value, (int, float)):
            color = "1E6B1E" if value >= 0 else "9C0006"
            value_cell.font = Font(bold=True, color=color)
            row_fill = GREEN_FILL if value >= 0 else RED_FILL
            value_cell.fill = row_fill
            label_cell.fill = row_fill
        if label == "Closing Balance (₹)":
            value_cell.font = Font(bold=True, color="1F4E79")
        if label == "Other / Charges (₹)" and isinstance(value, (int, float)) and value > 0:
            value_cell.font = Font(color="9C0006", bold=True)

        # inline bar for breakdown values
        bar_cell.border = CELL_BORDER
        bar_cell.alignment = Alignment(horizontal="left", vertical="center")
        if section in ("expense", "income") and isinstance(value, (int, float)) and max_abs > 0:
            ratio = min(abs(float(value)) / max_abs, 1.0)
            width = max(1, int(ratio * 12))
            bar_cell.value = "█" * width
            bar_cell.font = Font(color="C0504D" if section == "expense" else "4F8A3D", size=9)
            if row_fill is not None:
                bar_cell.fill = row_fill
        else:
            bar_cell.fill = PatternFill("solid", fgColor="FFFFFF")

    # section headers
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=3):
        label = row[0].value
        # detect the header rows inserted as blank-separators followed by first category: add labels via lookup
        pass
    # Add section title rows styling by scanning for known transitions
    # (we'll mark section headers in build step instead; here handle "Expense Breakdown" etc if present)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=3):
        if row[0].value in ("Expense Breakdown", "Income Breakdown"):
            for cell in row:
                cell.font = Font(bold=True, color="1F4E79")
                cell.fill = PatternFill("solid", fgColor="DDEBF7")
                cell.border = CELL_BORDER

    ws.print_title_rows = "1:1"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _append_totals_row(worksheet, label: str = "TOTAL") -> None:
    if worksheet.max_row < 2 or worksheet.max_column < 1:
        return
    headers = {cell.value: idx for idx, cell in enumerate(worksheet[1], start=1)}
    total_row = worksheet.max_row + 1
    label_col = 1
    for name in ("Date", "Flat", "Metric"):
        if name in headers:
            label_col = headers[name]
            break
    for col in range(1, worksheet.max_column + 1):
        header = worksheet.cell(row=1, column=col).value
        cell = worksheet.cell(row=total_row, column=col)
        cell.border = Border(left=THIN, right=THIN, top=MED, bottom=MED)
        cell.fill = TOTAL_FILL
        cell.font = Font(bold=True, color="1F4E79")
        if col == label_col:
            cell.value = label
            cell.alignment = Alignment(horizontal="left", vertical="center")
        elif header in MONEY_HEADERS or header in {"Credit (₹)", "Debit (₹)", "Amount (₹)", "Balance (₹)"}:
            col_letter = get_column_letter(col)
            # skip Balance total (not meaningful) but total others
            if header == "Balance (₹)":
                cell.value = ""
            else:
                cell.value = f"=SUBTOTAL(9,{col_letter}2:{col_letter}{total_row - 1})"
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if header in ("Credit (₹)", "Paid", "Extra Paid"):
                    cell.font = Font(bold=True, color="1E6B1E")
                if header in ("Debit (₹)", "Amount Due"):
                    cell.font = Font(bold=True, color="9C0006")
        else:
            cell.value = ""
    worksheet.freeze_panes = "A2"


def _style_reconciliation_sheet(worksheet) -> None:
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = CARD_BORDER
    _add_reconciliation_conditional_formatting(worksheet)
    _append_totals_row(worksheet, label="TOTAL")
    headers = {cell.value: idx for idx, cell in enumerate(worksheet[1], start=1)}
    status_idx = headers.get("Status")
    if not status_idx:
        return
    last = worksheet.max_row
    start_col = worksheet.max_column + 2
    for i, v in enumerate(["Status", "Count"], start=start_col):
        c = worksheet.cell(row=1, column=i, value=v)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.border = CARD_BORDER
        c.alignment = Alignment(horizontal="center")
    ws_letter = get_column_letter(status_idx)
    data_end = max(2, last - 1)
    for r_i, (status, fill, color) in enumerate([
        ("Paid", GREEN_FILL, "1E6B1E"),
        ("Pending", YELLOW_FILL, "9C6500"),
        ("Short", RED_FILL, "9C0006"),
        ("Excess", BLUE_FILL, "1F4E79"),
    ], start=2):
        sc = worksheet.cell(row=r_i, column=start_col, value=status)
        vc = worksheet.cell(row=r_i, column=start_col + 1,
                            value=f'=COUNTIF({ws_letter}2:{ws_letter}{data_end},"{status}")')
        sc.fill = fill
        sc.font = Font(bold=True, color=color)
        sc.border = CELL_BORDER
        vc.fill = fill
        vc.font = Font(bold=True, color=color)
        vc.border = CELL_BORDER
        vc.alignment = Alignment(horizontal="center")
    worksheet.column_dimensions[get_column_letter(start_col)].width = 12
    worksheet.column_dimensions[get_column_letter(start_col + 1)].width = 10


def _style_defaulters_sheet(worksheet) -> None:
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = CARD_BORDER
    headers = {cell.value: idx for idx, cell in enumerate(worksheet[1], start=1)}
    status_idx = headers.get("Status")
    last_row = max(2, worksheet.max_row)
    last_col = get_column_letter(max(1, worksheet.max_column))
    if status_idx:
        letter = get_column_letter(status_idx)
        full_range = f"A2:{last_col}{last_row}"
        worksheet.conditional_formatting.add(
            full_range,
            FormulaRule(formula=[f'${letter}2="Pending"'], fill=YELLOW_FILL),
        )
        worksheet.conditional_formatting.add(
            full_range,
            FormulaRule(formula=[f'${letter}2="Short"'], fill=RED_FILL),
        )
        status_range = f"{letter}2:{letter}{last_row}"
        worksheet.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'{letter}2="Pending"'], font=Font(color="9C6500", bold=True)),
        )
        worksheet.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'{letter}2="Short"'], font=Font(color="9C0006", bold=True)),
        )
    _append_totals_row(worksheet, label="TOTAL DUE")


def _add_generated_note(ws) -> None:
    # place note at top-right of summary
    note_col = 12  # L
    cell = ws.cell(row=1, column=note_col)
    cell.value = f"Generated: {datetime.now().strftime('%d %b %Y %H:%M')}"
    cell.font = Font(italic=True, color="D6DCE4", size=9)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells(start_row=1, start_column=note_col, end_row=1, end_column=note_col + 2)


def write_monthly_report(
    parsed: ParsedStatement,
    split: dict[str, pd.DataFrame],
    config: Config,
    report_month: str,
    flats_registry: FlatsRegistry | None = None,
    water_bill_per_month: object | None = None,
    period_months: int = 1,
    report_label: str | None = None,
    combined_report: bool = False,
) -> Path:
    """Write a monthly workbook and return the output path."""
    config.output_dir.mkdir(parents=True, exist_ok=True)
    output_path = config.output_dir / f"{report_month}_summary.xlsx"

    summary_df = _build_summary_rows(parsed, split, report_label=report_label)
    credits_df = _prepare_display_frame(split["credits"], "credit")
    debits_df = _prepare_display_frame(split["debits"], "debit")
    other_df = _prepare_display_frame(split["other"], "other")
    all_df = _prepare_display_frame(split["all"], "all")
    reconciliation_df = (
        build_maintenance_reconciliation(
            split["credits"],
            flats_registry,
            water_bill_per_month=water_bill_per_month,
            period_months=period_months,
        )
        if flats_registry
        else pd.DataFrame()
    )
    defaulters_df = _build_defaulters_frame(reconciliation_df)
    if not reconciliation_df.empty:
        pending_count = int(reconciliation_df["Status"].isin(["Pending", "Short"]).sum())
        due_amount = float(reconciliation_df["Amount Due"].sum())
        extra = pd.DataFrame(
            [
                ("", ""),
                ("Maintenance Defaulters", pending_count),
                ("Maintenance Amount Due (₹)", due_amount),
            ],
            columns=["Metric", "Value"],
        )
        summary_df = pd.concat([summary_df, extra], ignore_index=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        if not reconciliation_df.empty:
            defaulters_df.to_excel(writer, sheet_name="Defaulters", index=False)
        credits_df.to_excel(writer, sheet_name="Credits", index=False)
        debits_df.to_excel(writer, sheet_name="Debits", index=False)
        if not other_df.empty:
            other_df.to_excel(writer, sheet_name="Other", index=False)
        all_df.to_excel(writer, sheet_name="All Transactions", index=False)
        if not reconciliation_df.empty:
            reconciliation_df.to_excel(writer, sheet_name="Maintenance Reconciliation", index=False)

        for sheet_name, frame in (
            ("Defaulters", defaulters_df),
            ("Credits", credits_df),
            ("Debits", debits_df),
            ("Other", other_df),
            ("All Transactions", all_df),
        ):
            if sheet_name in writer.sheets:
                _format_sheet_columns(writer, sheet_name, frame)
                if sheet_name != "Defaulters":
                    _append_totals_row(writer.sheets[sheet_name])

        if "Defaulters" in writer.sheets:
            _style_defaulters_sheet(writer.sheets["Defaulters"])

        if "Maintenance Reconciliation" in writer.sheets:
            _format_sheet_columns(writer, "Maintenance Reconciliation", reconciliation_df)
            _style_reconciliation_sheet(writer.sheets["Maintenance Reconciliation"])

        summary_sheet = writer.sheets["Summary"]
        _style_summary_sheet(writer, "Summary", summary_df)
        summary_sheet.insert_rows(1, 2)
        summary_sheet["A1"] = config.society_name
        summary_sheet["A1"].font = TITLE_FONT
        summary_sheet["A1"].fill = SUMMARY_FILL
        summary_sheet["A1"].alignment = Alignment(horizontal="left", vertical="center")
        summary_sheet.row_dimensions[1].height = 26
        report_kind = "Combined Bank Report" if combined_report else "Monthly Bank Report"
        summary_sheet["A2"] = f"{report_kind} — {report_month}"
        summary_sheet["A2"].font = Font(bold=True, size=11, color="444444")
        summary_sheet["A2"].alignment = Alignment(horizontal="left", vertical="center")
        summary_sheet.merge_cells("A1:K1")
        summary_sheet.merge_cells("A2:C2")
        _add_generated_note(summary_sheet)
        _add_summary_cards(summary_sheet, summary_df, reconciliation_df if not reconciliation_df.empty else None)
        summary_sheet.freeze_panes = "A4"

        tab_colors = {
            "Summary": "1F4E79",
            "Defaulters": "C62828",
            "Credits": "2E7D32",
            "Debits": "B71C1C",
            "Other": "757575",
            "All Transactions": "546E7A",
            "Maintenance Reconciliation": "F57C00",
        }
        for name, color in tab_colors.items():
            if name in writer.sheets:
                writer.sheets[name].sheet_properties.tabColor = color

    return output_path
