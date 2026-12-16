"""Convert HDFC PDF statements into a simple Excel transaction sheet."""

from __future__ import annotations

import argparse
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import pdfplumber


DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{2,4}")
TRANSACTION_RE = re.compile(
    r"^(?P<date>\d{2}/\d{2}/\d{2,4})\s+"
    r"(?P<body>.*?)\s+"
    r"(?P<ref>[A-Za-z0-9/._-]{6,})\s+"
    r"(?P<value_date>\d{2}/\d{2}/\d{2,4})\s+"
    r"(?P<amounts>[\d,]+\.\d{2}(?:\s+[\d,]+\.\d{2}){1,2})(?:\s+(?P<tail>.*))?$"
)
HEADER_MARKERS = {"date", "narration", "chq./ref.no.", "valuedt", "withdrawalamt.", "depositamt."}


def _clean_text(value: object) -> str:
    text = "" if value is None else str(value).strip()
    return "" if text.lower() == "nan" else text


def _to_number(value: str | None) -> float | None:
    if not value:
        return None
    return float(value.replace(",", ""))


def _split_cell_lines(value: object) -> list[str]:
    text = "" if value is None else str(value).replace("\r", "")
    if not text.strip() or text.strip().lower() == "nan":
        return [""]
    parts = [part.strip() for part in text.split("\n")]
    return parts if any(part for part in parts) else [""]


def _normalize_lines(text: str) -> list[str]:
    lines = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        line = re.sub(r"\s+", " ", line)
        lines.append(line)
    return lines


def _is_footer_line(line: str) -> bool:
    compact = re.sub(r"\s+", "", line).lower()
    markers = (
        "statementsummary",
        "generatedon:",
        "generatedby:",
        "requestingbranchcode:",
        "hdfcbanklimited",
        "*closingbalanceincludes",
        "contentsofthisstatementwillbeconsideredcorrect",
        "stateaccountbranchgstn:",
        "registeredofficeaddress:",
    )
    return any(marker in compact for marker in markers)


def _extract_transaction_lines(lines: list[str]) -> list[str]:
    transactions: list[str] = []
    current: list[str] = []

    for line in lines:
        lower = line.lower()
        if lower.startswith("page no."):
            continue
        if lower.startswith("from :") or lower.startswith("accountbranch :"):
            continue
        if HEADER_MARKERS.issubset({part.lower() for part in line.split()}):
            continue
        if _is_footer_line(line):
            if current:
                transactions.append(" ".join(current))
                current = []
            continue

        if DATE_RE.match(line):
            if current:
                transactions.append(" ".join(current))
            current = [line]
        else:
            if current:
                current.append(line)

    if current:
        transactions.append(" ".join(current))
    return transactions


def _extract_narrations_by_ref(lines: list[str]) -> dict[str, list[str]]:
    """Map reference numbers to narration text from text-extracted PDF lines."""
    narrations: dict[str, list[str]] = {}
    current_ref: str | None = None
    current_parts: list[str] = []

    def flush() -> None:
        nonlocal current_ref, current_parts
        if current_ref and current_parts:
            narrations.setdefault(current_ref, []).append(
                re.sub(r"\s+", " ", " ".join(current_parts)).strip()
            )
        current_ref = None
        current_parts = []

    for line in lines:
        lower = line.lower()
        if lower.startswith("page no."):
            continue
        if lower.startswith("from :") or lower.startswith("accountbranch :"):
            continue
        if HEADER_MARKERS.issubset({part.lower() for part in line.split()}):
            continue

        if DATE_RE.match(line):
            flush()
            match = re.match(
                r"^(?P<date>\d{2}/\d{2}/\d{2,4})\s+(?P<body>.*?)\s+"
                r"(?P<ref>\d{10,})\s+(?P<value_date>\d{2}/\d{2}/\d{2,4})\s+"
                r"(?P<amounts>[\d,]+\.\d{2}(?:\s+[\d,]+\.\d{2}){0,2}).*$",
                line,
            )
            if match:
                current_ref = match.group("ref")
                current_parts = [match.group("body").strip()]
            else:
                current_ref = None
                current_parts = []
        elif current_ref:
            current_parts.append(line.strip())

    flush()
    return narrations


def _first_transaction_type(page) -> str:
    """Read the first row's debit/credit side when no prior balance exists."""
    try:
        tables = page.extract_tables()
    except Exception:
        return ""
    for table in tables:
        if not table:
            continue
        header = [_clean_text(value).lower().replace(" ", "") for value in table[0]]
        if "withdrawalamt." not in header or "depositamt." not in header:
            continue
        withdrawal_index = header.index("withdrawalamt.")
        deposit_index = header.index("depositamt.")
        for row in table[1:]:
            if not row or not _clean_text(row[0]):
                continue
            withdrawal = _clean_text(row[withdrawal_index]) if withdrawal_index < len(row) else ""
            deposit = _clean_text(row[deposit_index]) if deposit_index < len(row) else ""
            if withdrawal and not deposit:
                return "Debit"
            if deposit and not withdrawal:
                return "Credit"
    return ""


def _header_key(value: object) -> str:
    return re.sub(r"[^a-z]", "", _clean_text(value).lower())


def _extract_table_rows(page, narration_by_ref: dict[str, list[str]] | None = None) -> list[dict[str, object]]:
    """Extract transaction rows from the PDF table without column interleaving."""
    rows: list[dict[str, object]] = []
    narration_by_ref = narration_by_ref or {}
    try:
        tables = page.extract_tables()
    except Exception:
        return rows

    for table in tables:
        if not table:
            continue
        header_index = None
        indexes: dict[str, int] = {}
        for row_index, header_row in enumerate(table[:3]):
            keys = [_header_key(value) for value in header_row]
            candidates = {
                "date": next((i for i, key in enumerate(keys) if key == "date"), None),
                "narration": next((i for i, key in enumerate(keys) if key == "narration"), None),
                "reference": next(
                    (i for i, key in enumerate(keys) if "chqrefno" in key or key == "reference"),
                    None,
                ),
                "value_date": next(
                    (i for i, key in enumerate(keys) if key in {"valuedate", "valuedt", "valued"} or ("value" in key and "dt" in key)),
                    None,
                ),
                "withdrawal": next((i for i, key in enumerate(keys) if "withdrawal" in key), None),
                "deposit": next((i for i, key in enumerate(keys) if "deposit" in key), None),
                "closing": next((i for i, key in enumerate(keys) if "closingbalance" in key), None),
            }
            if all(value is not None for value in candidates.values()):
                header_index = row_index
                indexes = {key: int(value) for key, value in candidates.items()}
                break
        if header_index is None:
            # HDFC prints headers only on the first page. Subsequent tables
            # keep the same seven-column layout and begin directly with data.
            first_row = table[0]
            if len(first_row) >= 7 and DATE_RE.match(_clean_text(first_row[0])):
                header_index = -1
                indexes = {
                    "date": 0,
                    "narration": 1,
                    "reference": 2,
                    "value_date": 3,
                    "withdrawal": 4,
                    "deposit": 5,
                    "closing": 6,
                }
            else:
                continue

        for row in table[header_index + 1 :]:
            if not row or indexes["date"] >= len(row):
                continue

            date_lines = [line for line in _split_cell_lines(row[indexes["date"]]) if line]
            if not date_lines or not all(DATE_RE.match(line) for line in date_lines):
                # Fallback to old single-row behavior.
                date_text = _clean_text(row[indexes["date"]])
                if not DATE_RE.match(date_text):
                    continue
                date_lines = [date_text]

            def _column_lines(key: str) -> list[str]:
                return _split_cell_lines(row[indexes[key]]) if indexes[key] < len(row) else [""]

            narration_lines = _column_lines("narration")
            reference_lines = _column_lines("reference")
            value_date_lines = _column_lines("value_date")
            withdrawal_lines = _column_lines("withdrawal")
            deposit_lines = _column_lines("deposit")
            closing_lines = _column_lines("closing")

            count = len(date_lines)
            if count == 1:
                row_items = [
                    (
                        date_lines[0],
                        " ".join(part for part in narration_lines if part),
                        " ".join(part for part in reference_lines if part),
                        " ".join(part for part in value_date_lines if part),
                        " ".join(part for part in withdrawal_lines if part),
                        " ".join(part for part in deposit_lines if part),
                        " ".join(part for part in closing_lines if part),
                    )
                ]
            else:
                def _pick(lines: list[str], index: int) -> str:
                    if not lines:
                        return ""
                    if index < len(lines):
                        return lines[index]
                    # If a column was not split per-transaction, keep it only on first row.
                    return lines[0] if len(lines) == 1 else ""

                row_items = []
                for index in range(count):
                    narration = narration_lines[index] if index < len(narration_lines) else ""
                    reference = reference_lines[index] if index < len(reference_lines) else ""
                    value_date = value_date_lines[index] if index < len(value_date_lines) else _pick(value_date_lines, index)
                    withdrawal = _pick(withdrawal_lines, index)
                    deposit = _pick(deposit_lines, index)
                    closing = _pick(closing_lines, index)
                    row_items.append(
                        (date_lines[index], narration, reference, value_date, withdrawal, deposit, closing)
                    )

            for date_text, narration, reference, value_date, withdrawal_text, deposit_text, closing_text in row_items:
                narration = re.sub(r"\s+", " ", narration).strip()
                reference = reference.strip()
                if reference and reference in narration_by_ref and narration_by_ref[reference]:
                    # Prefer text-extracted narration; table cells often interleave wrapped lines.
                    better = narration_by_ref[reference].pop(0)
                    if better:
                        narration = better
                withdrawal = _to_number(withdrawal_text) or 0.0
                deposit = _to_number(deposit_text) or 0.0
                closing = _to_number(closing_text)
                if deposit > 0 and withdrawal == 0:
                    transaction_type = "Credit"
                    amount = deposit
                elif withdrawal > 0 and deposit == 0:
                    transaction_type = "Debit"
                    amount = withdrawal
                else:
                    transaction_type = ""
                    amount = deposit or withdrawal
                rows.append(
                    {
                        "Date": date_text.strip(),
                        "Narration": narration,
                        "Reference": reference,
                        "Value Date": value_date.strip(),
                        "Withdrawal Amount": withdrawal,
                        "Deposit Amount": deposit,
                        "Amount": amount,
                        "Transaction Type": transaction_type,
                        "Closing Balance": closing,
                    }
                )

        if rows:
            return rows
    return rows


def extract_hdfc_pdf_metadata(pdf_path: Path) -> dict[str, object]:
    """Extract statement period and account number from an HDFC PDF header."""
    period_start = period_end = None
    account_no = None
    with pdfplumber.open(pdf_path) as pdf:
        header_text = "\n".join((page.extract_text() or "") for page in pdf.pages[:2])

    period_match = re.search(
        r"From\s*:\s*(\d{2}/\d{2}/\d{4})\s+To\s*:\s*(\d{2}/\d{2}/\d{4})",
        header_text,
        re.IGNORECASE,
    )
    if period_match:
        period_start = datetime.strptime(period_match.group(1), "%d/%m/%Y").date()
        period_end = datetime.strptime(period_match.group(2), "%d/%m/%Y").date()

    account_match = re.search(r"AccountNo\s*:\s*(\d+)", header_text, re.IGNORECASE)
    if account_match:
        account_no = account_match.group(1)

    return {
        "period_start": period_start,
        "period_end": period_end,
        "account_no": account_no,
    }


def _extract_opening_balance(pdf_path: Path) -> float | None:
    """Extract opening balance from the HDFC statement summary when present."""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    except Exception:
        return None

    match = re.search(
        r"Opening\s*Balance.*?([\d,]+\.\d{2})\s+(\d+)\s+(\d+)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if match:
        return _to_number(match.group(1))

    match = re.search(
        r"([\d,]+\.\d{2})\s+\d+\s+\d+\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}",
        text,
    )
    if match:
        return _to_number(match.group(1))
    return None


def extract_hdfc_pdf_transactions(
    pdf_path: Path,
    max_pages: int | None = None,
) -> pd.DataFrame:
    """Extract transactions, optionally limiting extraction to the first pages."""
    if max_pages is not None and max_pages < 1:
        raise ValueError("max_pages must be at least 1")

    rows: list[dict[str, object]] = []

    with pdfplumber.open(pdf_path) as pdf:
        pages = pdf.pages[:max_pages] if max_pages else pdf.pages
        for page in pages:
            text = ""
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            lines = _normalize_lines(text)
            txns = _extract_transaction_lines(lines)

            text_rows: list[dict[str, object]] = []
            page_prev_balance = rows[-1].get("Closing Balance") if rows else None
            for txn in txns:
                match = TRANSACTION_RE.match(txn)
                if not match:
                    continue
                groups = match.groupdict()
                narration = groups["body"].strip()
                tail = (groups.get("tail") or "").strip()
                if tail:
                    narration = f"{narration} {tail}".strip()
                amounts = [_to_number(part) or 0.0 for part in groups["amounts"].split()]
                withdrawal = deposit = 0.0
                closing = None
                if len(amounts) == 3:
                    withdrawal, deposit, closing = amounts
                elif len(amounts) == 2:
                    amount, closing = amounts
                    prev_balance = (
                        text_rows[-1].get("Closing Balance")
                        if text_rows
                        else page_prev_balance
                    )
                    if prev_balance is None:
                        withdrawal, deposit = 0.0, 0.0
                    else:
                        delta = round(float(closing) - float(prev_balance), 2)
                        if abs(delta - amount) <= 0.02:
                            deposit, withdrawal = amount, 0.0
                        elif abs(delta + amount) <= 0.02:
                            withdrawal, deposit = amount, 0.0
                        elif delta >= 0:
                            deposit, withdrawal = abs(delta), 0.0
                        else:
                            withdrawal, deposit = abs(delta), 0.0
                if deposit > 0 and withdrawal == 0:
                    txn_type = "Credit"
                    amount = deposit
                elif withdrawal > 0 and deposit == 0:
                    txn_type = "Debit"
                    amount = withdrawal
                else:
                    txn_type = ""
                    amount = deposit or withdrawal
                text_rows.append(
                    {
                        "Date": groups["date"],
                        "Narration": narration,
                        "Reference": groups["ref"],
                        "Value Date": groups["value_date"],
                        "Withdrawal Amount": withdrawal,
                        "Deposit Amount": deposit,
                        "Amount": amount,
                        "Transaction Type": txn_type,
                        "Closing Balance": closing,
                    }
                )

            # Prefer text extraction: it preserves row alignment for this HDFC PDF layout.
            if text_rows and len(text_rows) == len(txns):
                rows.extend(text_rows)
                continue

            narration_by_ref = _extract_narrations_by_ref(lines)
            table_rows = _extract_table_rows(page, narration_by_ref=narration_by_ref)
            if table_rows:
                rows.extend(table_rows)
                continue

            rows.extend(text_rows)

    if not rows:
        raise ValueError(f"No transactions found in {pdf_path.name}")

    # Infer amount side for rows where only amount+closing balance were available.
    opening_balance = _extract_opening_balance(pdf_path)
    prev_balance = opening_balance
    for row in rows:
        withdrawal = float(row.get("Withdrawal Amount") or 0.0)
        deposit = float(row.get("Deposit Amount") or 0.0)
        closing = row.get("Closing Balance")
        if closing is not None and prev_balance is not None and withdrawal == 0.0 and deposit == 0.0:
            delta = round(float(closing) - float(prev_balance), 2)
            if delta > 0:
                deposit = delta
            elif delta < 0:
                withdrawal = abs(delta)
            row["Withdrawal Amount"] = withdrawal
            row["Deposit Amount"] = deposit
            if deposit > 0 and withdrawal == 0:
                row["Transaction Type"] = "Credit"
                row["Amount"] = deposit
            elif withdrawal > 0 and deposit == 0:
                row["Transaction Type"] = "Debit"
                row["Amount"] = withdrawal
        if closing is not None:
            prev_balance = float(closing)

    df = pd.DataFrame(rows)
    return df


def convert_pdf_to_excel(
    pdf_path: Path,
    output_path: Path | None = None,
    max_pages: int | None = None,
) -> Path:
    df = extract_hdfc_pdf_transactions(pdf_path, max_pages=max_pages)
    if output_path is None:
        output_path = pdf_path.with_suffix(".xlsx")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Transactions", index=False)
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Convert an HDFC PDF statement into Excel.")
    parser.add_argument("--input", required=True, help="Path to the PDF statement")
    parser.add_argument("--output", help="Optional output .xlsx path")
    parser.add_argument(
        "--max-pages",
        type=int,
        help="Optional limit for debugging; read only the first N PDF pages",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Input file not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    try:
        written = convert_pdf_to_excel(
            input_path,
            Path(args.output) if args.output else None,
            max_pages=args.max_pages,
        )
    except Exception as exc:
        print(f"Failed to convert PDF: {exc}", file=sys.stderr)
        sys.exit(1)

    print(f"Excel file written: {written}")


if __name__ == "__main__":
    main()
