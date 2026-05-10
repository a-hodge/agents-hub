from __future__ import annotations

import hashlib
import json
import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl
import pypdfium2 as pdfium
import pytesseract
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


pytesseract.pytesseract.tesseract_cmd = (
    r"C:\Users\AdamHodge\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"
)

CASE_ROOT = Path(__file__).resolve().parents[3]
STATEMENTS_DIR = CASE_ROOT / "_organized" / "REPLACE_WITH_FOLDER"
ANALYSIS_DIR = Path(__file__).resolve().parent
OCR_CACHE_DIR = Path(r"C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\_ocr_cache")

CASH_OUTPUT = ANALYSIS_DIR / "REPLACE_cash_activity.xlsx"
HOLDINGS_OUTPUT = ANALYSIS_DIR / "REPLACE_holdings_activity.xlsx"

ACCOUNT_NUMBER = "REPLACE_ACCOUNT_NUMBER"
ACCOUNT_NAME = "REPLACE_ACCOUNT_NAME"

STATEMENT_RE = re.compile(
    r"Statement (?:Date|Period)\s+([A-Z][a-z]{2})\s+(\d{1,2})\s*-\s*([A-Z][a-z]{2})\s+(\d{1,2}),?\s*(\d{4})"
)
SUMMARY_FIELD_RE = re.compile(
    r"(Beginning Value|Assets Added to Account|Assets Withdrawn from Account|"
    r"Fees and Charges|Change In Value|Ending Value)\s+\$?(-?[\d,]+\.\d{2})",
    re.IGNORECASE,
)
DATE_LINE_RE = re.compile(r"^(\d{1,2})/(\d{2})\s+(.*)$")

MONTHS = {
    "Jan": 1,
    "Feb": 2,
    "Mar": 3,
    "Apr": 4,
    "May": 5,
    "Jun": 6,
    "Jul": 7,
    "Aug": 8,
    "Sep": 9,
    "Oct": 10,
    "Nov": 11,
    "Dec": 12,
}


@dataclass
class CashTxn:
    statement_end: datetime
    settlement_date: datetime
    txn_type: str
    description: str
    amount: float


@dataclass
class SecurityTxn:
    statement_end: datetime
    settlement_date: datetime
    txn_type: str
    security_name: str
    quantity: float | None
    price: float | None
    amount: float | None
    cost_basis: float | None = None
    gain_loss: float | None = None


@dataclass
class HoldingSnapshot:
    statement_end: datetime
    asset_class: str
    security_name: str
    symbol: str | None
    quantity: float | None
    price_per_unit: float | None
    ending_market_value: float | None
    beginning_market_value: float | None = None
    cost_basis: float | None = None
    unrealized_gain_loss: float | None = None


@dataclass
class StatementResult:
    file_name: str
    period_start: datetime
    period_end: datetime
    beginning_value: float
    ending_value: float
    assets_added: float
    assets_withdrawn: float
    fees_and_charges: float
    change_in_value: float
    closing_cash_balance: float | None
    holdings: list[HoldingSnapshot] = field(default_factory=list)
    cash_txns: list[CashTxn] = field(default_factory=list)
    security_txns: list[SecurityTxn] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def cache_path_for(path: Path) -> Path:
    return OCR_CACHE_DIR / f"{sha256_file(path)}.json"


def clean_text(text: str) -> str:
    text = text.replace("\r", "\n")
    text = text.replace("â€”", "-").replace("â€“", "-")
    text = text.replace("Obigs", "Oblgs")
    text = text.replace("~", "-")
    text = text.replace("|", " | ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text


def parse_money(text: str) -> float:
    raw = text.replace("$", "").replace(",", "").replace(" ", "").replace("~", "-")
    if "." not in raw:
        sign = "-" if raw.startswith("-") else ""
        digits = raw[1:] if sign else raw
        if digits.isdigit() and len(digits) > 2:
            raw = f"{sign}{digits[:-2]}.{digits[-2:]}"
    return float(raw)


def parse_quantity(text: str) -> float:
    return float(text.replace(",", ""))


def load_cached_pages(path: Path) -> list[str] | None:
    cache_path = cache_path_for(path)
    if not cache_path.exists():
        return None
    data = json.loads(cache_path.read_text(encoding="utf-8"))
    pages = data.get("pages")
    if not isinstance(pages, list):
        return None
    return [str(page) for page in pages]


def ocr_pdf(path: Path) -> list[str]:
    pdf = pdfium.PdfDocument(str(path))
    try:
        pages: list[str] = []
        for idx in range(len(pdf)):
            image = pdf[idx].render(scale=2.0).to_pil()
            pages.append(pytesseract.image_to_string(image))
        return pages
    finally:
        pdf.close()


def get_pages(path: Path) -> list[str]:
    cached = load_cached_pages(path)
    if cached:
        return cached
    pages = ocr_pdf(path)
    cache_path = cache_path_for(path)
    cache_path.write_text(json.dumps({"pages": pages}, ensure_ascii=False), encoding="utf-8")
    return pages


def parse_statement_dates(page1: str) -> tuple[datetime, datetime]:
    match = STATEMENT_RE.search(page1)
    if not match:
        raise ValueError("Could not parse statement dates")
    start_month, start_day, end_month, end_day, year = match.groups()
    start = datetime(int(year), MONTHS[start_month], int(start_day))
    end = datetime(int(year), MONTHS[end_month], int(end_day))
    if end < start:
        end = datetime(int(year) + 1, MONTHS[end_month], int(end_day))
    return start, end


def parse_summary_fields(text: str) -> dict[str, float]:
    values = {
        "Beginning Value": 0.0,
        "Assets Added to Account": 0.0,
        "Assets Withdrawn from Account": 0.0,
        "Fees and Charges": 0.0,
        "Change In Value": 0.0,
        "Ending Value": 0.0,
    }
    for label, value in SUMMARY_FIELD_RE.findall(text):
        values[label] = parse_money(value)
    return values


def normalize_activity_lines(text: str) -> list[str]:
    if "Investment and Other Activity by Date" in text:
        section = text.split("Investment and Other Activity by Date", 1)[1]
    elif "Investment and Other Activity" in text:
        section = text.split("Investment and Other Activity", 1)[1]
    else:
        return []

    for marker in [
        "Pending Trades",
        "201 Progress Parkway",
        "101. Progress Parkway",
        "11 Progress Parkway",
        "Your Relationship and Mailing Group",
    ]:
        if marker in section:
            section = section.split(marker, 1)[0]

    lines = [line.strip() for line in section.splitlines() if line.strip()]
    normalized: list[str] = []
    pending: str | None = None
    pending_buy: str | None = None

    for line in lines:
        if line.lower().startswith("date"):
            continue
        if line.startswith("Buy "):
            pending_buy = line
            continue
        if pending_buy and DATE_LINE_RE.match(line):
            mm, dd, body = DATE_LINE_RE.match(line).groups()
            if body.strip() in {"to Maturity", "Maturity"} or body.strip().endswith("Maturity"):
                normalized.append(f"{mm}/{dd} {pending_buy}")
                pending_buy = None
                continue
        if re.match(r"^\d{1,2}/\d{2}\s+rate$", line, re.IGNORECASE):
            continue
        if "Shares at Daily Accrual" in line and not DATE_LINE_RE.match(line):
            pending = line
            continue
        if pending and DATE_LINE_RE.match(line):
            normalized.append(f"{line} {pending}")
            pending = None
            continue
        if DATE_LINE_RE.match(line):
            normalized.append(line)
        elif pending:
            pending = f"{pending} {line}"
        elif normalized:
            normalized[-1] = f"{normalized[-1]} {line}"

    return normalized


def parse_activity(text: str, period_end: datetime) -> tuple[list[CashTxn], list[SecurityTxn], list[str]]:
    cash_txns: list[CashTxn] = []
    security_txns: list[SecurityTxn] = []
    warnings: list[str] = []

    for line in normalize_activity_lines(text):
        match = DATE_LINE_RE.match(line)
        if not match:
            warnings.append(f"Unparsed activity line: {line}")
            continue

        month, day, body = match.groups()
        tx_date = datetime(period_end.year, int(month), int(day))
        if tx_date > period_end:
            tx_date = datetime(period_end.year - 1, int(month), int(day))

        amount_match = re.search(r"([~-]?\$?[\d,]+\.\d{2})\s*$", body)
        amount = parse_money(amount_match.group(1)) if amount_match else None
        desc = body[: amount_match.start()].strip() if amount_match else body
        desc = re.sub(r"^[~-]+\s*", "", desc)
        desc = re.sub(r"\s+", " ", desc).strip()

        if desc.startswith("Electronic Transfer from") or desc.startswith("Transfer from"):
            if amount is not None:
                cash_txns.append(CashTxn(period_end, tx_date, "Deposit", desc, amount))
            continue
        if desc.startswith("Transfer to") or desc.startswith("Direct Payment to"):
            if amount is not None:
                cash_txns.append(CashTxn(period_end, tx_date, "Transfer", desc, amount))
            continue
        if desc.startswith("Interest at the Rate of"):
            if amount is not None:
                cash_txns.append(CashTxn(period_end, tx_date, "Interest", desc, amount))
            continue
        if desc.startswith("Dividend on"):
            if amount is not None:
                cash_txns.append(CashTxn(period_end, tx_date, "Dividend", desc, amount))
            continue
        if desc.startswith("Long Term Capital Gain on"):
            if amount is not None:
                cash_txns.append(CashTxn(period_end, tx_date, "Capital Gain", desc, amount))
            continue
        if desc.startswith("Redeemed ") and "Matured Security" in desc:
            sell_amount_match = re.search(r"([~-]?[\d,]+\.\d{2})", desc.split("Matured Security", 1)[1])
            sell_amount = parse_money(sell_amount_match.group(1)) if sell_amount_match else None
            qty_match = re.search(r"Matured Security\s+-?([\d,]+)", desc)
            quantity = parse_quantity(qty_match.group(1)) if qty_match else None
            security_name = desc.split("Matured Security", 1)[0].replace("Redeemed", "", 1).strip()
            if sell_amount is not None:
                security_txns.append(SecurityTxn(period_end, tx_date, "Sell", security_name, quantity, None, sell_amount))
            interest_inline = re.search(r"@\s*([\d,]+\.\d{2})$", desc)
            if interest_inline:
                cash_txns.append(
                    CashTxn(period_end, tx_date, "Interest", f"Interest on {security_name}", parse_money(interest_inline.group(1)))
                )
            continue

        # TODO: add Buy / Sell / Reinvestment parsing using the validated patterns from x2796/x6798.
        warnings.append(f"Unhandled activity line: {line}")

    return cash_txns, security_txns, warnings


def parse_holdings(text: str, period_end: datetime) -> tuple[list[HoldingSnapshot], float | None, list[str]]:
    # TODO: Implement provider-specific holdings parsing for Stocks / Mutual Funds / CDs / cash sweep.
    # Return holdings, closing_cash_balance, warnings.
    return [], None, []


def parse_statement(path: Path) -> StatementResult:
    pages = [clean_text(page) for page in get_pages(path)]
    start_idx = None
    for idx, page in enumerate(pages):
        if ACCOUNT_NUMBER in page and "Value Summary" in page:
            start_idx = idx
            break
    if start_idx is None:
        for idx, page in enumerate(pages):
            if ACCOUNT_NUMBER in page:
                start_idx = idx
                break
    if start_idx is None:
        raise ValueError(f"Could not find account-specific pages in {path.name}")

    account_pages = pages[start_idx:]
    statement_text = "\n".join(account_pages)
    period_start, period_end = parse_statement_dates(account_pages[0])
    summary = parse_summary_fields(statement_text)
    holdings, closing_cash_balance, holdings_warnings = parse_holdings(statement_text, period_end)
    cash_txns, security_txns, activity_warnings = parse_activity(statement_text, period_end)

    return StatementResult(
        file_name=path.name,
        period_start=period_start,
        period_end=period_end,
        beginning_value=summary["Beginning Value"],
        ending_value=summary["Ending Value"],
        assets_added=summary["Assets Added to Account"],
        assets_withdrawn=summary["Assets Withdrawn from Account"],
        fees_and_charges=summary["Fees and Charges"],
        change_in_value=summary["Change In Value"],
        closing_cash_balance=closing_cash_balance,
        holdings=holdings,
        cash_txns=cash_txns,
        security_txns=security_txns,
        warnings=holdings_warnings + activity_warnings,
    )


def autosize(ws) -> None:
    for col in range(1, ws.max_column + 1):
        width = max(len(str(ws.cell(row, col).value or "")) for row in range(1, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 2, 12), 48)


def write_cash_workbook(results: list[StatementResult]) -> None:
    wb = openpyxl.Workbook()
    summary_ws = wb.active
    summary_ws.title = "Account Summary"
    tx_ws = wb.create_sheet("Cash Transactions")
    warn_ws = wb.create_sheet("Warnings")

    summary_ws.append([
        "Period Start", "Statement Date", "Account Number", "Account Name",
        "Beginning Value", "Ending Value", "Additions", "Deposits", "Contributions",
        "Subtractions", "Exchanges Out", "Distributions", "Transaction Costs",
        "Change in Investment Value", "Dividends", "Interest", "Total Income",
        "Securities Bought", "Securities Sold", "Closing Cash Balance",
    ])
    tx_ws.append([
        "Statement Date", "Account Number", "Settlement Date", "Type",
        "Description", "Amount", "Ending Balance", "Running Total",
    ])
    warn_ws.append(["Filename", "Account", "Category", "Message"])
    summary_ws.freeze_panes = tx_ws.freeze_panes = warn_ws.freeze_panes = "A2"

    for cell in summary_ws[1] + tx_ws[1] + warn_ws[1]:
        cell.font = Font(bold=True)

    tx_row = 2
    for result in results:
        summary_ws.append([
            result.period_start, result.period_end, ACCOUNT_NUMBER, ACCOUNT_NAME,
            result.beginning_value, result.ending_value, result.assets_added, 0.0, 0.0,
            result.assets_withdrawn, 0.0, 0.0, result.fees_and_charges, result.change_in_value,
            0.0, 0.0, 0.0, 0.0, 0.0, result.closing_cash_balance,
        ])
        combined = []
        for txn in result.cash_txns:
            combined.append((txn.settlement_date, txn.txn_type, txn.description, txn.amount))
        for txn in result.security_txns:
            if txn.amount is not None:
                combined.append((txn.settlement_date, txn.txn_type, f"{txn.txn_type} {txn.security_name}", txn.amount))

        for settlement_date, txn_type, description, amount in sorted(combined, key=lambda x: (x[0], 0 if x[3] >= 0 else 1)):
            tx_ws.append([result.period_end, ACCOUNT_NUMBER, settlement_date, txn_type, description, amount, None, None])
            if tx_row == 2:
                tx_ws.cell(tx_row, 8, f"=+G{tx_row}+F{tx_row}")
            else:
                tx_ws.cell(tx_row, 8, f'=IF(D{tx_row}="Balance",H{tx_row-1},H{tx_row-1}+F{tx_row})')
            tx_row += 1

        tx_ws.append([result.period_end, ACCOUNT_NUMBER, result.period_end, "Balance", "Ending Balance", None, result.closing_cash_balance, None])
        if tx_row == 2:
            tx_ws.cell(tx_row, 8, f"=+G{tx_row}+F{tx_row}")
        else:
            tx_ws.cell(tx_row, 8, f'=IF(D{tx_row}="Balance",H{tx_row-1},H{tx_row-1}+F{tx_row})')
        tx_row += 1

        for warning in result.warnings:
            warn_ws.append([result.file_name, ACCOUNT_NUMBER, "parse", warning])

    for ws in [summary_ws, tx_ws, warn_ws]:
        autosize(ws)
    wb.save(CASH_OUTPUT)


def write_holdings_workbook(results: list[StatementResult]) -> None:
    wb = openpyxl.Workbook()
    holdings_ws = wb.active
    holdings_ws.title = "Holdings Snapshot"
    sec_ws = wb.create_sheet("Securities Transactions")
    warn_ws = wb.create_sheet("Warnings")

    holdings_ws.append([
        "Statement Date", "Account Number", "Asset Class", "Security Name", "Symbol",
        "Quantity", "Price Per Unit", "Beginning Market Value", "Ending Market Value",
        "Cost Basis", "Unrealized Gain/Loss",
    ])
    sec_ws.append([
        "Statement Date", "Account Number", "Settlement Date", "Type", "Security Name",
        "CUSIP", "Quantity", "Price", "Cost Basis", "Amount", "Gain/Loss",
    ])
    warn_ws.append(["Filename", "Account", "Category", "Message"])

    for cell in holdings_ws[1] + sec_ws[1] + warn_ws[1]:
        cell.font = Font(bold=True)

    for result in results:
        for holding in result.holdings:
            holdings_ws.append([
                holding.statement_end, ACCOUNT_NUMBER, holding.asset_class, holding.security_name, holding.symbol,
                holding.quantity, holding.price_per_unit, holding.beginning_market_value, holding.ending_market_value,
                holding.cost_basis, holding.unrealized_gain_loss,
            ])
        for txn in result.security_txns:
            sec_ws.append([
                result.period_end, ACCOUNT_NUMBER, txn.settlement_date, txn.txn_type, txn.security_name,
                None, txn.quantity, txn.price, txn.cost_basis, txn.amount, txn.gain_loss,
            ])
        for warning in result.warnings:
            warn_ws.append([result.file_name, ACCOUNT_NUMBER, "parse", warning])

    for ws in [holdings_ws, sec_ws, warn_ws]:
        autosize(ws)
    wb.save(HOLDINGS_OUTPUT)


def main() -> None:
    paths = sorted(STATEMENTS_DIR.glob("*.pdf"))
    results = [parse_statement(path) for path in paths]
    results.sort(key=lambda x: x.period_end)

    seen_periods: dict[datetime, str] = {}
    for result in results:
        prior = seen_periods.get(result.period_end)
        if prior:
            result.warnings.append(f"Duplicate statement period also seen in {prior}")
        else:
            seen_periods[result.period_end] = result.file_name

    for prev, curr in zip(results, results[1:]):
        if prev.period_end != curr.period_end and round(prev.ending_value, 2) != round(curr.beginning_value, 2):
            curr.warnings.append(
                f"Continuity gap from {prev.period_end:%Y-%m-%d}: prior ending {prev.ending_value:,.2f} vs current beginning {curr.beginning_value:,.2f}"
            )

    write_cash_workbook(results)
    write_holdings_workbook(results)
    print(f"Wrote {CASH_OUTPUT}")
    print(f"Wrote {HOLDINGS_OUTPUT}")


if __name__ == "__main__":
    main()
