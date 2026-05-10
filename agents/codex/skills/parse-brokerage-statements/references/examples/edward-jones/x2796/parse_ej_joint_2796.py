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
STATEMENTS_DIR = CASE_ROOT / "_organized" / "02_Edward_Jones" / "joint_x96-1-6_x2796"
ANALYSIS_DIR = Path(__file__).resolve().parent
OCR_CACHE_DIR = Path(r"C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\_ocr_cache")

CASH_OUTPUT = ANALYSIS_DIR / "EJ_Joint_2796_cash_activity.xlsx"
HOLDINGS_OUTPUT = ANALYSIS_DIR / "EJ_Joint_2796_holdings.xlsx"

ACCOUNT_NUMBER = "337-22796-1-6"
ACCOUNT_NAME = "Joint Tenants With Right of Survivorship - Select"

STATEMENT_RE = re.compile(
    r"Statement Date\s+([A-Z][a-z]{2})\s+(\d{1,2})\s*-\s*([A-Z][a-z]{2})\s+(\d{1,2}),\s*(\d{4})"
)
SUMMARY_FIELD_RE = re.compile(
    r"(Beginning Value|Assets Added to Account|Assets Withdrawn from Account|"
    r"Fees and Charges|Change In Value|Ending Value)\s+\$?(-?[\d,]+\.\d{2})",
    re.IGNORECASE,
)
NUMBER_RE = re.compile(r"~?-?[\d,]+\.\d{2}")
DATE_LINE_RE = re.compile(r"^(\d{1,2})/(\d{2})\s+(.*)$")
HOLDING_RE = re.compile(
    r"Federated Prime Cash Ob\w+\s+Ws\s+1\.00\s+\|?\s*([\d,]+(?:\.\d+)?)\s+([\d,]+\.\d{2})"
)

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

    @property
    def cash_txn_total(self) -> float:
        return round(sum(txn.amount for txn in self.cash_txns), 2)

    @property
    def security_buy_total(self) -> float:
        return round(
            sum(
                -(txn.amount or 0.0)
                for txn in self.security_txns
                if txn.txn_type in {"Buy", "Reinvestment"} and (txn.amount or 0.0) < 0
            ),
            2,
        )

    @property
    def security_sell_total(self) -> float:
        return round(
            sum(
                txn.amount or 0.0
                for txn in self.security_txns
                if txn.txn_type == "Sell" and (txn.amount or 0.0) > 0
            ),
            2,
        )

    @property
    def dividends_total(self) -> float:
        return round(
            sum(txn.amount for txn in self.cash_txns if txn.txn_type == "Dividend"),
            2,
        )

    @property
    def interest_total(self) -> float:
        return round(
            sum(txn.amount for txn in self.cash_txns if txn.txn_type == "Interest"),
            2,
        )

    @property
    def total_income(self) -> float:
        return round(self.dividends_total + self.interest_total, 2)

    @property
    def additions_minus_withdrawals(self) -> float:
        return round(self.assets_added + self.assets_withdrawn, 2)

    @property
    def summary_recon(self) -> float:
        expected = (
            self.beginning_value
            + self.assets_added
            + self.assets_withdrawn
            - self.fees_and_charges
            + self.change_in_value
        )
        return round(expected - self.ending_value, 2)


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
    text = text.replace("—", "-").replace("–", "-")
    text = text.replace("Obigs", "Oblgs")
    text = text.replace("Obigs", "Oblgs")
    text = text.replace("Obigs", "Oblgs")
    text = text.replace("~", "-")
    text = text.replace("|", " | ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text


def parse_money(text: str) -> float:
    raw = text.replace("$", "").replace(",", "").replace(" ", "").replace("~", "-")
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
    try:
        cache_path.write_text(json.dumps({"pages": pages}, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass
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


def parse_summary(page1: str) -> dict[str, float]:
    fields: dict[str, float] = {}
    for label, value in SUMMARY_FIELD_RE.findall(page1):
        fields[label.lower()] = parse_money(value)
    required = [
        "beginning value",
        "assets added to account",
        "assets withdrawn from account",
        "fees and charges",
        "change in value",
        "ending value",
    ]
    missing = [field for field in required if field not in fields]
    if missing:
        raise ValueError(f"Missing summary fields: {missing}")
    return fields


def parse_closing_cash(page_text: str) -> float | None:
    match = re.search(r"Cash \$([\d,]+\.\d{2})", page_text)
    if match:
        return parse_money(match.group(1))
    return None


def parse_holding(page_text: str, statement_end: datetime) -> list[HoldingSnapshot]:
    holdings: list[HoldingSnapshot] = []
    for qty, value in HOLDING_RE.findall(page_text):
        holdings.append(
            HoldingSnapshot(
                statement_end=statement_end,
                asset_class="Mutual Funds",
                security_name="Federated Prime Cash Oblgs Ws",
                symbol=None,
                quantity=parse_quantity(qty),
                price_per_unit=1.0,
                ending_market_value=parse_money(value),
            )
        )
    return holdings


def parse_activity(text: str, period_end: datetime) -> tuple[list[CashTxn], list[SecurityTxn], list[str]]:
    warnings: list[str] = []
    cash_txns: list[CashTxn] = []
    security_txns: list[SecurityTxn] = []

    if "Investment and Other Activity by Date" not in text:
        warnings.append("Missing activity section")
        return cash_txns, security_txns, warnings

    section = text.split("Investment and Other Activity by Date", 1)[1]
    section = section.split("Your Relationship and Mailing Group", 1)[0]
    lines = [line.strip() for line in section.splitlines() if line.strip()]
    normalized: list[str] = []
    pending: str | None = None

    for line in lines:
        if line.lower().startswith("date"):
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

    for line in normalized:
        match = DATE_LINE_RE.match(line)
        if not match:
            warnings.append(f"Unparsed activity line: {line}")
            continue
        month, day, body = match.groups()
        tx_date = datetime(period_end.year, int(month), int(day))
        if tx_date > period_end:
            tx_date = datetime(period_end.year - 1, int(month), int(day))
        body = body.replace(" .", ".").replace(" ,", ",")
        body = re.sub(r"\s+", " ", body).strip()
        amount_match = re.search(r"([~-]?\$?[\d,]+\.\d{2})\s*$", body)
        amount = parse_money(amount_match.group(1)) if amount_match else None
        desc = body[: amount_match.start()].strip() if amount_match else body
        desc = re.sub(r"^[~-]+\s*", "", desc)

        if desc.startswith("Electronic Transfer from"):
            if amount is None:
                warnings.append(f"Missing amount on transfer line: {line}")
                continue
            cash_txns.append(
                CashTxn(period_end, tx_date, "Deposit", desc, amount)
            )
            continue

        if desc.startswith("Transfer to"):
            if amount is None:
                warnings.append(f"Missing amount on transfer-out line: {line}")
                continue
            cash_txns.append(
                CashTxn(period_end, tx_date, "Transfer", desc, amount)
            )
            continue

        if desc.startswith("Interest at the Rate of"):
            if amount is None:
                warnings.append(f"Missing amount on interest line: {line}")
                continue
            cash_txns.append(
                CashTxn(period_end, tx_date, "Interest", desc, amount)
            )
            continue

        if desc.startswith("Dividend on"):
            if amount is None:
                warnings.append(f"Missing amount on dividend line: {line}")
                continue
            cash_txns.append(
                CashTxn(period_end, tx_date, "Dividend", desc, amount)
            )
            continue

        buy_match = re.match(
            r"Buy Federated Prime Cash Oblgs Ws @ ([\d.]+)\s+([\d,]+(?:\.\d+)?)",
            desc,
            re.IGNORECASE,
        )
        if buy_match:
            price = float(buy_match.group(1))
            quantity = parse_quantity(buy_match.group(2))
            derived_amount = round(-(quantity * price), 2)
            security_txns.append(
                SecurityTxn(
                    period_end,
                    tx_date,
                    "Buy",
                    "Federated Prime Cash Oblgs Ws",
                    quantity,
                    price,
                    derived_amount,
                )
            )
            continue

        sell_match = re.match(
            r"Sell Federated Prime Cash Oblgs Ws @ ([\d.]+)\s+(-?[\d,]+(?:\.\d+)?)",
            desc,
            re.IGNORECASE,
        )
        if sell_match:
            price = float(sell_match.group(1))
            quantity = abs(parse_quantity(sell_match.group(2)))
            derived_amount = round(quantity * price, 2)
            security_txns.append(
                SecurityTxn(
                    period_end,
                    tx_date,
                    "Sell",
                    "Federated Prime Cash Oblgs Ws",
                    quantity,
                    price,
                    derived_amount,
                )
            )
            continue

        reinvest_match = re.match(
            r"Reinvestment into Federated Prime Cash Oblgs Ws @ ([\d.]+)\s+([\d,]+(?:\.\d+)?)",
            desc,
            re.IGNORECASE,
        )
        if reinvest_match:
            price = float(reinvest_match.group(1))
            quantity = parse_quantity(reinvest_match.group(2))
            derived_amount = round(-(quantity * price), 2)
            security_txns.append(
                SecurityTxn(
                    period_end,
                    tx_date,
                    "Reinvestment",
                    "Federated Prime Cash Oblgs Ws",
                    quantity,
                    price,
                    derived_amount,
                )
            )
            continue

        warnings.append(f"Unhandled activity line: {line}")

    return cash_txns, security_txns, warnings


def parse_statement(path: Path) -> StatementResult:
    pages = [clean_text(page) for page in get_pages(path)]
    page1 = pages[0]
    full_text = "\n".join(pages)
    start, end = parse_statement_dates(page1)
    summary = parse_summary(page1)
    closing_cash = None
    holdings: list[HoldingSnapshot] = []
    for page in pages[1:]:
        if closing_cash is None:
            closing_cash = parse_closing_cash(page)
        holdings.extend(parse_holding(page, end))
    if closing_cash is None:
        closing_cash = parse_closing_cash(page1)
    cash_txns, security_txns, warnings = parse_activity(full_text, end)
    return StatementResult(
        file_name=path.name,
        period_start=start,
        period_end=end,
        beginning_value=summary["beginning value"],
        ending_value=summary["ending value"],
        assets_added=summary["assets added to account"],
        assets_withdrawn=summary["assets withdrawn from account"],
        fees_and_charges=summary["fees and charges"],
        change_in_value=summary["change in value"],
        closing_cash_balance=closing_cash,
        holdings=holdings,
        cash_txns=cash_txns,
        security_txns=security_txns,
        warnings=warnings,
    )


def enrich_holdings_beginning_values(results: list[StatementResult]) -> None:
    previous_end: dict[str, float] = {}
    for result in results:
        for holding in result.holdings:
            prior = previous_end.get(holding.security_name)
            holding.beginning_market_value = prior
            previous_end[holding.security_name] = holding.ending_market_value or 0.0


def autosize(ws) -> None:
    for idx, column in enumerate(ws.columns, 1):
        width = 0
        for cell in column:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, len(value))
        ws.column_dimensions[get_column_letter(idx)].width = min(max(width + 2, 12), 42)


def write_cash_workbook(results: list[StatementResult]) -> None:
    wb = openpyxl.Workbook()
    summary_ws = wb.active
    summary_ws.title = "Account Summary"
    tx_ws = wb.create_sheet("Cash Transactions")
    audit_ws = wb.create_sheet("Audit")
    warn_ws = wb.create_sheet("Warnings")

    summary_headers = [
        "Period Start",
        "Statement Date",
        "Account Number",
        "Account Name",
        "Beginning Value",
        "Ending Value",
        "Additions",
        "Deposits",
        "Contributions",
        "Subtractions",
        "Exchanges Out",
        "Distributions",
        "Transaction Costs",
        "Change in Investment Value",
        "Dividends",
        "Interest",
        "Total Income",
        "Securities Bought",
        "Securities Sold",
        "Closing Cash Balance",
    ]
    summary_ws.append(summary_headers)
    summary_ws.freeze_panes = "A2"

    tx_headers = [
        "Statement Date",
        "Account Number",
        "Settlement Date",
        "Type",
        "Description",
        "Amount",
        "Ending Balance",
        "Running Total",
    ]
    tx_ws.append(tx_headers)
    tx_ws.freeze_panes = "A2"

    audit_headers = [
        "Statement Date",
        "Beginning Value",
        "Ending Value",
        "Assets Added",
        "Assets Withdrawn",
        "Fees",
        "Change In Value",
        "Summary Recon",
        "Closing Cash Balance",
        "Non-Security Cash Total",
        "Net Parsed Cash Activity",
        "Security Buy Total",
        "Security Sell Total",
        "Income Total",
    ]
    audit_ws.append(audit_headers)
    audit_ws.freeze_panes = "A2"

    warn_ws.append(["Filename", "Account", "Category", "Message"])

    for cell in summary_ws[1] + tx_ws[1] + audit_ws[1] + warn_ws[1]:
        cell.font = Font(bold=True)

    tx_row = 2
    for result in results:
        deposits = round(
            sum(tx.amount for tx in result.cash_txns if tx.txn_type == "Deposit" and tx.amount > 0),
            2,
        )
        subtractions = round(
            sum(tx.amount for tx in result.cash_txns if tx.txn_type == "Transfer" and tx.amount < 0),
            2,
        )
        summary_ws.append(
            [
                result.period_start,
                result.period_end,
                ACCOUNT_NUMBER,
                ACCOUNT_NAME,
                result.beginning_value,
                result.ending_value,
                result.assets_added,
                deposits,
                0.0,
                subtractions,
                0.0,
                0.0,
                result.fees_and_charges,
                result.change_in_value,
                result.dividends_total,
                result.interest_total,
                result.total_income,
                result.security_buy_total,
                result.security_sell_total,
                result.closing_cash_balance,
            ]
        )

        combined_txns: list[tuple[datetime, str, str, float]] = []
        for txn in result.cash_txns:
            combined_txns.append((txn.settlement_date, txn.txn_type, txn.description, txn.amount))
        for txn in result.security_txns:
            if txn.amount is None:
                continue
            combined_txns.append(
                (
                    txn.settlement_date,
                    txn.txn_type,
                    f"{txn.txn_type} {txn.security_name}",
                    txn.amount,
                )
            )

        for settlement_date, txn_type, description, amount in sorted(
            combined_txns,
            key=lambda x: (x[0], 0 if x[3] >= 0 else 1),
        ):
            tx_ws.append(
                [
                    result.period_end,
                    ACCOUNT_NUMBER,
                    settlement_date,
                    txn_type,
                    description,
                    amount,
                    None,
                    None,
                ]
            )
            if tx_row == 2:
                tx_ws.cell(row=tx_row, column=8, value=f"=+G{tx_row}+F{tx_row}")
            else:
                tx_ws.cell(
                    row=tx_row,
                    column=8,
                    value=f'=IF(D{tx_row}="Balance",H{tx_row-1},H{tx_row-1}+F{tx_row})',
                )
            tx_row += 1

        tx_ws.append(
            [
                result.period_end,
                ACCOUNT_NUMBER,
                result.period_end,
                "Balance",
                "Ending Balance",
                None,
                result.closing_cash_balance,
                None,
            ]
        )
        if tx_row == 2:
            tx_ws.cell(row=tx_row, column=8, value=f"=+G{tx_row}+F{tx_row}")
        else:
            tx_ws.cell(
                row=tx_row,
                column=8,
                value=f'=IF(D{tx_row}="Balance",H{tx_row-1},H{tx_row-1}+F{tx_row})',
            )
        tx_row += 1

        net_parsed_cash = round(sum(txn[3] for txn in combined_txns), 2)
        audit_ws.append(
            [
                result.period_end,
                result.beginning_value,
                result.ending_value,
                result.assets_added,
                result.assets_withdrawn,
                result.fees_and_charges,
                result.change_in_value,
                result.summary_recon,
                result.closing_cash_balance,
                result.cash_txn_total,
                net_parsed_cash,
                result.security_buy_total,
                result.security_sell_total,
                result.total_income,
            ]
        )

        for warning in result.warnings:
            warn_ws.append([result.file_name, ACCOUNT_NUMBER, "parse", warning])

    for ws in [summary_ws, tx_ws, audit_ws]:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, datetime):
                    cell.number_format = "mm/dd/yyyy"
                elif isinstance(cell.value, (int, float)) and cell.column >= 5:
                    cell.number_format = '#,##0.00'
    for ws in [summary_ws, tx_ws, audit_ws, warn_ws]:
        autosize(ws)

    wb.save(CASH_OUTPUT)


def write_holdings_workbook(results: list[StatementResult]) -> None:
    wb = openpyxl.Workbook()
    holdings_ws = wb.active
    holdings_ws.title = "Holdings Snapshot"
    sec_ws = wb.create_sheet("Securities Transactions")
    warn_ws = wb.create_sheet("Warnings")

    holdings_headers = [
        "Statement Date",
        "Account Number",
        "Asset Class",
        "Security Name",
        "Symbol",
        "Quantity",
        "Price Per Unit",
        "Beginning Market Value",
        "Ending Market Value",
        "Cost Basis",
        "Unrealized Gain/Loss",
    ]
    sec_headers = [
        "Statement Date",
        "Account Number",
        "Settlement Date",
        "Type",
        "Security Name",
        "CUSIP",
        "Quantity",
        "Price",
        "Cost Basis",
        "Amount",
        "Gain/Loss",
    ]
    holdings_ws.append(holdings_headers)
    sec_ws.append(sec_headers)
    warn_ws.append(["Filename", "Account", "Category", "Message"])
    holdings_ws.freeze_panes = "A2"
    sec_ws.freeze_panes = "A2"
    warn_ws.freeze_panes = "A2"

    for cell in holdings_ws[1] + sec_ws[1] + warn_ws[1]:
        cell.font = Font(bold=True)

    for result in results:
        if not result.holdings and round(result.ending_value, 2) != round(result.closing_cash_balance or 0.0, 2):
            warn_ws.append([result.file_name, ACCOUNT_NUMBER, "holdings", "No holdings parsed"])
        for holding in result.holdings:
            holdings_ws.append(
                [
                    holding.statement_end,
                    ACCOUNT_NUMBER,
                    holding.asset_class,
                    holding.security_name,
                    holding.symbol,
                    holding.quantity,
                    holding.price_per_unit,
                    holding.beginning_market_value,
                    holding.ending_market_value,
                    holding.cost_basis,
                    holding.unrealized_gain_loss,
                ]
            )
        for txn in sorted(result.security_txns, key=lambda x: (x.settlement_date, 0 if (x.amount or 0) >= 0 else 1)):
            sec_ws.append(
                [
                    result.period_end,
                    ACCOUNT_NUMBER,
                    txn.settlement_date,
                    txn.txn_type,
                    txn.security_name,
                    None,
                    txn.quantity,
                    txn.price,
                    txn.cost_basis,
                    txn.amount,
                    txn.gain_loss,
                ]
            )
        for warning in result.warnings:
            warn_ws.append([result.file_name, ACCOUNT_NUMBER, "parse", warning])

    for ws in [holdings_ws, sec_ws]:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, datetime):
                    cell.number_format = "mm/dd/yyyy"
                elif isinstance(cell.value, (int, float)) and cell.column >= 6:
                    cell.number_format = '#,##0.00'
    for ws in [holdings_ws, sec_ws, warn_ws]:
        autosize(ws)

    wb.save(HOLDINGS_OUTPUT)


def main() -> None:
    paths = sorted(STATEMENTS_DIR.glob("EJ Joint x2796 - *.pdf"))
    print("Parsing files:")
    for idx, path in enumerate(paths, 1):
        print(f"{idx:02d}. {path.name}")
    results = [parse_statement(path) for path in paths]
    results.sort(key=lambda x: x.period_end)
    enrich_holdings_beginning_values(results)
    write_cash_workbook(results)
    write_holdings_workbook(results)
    print(f"Wrote {CASH_OUTPUT}")
    print(f"Wrote {HOLDINGS_OUTPUT}")
    print(f"Statements parsed: {len(results)}")
    print(f"Cash txns: {sum(len(r.cash_txns) for r in results)}")
    print(f"Security txns: {sum(len(r.security_txns) for r in results)}")
    print(f"Warnings: {sum(len(r.warnings) for r in results)}")


if __name__ == "__main__":
    main()
