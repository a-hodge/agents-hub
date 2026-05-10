from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


CASE_ROOT = Path(__file__).resolve().parents[1]
SECURITY_TYPES = {"Buy", "Sell", "Reinvestment"}


@dataclass(frozen=True)
class AccountConfig:
    cash_input: Path
    holdings_input: Path
    output: Path


@dataclass(frozen=True)
class SecurityRecord:
    source_row: int
    statement_date: object
    settlement_date: object
    txn_type: str
    security_name: str | None
    quantity: float | None
    price: float | None
    amount: float | None
    duplicate_count: int = 1


CONFIGS = [
    AccountConfig(
        cash_input=CASE_ROOT / "objectives" / "01_juniper_sale_chain" / "analysis" / "EJ_Joint_2796_cash_activity.xlsx",
        holdings_input=CASE_ROOT / "objectives" / "01_juniper_sale_chain" / "analysis" / "EJ_Joint_2796_holdings.xlsx",
        output=CASE_ROOT / "objectives" / "01_juniper_sale_chain" / "analysis" / "EJ_Joint_2796_cash_activity_security_linked.xlsx",
    ),
    AccountConfig(
        cash_input=CASE_ROOT / "objectives" / "02_cash_inheritance_chain" / "analysis" / "EJ_6798_cash_activity.xlsx",
        holdings_input=CASE_ROOT / "objectives" / "02_cash_inheritance_chain" / "analysis" / "EJ_6798_holdings_activity.xlsx",
        output=CASE_ROOT / "objectives" / "02_cash_inheritance_chain" / "analysis" / "EJ_6798_cash_activity_security_linked.xlsx",
    ),
]


def round_money(value: object) -> float | None:
    if value in (None, ""):
        return None
    return round(float(value), 2)


def money_variants(value: float | None) -> set[str]:
    if value is None:
        return set()
    amount = abs(Decimal(str(value)))
    text = f"{amount:.2f}"
    whole, frac = text.split(".")
    variants = {text}
    if whole.startswith("7") and len(whole) > 1:
        variants.add(f"{whole[1:]}.{frac}")
    return variants


def equivalent_amount(left: float | None, right: float | None) -> bool:
    if left is None or right is None:
        return False
    return bool(money_variants(left) & money_variants(right))


def dedupe_security_records(ws) -> list[SecurityRecord]:
    deduped: dict[tuple[object, object, str, str | None, float | None, float | None, float | None], SecurityRecord] = {}
    counts: dict[tuple[object, object, str, str | None, float | None, float | None, float | None], int] = {}
    for row in range(2, ws.max_row + 1):
        record_key = (
            ws.cell(row, 1).value,
            ws.cell(row, 3).value,
            ws.cell(row, 4).value,
            ws.cell(row, 5).value,
            ws.cell(row, 7).value,
            ws.cell(row, 8).value,
            round_money(ws.cell(row, 10).value),
        )
        counts[record_key] = counts.get(record_key, 0) + 1
        if record_key in deduped:
            continue
        deduped[record_key] = SecurityRecord(
            source_row=row,
            statement_date=record_key[0],
            settlement_date=record_key[1],
            txn_type=record_key[2],
            security_name=record_key[3],
            quantity=record_key[4],
            price=record_key[5],
            amount=record_key[6],
        )
    output: list[SecurityRecord] = []
    for key, record in deduped.items():
        output.append(
            SecurityRecord(
                source_row=record.source_row,
                statement_date=record.statement_date,
                settlement_date=record.settlement_date,
                txn_type=record.txn_type,
                security_name=record.security_name,
                quantity=record.quantity,
                price=record.price,
                amount=record.amount,
                duplicate_count=counts[key],
            )
        )
    return output


def parse_security_from_description(description: str) -> tuple[str | None, float | None]:
    text = (description or "").strip()
    patterns = [
        r"^Reinvestment(?:\s+into)?\s+(.+?)(?:\s*@\s*([\d.]+).*)?$",
        r"^Buy\s+(.+?)(?:\s*@\s*([\d.]+).*)?$",
        r"^Sell\s+(.+?)(?:\s*@\s*([\d.]+).*)?$",
    ]
    for pattern in patterns:
        match = re.match(pattern, text, re.IGNORECASE)
        if match:
            name = match.group(1).strip()
            name = re.sub(r"\s+Reinvestment Fee.*$", "", name, flags=re.IGNORECASE)
            name = re.sub(r"\s+Due\s+\d{1,2}/\d{1,2}/\d{4}.*$", "", name, flags=re.IGNORECASE)
            name = name.replace("@", " @ ")
            name = re.sub(r"\s+", " ", name).strip()
            price = float(match.group(2)) if match.group(2) else None
            return name, price
    return None, None


def derive_quantity(amount: float | None, price: float | None) -> float | None:
    if amount is None or price in (None, 0):
        return None
    return round(abs(amount) / price, 6)


def first(items: list[SecurityRecord]) -> SecurityRecord | None:
    return items[0] if len(items) == 1 else None


def find_match(
    records: list[SecurityRecord],
    statement_date: object,
    settlement_date: object,
    txn_type: str,
    amount: float | None,
) -> tuple[SecurityRecord | None, str, str]:
    exact_stmt = [
        record
        for record in records
        if record.statement_date == statement_date
        and record.settlement_date == settlement_date
        and record.txn_type == txn_type
        and record.amount == amount
    ]
    if first(exact_stmt):
        record = exact_stmt[0]
        note = "duplicate holding rows collapsed" if record.duplicate_count > 1 else ""
        return record, "holdings_exact", note

    exact_no_stmt = [
        record
        for record in records
        if record.settlement_date == settlement_date
        and record.txn_type == txn_type
        and record.amount == amount
    ]
    if first(exact_no_stmt):
        record = exact_no_stmt[0]
        note = "statement-date mismatch; matched on settlement/type/amount"
        if record.duplicate_count > 1:
            note += "; duplicate holding rows collapsed"
        return record, "holdings_exact_no_stmt", note

    normalized_stmt = [
        record
        for record in records
        if record.statement_date == statement_date
        and record.settlement_date == settlement_date
        and record.txn_type == txn_type
        and equivalent_amount(record.amount, amount)
    ]
    if first(normalized_stmt):
        record = normalized_stmt[0]
        note = "matched after normalizing amount variant"
        if record.duplicate_count > 1:
            note += "; duplicate holding rows collapsed"
        return record, "holdings_amount_normalized", note

    normalized_no_stmt = [
        record
        for record in records
        if record.settlement_date == settlement_date
        and record.txn_type == txn_type
        and equivalent_amount(record.amount, amount)
    ]
    if first(normalized_no_stmt):
        record = normalized_no_stmt[0]
        note = "statement-date mismatch and amount normalized"
        if record.duplicate_count > 1:
            note += "; duplicate holding rows collapsed"
        return record, "holdings_amount_normalized_no_stmt", note

    return None, "", ""


def autosize(ws) -> None:
    for col in range(1, ws.max_column + 1):
        values = [ws.cell(row, col).value for row in range(1, ws.max_row + 1)]
        width = max(len(str(value)) if value is not None else 0 for value in values)
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 2, 12), 48)


def append_link_columns(cash_ws, records: list[SecurityRecord]) -> None:
    link_headers = [
        "Matched Security Name",
        "Matched Security Quantity",
        "Matched Security Price",
        "Matched Security Amount",
        "Match Method",
        "Match Note",
        "Holdings Txn Row",
    ]
    start_col = cash_ws.max_column + 1
    for offset, header in enumerate(link_headers):
        cell = cash_ws.cell(1, start_col + offset, header)
        cell.font = Font(bold=True)

    for row in range(2, cash_ws.max_row + 1):
        txn_type = cash_ws.cell(row, 4).value
        description = cash_ws.cell(row, 5).value or ""
        statement_date = cash_ws.cell(row, 1).value
        settlement_date = cash_ws.cell(row, 3).value
        amount = round_money(cash_ws.cell(row, 6).value)
        match_name = None
        match_qty = None
        match_price = None
        match_amount = None
        match_method = ""
        match_note = ""
        holdings_row = None

        if txn_type in SECURITY_TYPES:
            record, match_method, match_note = find_match(
                records, statement_date, settlement_date, txn_type, amount
            )
            if record:
                match_name = record.security_name
                match_qty = record.quantity
                match_price = record.price
                match_amount = record.amount
                holdings_row = record.source_row
            else:
                desc_name, desc_price = parse_security_from_description(description)
                if desc_name:
                    match_name = desc_name
                    match_price = desc_price
                    match_qty = derive_quantity(amount, desc_price)
                    if match_qty is not None:
                        match_method = "description_derived"
                        match_note = "not found in holdings; derived quantity from cash amount and description price"
                    else:
                        match_method = "description_name_only"
                        match_note = "not found in holdings; security name taken from cash description"
                else:
                    match_method = "unmatched"
                    match_note = "no holdings or description-based security match found"

        values = [
            match_name,
            match_qty,
            match_price,
            match_amount,
            match_method,
            match_note,
            holdings_row,
        ]
        for offset, value in enumerate(values):
            cash_ws.cell(row, start_col + offset, value)


def build_audit_sheet(cash_ws, wb: Workbook) -> None:
    audit_ws = wb.create_sheet("Security Link Audit")
    headers = [
        "Cash Row",
        "Statement Date",
        "Settlement Date",
        "Type",
        "Cash Description",
        "Cash Amount",
        "Matched Security Name",
        "Matched Security Quantity",
        "Matched Security Price",
        "Matched Security Amount",
        "Match Method",
        "Match Note",
        "Holdings Txn Row",
    ]
    audit_ws.append(headers)
    for cell in audit_ws[1]:
        cell.font = Font(bold=True)
    audit_ws.freeze_panes = "A2"

    max_col = cash_ws.max_column
    for row in range(2, cash_ws.max_row + 1):
        txn_type = cash_ws.cell(row, 4).value
        if txn_type not in SECURITY_TYPES:
            continue
        audit_ws.append(
            [
                row,
                cash_ws.cell(row, 1).value,
                cash_ws.cell(row, 3).value,
                txn_type,
                cash_ws.cell(row, 5).value,
                cash_ws.cell(row, 6).value,
                cash_ws.cell(row, max_col - 6).value,
                cash_ws.cell(row, max_col - 5).value,
                cash_ws.cell(row, max_col - 4).value,
                cash_ws.cell(row, max_col - 3).value,
                cash_ws.cell(row, max_col - 2).value,
                cash_ws.cell(row, max_col - 1).value,
                cash_ws.cell(row, max_col).value,
            ]
        )


def format_workbook(wb) -> None:
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if hasattr(cell.value, "year") and hasattr(cell.value, "month") and hasattr(cell.value, "day"):
                    cell.number_format = "mm/dd/yyyy"
        autosize(ws)


def available_output_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    idx = 2
    while True:
        candidate = path.with_name(f"{stem}_{idx}{suffix}")
        if not candidate.exists():
            return candidate
        idx += 1


def process_account(config: AccountConfig) -> tuple[Path, int]:
    cash_wb = load_workbook(config.cash_input)
    holdings_wb = load_workbook(config.holdings_input, data_only=True)

    cash_ws = cash_wb["Cash Transactions"]
    records = dedupe_security_records(holdings_wb["Securities Transactions"])
    append_link_columns(cash_ws, records)
    build_audit_sheet(cash_ws, cash_wb)
    cash_ws.freeze_panes = "A2"
    format_workbook(cash_wb)
    output_path = config.output
    try:
        cash_wb.save(output_path)
    except PermissionError:
        output_path = available_output_path(config.output)
        cash_wb.save(output_path)

    matched_rows = 0
    for row in range(2, cash_ws.max_row + 1):
        if cash_ws.cell(row, 4).value in SECURITY_TYPES and cash_ws.cell(row, cash_ws.max_column - 2).value:
            matched_rows += 1
    return output_path, matched_rows


def main() -> None:
    for config in CONFIGS:
        output, matched_rows = process_account(config)
        print(f"Wrote {output} ({matched_rows} security rows linked)")


if __name__ == "__main__":
    main()
