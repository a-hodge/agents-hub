#!/usr/bin/env python3
"""Rebuild MS x7870 with explicit source-level share events.

This script intentionally writes a separate workbook and leaves
ms_7870_holdings.xlsx untouched. It reuses the calibrated x7870 parser for
summaries, holdings, and normal activity, then adds statement-sourced share
events such as exchange deliveries, reinvestments, and account transfers.
"""

from __future__ import annotations

import datetime
import logging
import re
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

import parse_ms_7870 as base


OUT_PATH = base.OUT_DIR / "ms_7870_event_reparse.xlsx"
KNOWN_WORKBOOK = base.OUT_DIR / "ms_7870_holdings.xlsx"

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
log = logging.getLogger(__name__)

_EXACT_SECURITY_TO_TICKER = {
    "INVESCO S&P 500 EQUAL WEIGHT E": "RSP",
    "INVESCO S&P 500 EQUAL WEIGHT F": "RYF",
    "INVESCO S&P 500 EQUAL WEIGHT I": "RGI",
    "ISHARES MORNINGSTAR SMALL-CA": "ISCV",
    "NORFOLK SOUTHERN CORP": "NSC",
    "WISDOMTREE TR JPN SCAP HDG": "DXJS",
}


def _full_text(pages_text: list[str]) -> str:
    return "\n".join(pages_text)


def _activity_date(mmdd: str, stmt_date: datetime.date) -> datetime.date | None:
    try:
        month, day = [int(part) for part in mmdd.split("/")]
        return datetime.date(stmt_date.year, month, day)
    except ValueError:
        return None


def _clean_corporate_action_name(rest: str) -> tuple[str, str | None]:
    comments = []
    name = rest.strip()
    for marker in ("SHARE CLASS CONVERSION",):
        if marker in name:
            name = name.replace(marker, "").strip()
            comments.append(marker)
    return re.sub(r"\s+", " ", name), "; ".join(comments) if comments else None


def _clean_transfer_name(rest: str) -> tuple[str, str | None]:
    """Split a transfer activity line into security name and trailing comments."""
    rest = re.sub(r"\s+", " ", rest).strip()
    markers = [" FROM ", " TO ", " CONFIRMATION #"]
    positions = [rest.find(marker) for marker in markers if rest.find(marker) != -1]
    if not positions:
        return rest, None
    split_at = min(positions)
    return rest[:split_at].strip(), rest[split_at:].strip()


def _dedupe_key(txn: dict) -> tuple:
    return (
        txn.get("statement_date"),
        txn.get("trade_date"),
        txn.get("type"),
        txn.get("security_name"),
        round(txn.get("quantity") or 0.0, 6),
        round(txn.get("amount") or 0.0, 2),
        txn.get("source_line"),
    )


def _parse_corporate_actions(text: str, account_num: str, stmt_date: datetime.date,
                             filename: str, name_to_ticker: dict) -> list[dict]:
    """Parse event-level corporate actions from statement activity text.

    Morgan Stanley often puts these outside the normal buy/sell table. Example:
    5/15 Exchange Delivered Out ALERIAN MLP ETF (3,496.000)
    5/15 Exchange Received In ALERIAN MLP ETF 699.000
    """
    txns = []
    seen = set()
    action_re = re.compile(
        r"^(\d{1,2}/\d{1,2})\s+"
        r"(Exchange Delivered Out|Exchange Received In)\s+"
        r"(.+?)\s+(\(?[\d,]+\.\d{3}\)?)$"
    )

    for raw in text.splitlines():
        line = raw.strip()
        match = action_re.match(line)
        if not match:
            continue

        action_date = _activity_date(match.group(1), stmt_date)
        if not action_date or action_date.month != stmt_date.month:
            # Annual compiled PDFs sometimes repeat prior-month corporate
            # actions in later statements; keep the source month only.
            continue

        action_type = match.group(2)
        security_name, comments = _clean_corporate_action_name(match.group(3))
        quantity = base.parse_quantity(match.group(4))
        if quantity is None:
            continue
        if action_type == "Exchange Delivered Out":
            quantity = -abs(quantity)
        else:
            quantity = abs(quantity)

        ticker = _resolve_ticker_from_name(security_name, name_to_ticker)
        key = (stmt_date, action_date, action_type, security_name, quantity)
        if key in seen:
            continue
        seen.add(key)

        txns.append({
            "statement_date": stmt_date,
            "account_number": account_num,
            "trade_date": action_date,
            "settlement_date": None,
            "type": action_type,
            "security_name": security_name,
            "cusip": None,
            "symbol": ticker,
            "quantity": quantity,
            "price": None,
            "cost_basis": None,
            "amount": None,
            "gain_loss": None,
            "source_section": "Corporate Actions",
            "source_line": line,
            "comments": comments,
            "filename": filename,
        })
    return txns


def _parse_reinvestment_events(text: str, account_num: str, stmt_date: datetime.date,
                               filename: str, name_to_ticker: dict) -> list[dict]:
    """Parse dividend/capital-gain reinvestments that change share counts."""
    txns = []
    seen = set()
    reinvest_re = re.compile(
        r"^(\d{1,2}/\d{1,2})\s+"
        r"((?:Dividend|LT Cap Gain|ST Cap Gain|Cap Gain) Reinvestment)\s+"
        r"(.+?)\s+REINVESTMENT(?:\s+a/o\s+\d{1,2}/\d{1,2}/\d{2,4})?\s+"
        r"([\d,]+\.\d{3})\s+"
        r"([\d,]+\.\d{4})\s+"
        r"(\(?\$?[\d,]+\.\d{2}\)?)$"
    )

    for raw in text.splitlines():
        line = raw.strip()
        match = reinvest_re.match(line)
        if not match:
            continue

        action_date = _activity_date(match.group(1), stmt_date)
        if not action_date or action_date.month != stmt_date.month:
            continue

        security_name = re.sub(r"\s+", " ", match.group(3)).strip()
        quantity = base.parse_quantity(match.group(4))
        price = base.parse_dollar(match.group(5))
        amount = base.parse_dollar(match.group(6))
        if quantity is None:
            continue

        txn = {
            "statement_date": stmt_date,
            "account_number": account_num,
            "trade_date": action_date,
            "settlement_date": None,
            "type": match.group(2),
            "security_name": security_name,
            "cusip": None,
            "symbol": _resolve_ticker_from_name(security_name, name_to_ticker),
            "quantity": abs(quantity),
            "price": price,
            "cost_basis": None,
            "amount": amount,
            "gain_loss": None,
            "source_section": "Reinvestments",
            "source_line": line,
            "comments": None,
            "filename": filename,
        }
        key = _dedupe_key(txn)
        if key in seen:
            continue
        seen.add(key)
        txns.append(txn)

    return txns


def _parse_transfer_events(text: str, account_num: str, stmt_date: datetime.date,
                           filename: str, name_to_ticker: dict) -> list[dict]:
    """Parse Transfer into/out of Account rows as share-changing events."""
    txns = []
    seen = set()
    transfer_re = re.compile(
        r"^(\d{1,2}/\d{1,2})\s+"
        r"(Transfer into Account|Transfer out of Account)\s+"
        r"(.+?)\s+"
        r"(\(?[\d,]+\.\d{3}\)?)\s+"
        r"(\$?\(?[\d,]+\.\d{2}\)?)$"
    )

    for raw in text.splitlines():
        line = raw.strip()
        match = transfer_re.match(line)
        if not match:
            continue

        action_date = _activity_date(match.group(1), stmt_date)
        if not action_date or action_date.month != stmt_date.month:
            continue

        transfer_type = match.group(2)
        security_name, comments = _clean_transfer_name(match.group(3))
        quantity = base.parse_quantity(match.group(4))
        amount = base.parse_dollar(match.group(5))
        if quantity is None:
            continue
        quantity = abs(quantity) if transfer_type == "Transfer into Account" else -abs(quantity)

        txn = {
            "statement_date": stmt_date,
            "account_number": account_num,
            "trade_date": action_date,
            "settlement_date": None,
            "type": transfer_type,
            "security_name": security_name,
            "cusip": None,
            "symbol": _resolve_ticker_from_name(security_name, name_to_ticker),
            "quantity": quantity,
            "price": None,
            "cost_basis": None,
            "amount": amount,
            "gain_loss": None,
            "source_section": "Transfers",
            "source_line": line,
            "comments": comments,
            "filename": filename,
        }
        key = _dedupe_key(txn)
        if key in seen:
            continue
        seen.add(key)
        txns.append(txn)

    return txns


def _parse_stock_split_events(text: str, account_num: str, stmt_date: datetime.date,
                              filename: str, name_to_ticker: dict) -> list[dict]:
    """Parse explicit stock-split rows as share-changing events."""
    txns = []
    seen = set()
    split_re = re.compile(
        r"^(\d{1,2}/\d{1,2})\s+Stock Split\s+"
        r"(.+?)\s+SPLIT RATIO\s+([\d.]+:[\d.]+)\s+"
        r"(\(?[\d,]+\.\d{3}\)?)$"
    )

    for raw in text.splitlines():
        line = raw.strip()
        match = split_re.match(line)
        if not match:
            continue

        action_date = _activity_date(match.group(1), stmt_date)
        if not action_date or action_date.month != stmt_date.month:
            continue

        security_name = re.sub(r"\s+", " ", match.group(2)).strip()
        quantity = base.parse_quantity(match.group(4))
        if quantity is None:
            continue

        txn = {
            "statement_date": stmt_date,
            "account_number": account_num,
            "trade_date": action_date,
            "settlement_date": None,
            "type": "Stock Split",
            "security_name": security_name,
            "cusip": None,
            "symbol": _resolve_ticker_from_name(security_name, name_to_ticker),
            "quantity": quantity,
            "price": None,
            "cost_basis": None,
            "amount": None,
            "gain_loss": None,
            "source_section": "Stock Splits",
            "source_line": line,
            "comments": f"Split ratio {match.group(3)}",
            "filename": filename,
        }
        key = _dedupe_key(txn)
        if key in seen:
            continue
        seen.add(key)
        txns.append(txn)

    return txns


def _resolve_ticker_from_name(name: str, name_to_ticker: dict) -> str | None:
    clean = re.sub(r"\s+", " ", (name or "").upper()).strip()
    clean = re.sub(r"\s+ACTED AS AGENT.*$", "", clean).strip()
    if clean in _EXACT_SECURITY_TO_TICKER:
        return _EXACT_SECURITY_TO_TICKER[clean]
    ticker = base._resolve_stock_ticker({"security_name": name, "symbol": None}, name_to_ticker)
    if ticker:
        return ticker
    for length in range(min(len(clean.split()), 6), 0, -1):
        prefix = " ".join(clean.split()[:length])
        if prefix in name_to_ticker:
            return name_to_ticker[prefix]
    return None


def _txn_units(txn: dict) -> float:
    qty = txn.get("quantity") or 0.0
    txn_type = txn.get("type", "")
    if txn_type == "Sell":
        return -abs(qty)
    if txn_type == "Exchange Delivered Out":
        return -abs(qty)
    if txn_type == "Exchange Received In":
        return abs(qty)
    if txn_type == "Transfer into Account":
        return abs(qty)
    if txn_type == "Transfer out of Account":
        return -abs(qty)
    if txn_type == "Stock Split":
        return qty
    if txn_type == "Transfer":
        return qty
    return qty


def _is_share_txn(txn: dict) -> bool:
    if base._is_option_txn(txn):
        return False
    return txn.get("type") in {
        "Buy",
        "Sell",
        "Transfer",
        "Transfer into Account",
        "Transfer out of Account",
        "Exchange Delivered Out",
        "Exchange Received In",
        "Dividend Reinvestment",
        "LT Cap Gain Reinvestment",
        "ST Cap Gain Reinvestment",
        "Cap Gain Reinvestment",
        "Stock Split",
        "Assignment (Sell)",
    }


def _build_share_tracking(wb: Workbook, holdings: list[dict], sec_txns: list[dict],
                          summaries: list[dict]):
    name_to_ticker = base._build_name_to_ticker(holdings)
    last_statement_date = max(s["statement_date"] for s in summaries)

    holdings_by_ticker = defaultdict(list)
    display_name = {}
    for h in holdings:
        ticker = h.get("symbol")
        name = h.get("security_name", "")
        asset_class = h.get("asset_class", "")
        if not ticker or ticker in {"CASH", "UNSETTLED"} or asset_class == "Options":
            continue
        if name.startswith(("CALL ", "PUT ")):
            continue
        holdings_by_ticker[ticker].append({
            "date": h["statement_date"],
            "qty": h.get("quantity") or 0.0,
            "price": h.get("price"),
            "market_val": h.get("ending_market_value"),
        })
        display_name.setdefault(ticker, f"{name} ({ticker})")

    for rows in holdings_by_ticker.values():
        rows.sort(key=lambda item: item["date"])

    txns_by_ticker = defaultdict(list)
    for txn in sec_txns:
        if not _is_share_txn(txn):
            continue
        ticker = txn.get("symbol") or _resolve_ticker_from_name(
            txn.get("security_name", ""), name_to_ticker
        )
        if not ticker:
            continue
        txns_by_ticker[ticker].append({
            "date": txn.get("trade_date") or txn.get("settlement_date") or txn.get("statement_date"),
            "stmt_date": txn.get("statement_date"),
            "type": txn.get("type"),
            "units": _txn_units(txn),
            "price": txn.get("price"),
            "amount": txn.get("amount"),
            "source_line": txn.get("source_line"),
        })
        display_name.setdefault(ticker, ticker)

    for rows in txns_by_ticker.values():
        rows.sort(key=lambda item: item["date"] or datetime.date.min)

    tickers = sorted(set(holdings_by_ticker) | set(txns_by_ticker),
                     key=lambda ticker: display_name.get(ticker, ticker).upper())

    ws = wb.create_sheet("Shares Tracking")
    ws.append(["Securities Share Tracking - Morgan Stanley x7870 - event rebuild"])
    ws[1][0].font = Font(bold=True, size=14)
    ws.append([])
    headers = [
        "Security", "Date", "Statement Period", "Activity Type", "Units",
        "Price", "Amount", "Cumulative Units", "Expected Final Units",
        "Final Difference", "Audit Status", "Source Line",
    ]
    ws.append(headers)
    for cell in ws[3]:
        cell.font = Font(bold=True)

    audit_rows = []
    row_num = 4
    for ticker in tickers:
        ticker_holdings = holdings_by_ticker.get(ticker, [])
        ticker_txns = txns_by_ticker.get(ticker, [])
        ws.append([display_name.get(ticker, ticker)])
        ws[row_num][0].font = Font(bold=True)
        row_num += 1

        opening_date = ticker_holdings[0]["date"] if ticker_holdings else (
            ticker_txns[0]["stmt_date"] if ticker_txns else None
        )
        opening_qty = 0.0
        if ticker_holdings:
            first_h = ticker_holdings[0]
            same_month_units = sum(t["units"] for t in ticker_txns if t["stmt_date"] == first_h["date"])
            opening_qty = first_h["qty"] - same_month_units

        cumulative = opening_qty
        if opening_date:
            ws.append([None, opening_date, base._format_stmt_period(opening_date),
                       "Opening Position", opening_qty, None, None, cumulative])
            row_num += 1

        for txn in ticker_txns:
            cumulative += txn["units"]
            amount = txn.get("amount")
            if txn["type"] == "Buy" and amount:
                amount = -abs(amount)
            ws.append([
                None, txn["date"], base._format_stmt_period(txn["stmt_date"]),
                txn["type"], txn["units"], txn.get("price"), amount,
                cumulative, None, None, None, txn.get("source_line"),
            ])
            row_num += 1

        last_holding_date = ticker_holdings[-1]["date"] if ticker_holdings else None
        last_holding_qty = ticker_holdings[-1]["qty"] if ticker_holdings else 0.0
        expected_final = last_holding_qty if last_holding_date == last_statement_date else 0.0
        diff = round(cumulative - expected_final, 6)
        status = "OK" if abs(diff) < 0.0001 else "REVIEW"
        final_date = max(
            [d for d in [last_holding_date, ticker_txns[-1]["date"] if ticker_txns else None] if d],
            default=last_statement_date,
        )

        ws.append([
            None, final_date, base._format_stmt_period(final_date),
            "Final Position", None, None, None, cumulative,
            expected_final, diff, status, None,
        ])
        if status == "REVIEW":
            for cell in ws[row_num]:
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
        row_num += 2
        ws.append([])

        audit_rows.append({
            "ticker": ticker,
            "security": display_name.get(ticker, ticker),
            "last_holding_date": last_holding_date,
            "last_holding_qty": last_holding_qty,
            "last_statement_date": last_statement_date,
            "final_rollforward_qty": cumulative,
            "expected_final_qty": expected_final,
            "difference": diff,
            "status": status,
        })

    ws.freeze_panes = "A4"
    widths = {
        "A": 42, "B": 12, "C": 14, "D": 24, "E": 14, "F": 12,
        "G": 14, "H": 18, "I": 18, "J": 16, "K": 14, "L": 82,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=4):
        if row[1].value and isinstance(row[1].value, (datetime.date, datetime.datetime)):
            row[1].number_format = "YYYY-MM-DD"
        for cell in row[4:10]:
            if cell.value is not None:
                cell.number_format = "#,##0.000"

    audit = wb.create_sheet("Share Rollforward Audit")
    audit_headers = [
        "Ticker", "Security", "Last Holding Date", "Last Holding Qty",
        "Last Statement Date", "Final Rollforward Qty", "Expected Final Qty",
        "Difference", "Audit Status",
    ]
    audit.append(audit_headers)
    for cell in audit[1]:
        cell.font = Font(bold=True)
    for row in audit_rows:
        audit.append([
            row["ticker"], row["security"], row["last_holding_date"],
            row["last_holding_qty"], row["last_statement_date"],
            row["final_rollforward_qty"], row["expected_final_qty"],
            row["difference"], row["status"],
        ])
    audit.freeze_panes = "A2"
    audit.auto_filter.ref = audit.dimensions
    for col, width in {"A": 14, "B": 42, "C": 16, "D": 18, "E": 18,
                       "F": 22, "G": 20, "H": 14, "I": 14}.items():
        audit.column_dimensions[col].width = width
    for row in audit.iter_rows(min_row=2):
        for cell in row[2:5]:
            if cell.value:
                cell.number_format = "YYYY-MM-DD"
        for cell in row[3:8]:
            if cell.value is not None:
                cell.number_format = "#,##0.000"
        if row[8].value == "REVIEW":
            for cell in row:
                cell.fill = PatternFill("solid", fgColor="FFF2CC")

    return audit_rows


def _load_names_tickers_sheet(wb: Workbook):
    if not KNOWN_WORKBOOK.exists():
        return
    try:
        source = load_workbook(KNOWN_WORKBOOK, data_only=True)
    except Exception:
        return
    if "Names|Tkrs" not in source.sheetnames:
        return
    src = source["Names|Tkrs"]
    dst = wb.create_sheet("Names|Tkrs")
    for row in src.iter_rows(values_only=True):
        dst.append(list(row))
    dst.freeze_panes = "A2"
    dst.auto_filter.ref = dst.dimensions
    for col, width in {"A": 42, "B": 12, "C": 28, "D": 42, "E": 20, "F": 92}.items():
        dst.column_dimensions[col].width = width


def _write_rebuild_workbook(summaries: list[dict], holdings: list[dict],
                            sec_txns: list[dict], corporate_txns: list[dict],
                            source_share_events: list[dict], warnings: list[list]):
    wb = Workbook()

    ws = wb.active
    ws.title = "Holdings Control Audit"
    audit_headers = [
        "Statement Date", "Account Number", "Statement Ending Value",
        "Parsed Holdings Ending Value", "Difference", "Parsed Holding Rows",
        "Control Status",
    ]
    ws.append(audit_headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    holdings_by_date = defaultdict(list)
    for h in holdings:
        holdings_by_date[h["statement_date"]].append(h)
    for summary in sorted(summaries, key=lambda item: item["statement_date"]):
        rows = holdings_by_date.get(summary["statement_date"], [])
        parsed_total = round(sum((h.get("ending_market_value") or 0.0) for h in rows), 2)
        ending = summary.get("ending_value")
        diff = round(parsed_total - ending, 2) if ending is not None else None
        ws.append([
            summary["statement_date"], summary.get("account_number"), ending,
            parsed_total, diff, len(rows),
            "Ties" if diff is not None and abs(diff) <= 1 else "Review",
        ])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("Holdings Snapshot")
    holding_headers = [
        "Statement Date", "Account Number", "Asset Class", "Security Name",
        "Symbol", "Quantity", "Price Per Unit", "Beginning Market Value",
        "Ending Market Value", "Cost Basis", "Unrealized Gain/Loss",
    ]
    ws.append(holding_headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for h in sorted(holdings, key=lambda item: (
        item["statement_date"], item.get("asset_class", ""), item.get("security_name", "")
    )):
        ws.append([
            h["statement_date"], h.get("account_number"), h.get("asset_class"),
            h.get("security_name"), h.get("symbol"), h.get("quantity"),
            h.get("price"), h.get("beginning_market_value"),
            h.get("ending_market_value"), h.get("cost_basis"),
            h.get("unrealized_gain_loss"),
        ])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("Securities Transactions")
    txn_headers = [
        "Statement Date", "Account Number", "Trade Date", "Settlement Date",
        "Type", "Security Name", "CUSIP", "Symbol", "Quantity", "Price",
        "Cost Basis", "Amount", "Gain/Loss", "Source Section", "Source Line",
        "Comments", "Filename",
    ]
    ws.append(txn_headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for t in sorted(sec_txns, key=lambda item: (
        item.get("statement_date"), item.get("trade_date") or item.get("settlement_date") or item.get("statement_date"),
        item.get("type", ""), item.get("security_name", "")
    )):
        ws.append([
            t.get("statement_date"), t.get("account_number"), t.get("trade_date"),
            t.get("settlement_date"), t.get("type"), t.get("security_name"),
            t.get("cusip"), t.get("symbol"), t.get("quantity"), t.get("price"),
            t.get("cost_basis"), t.get("amount"), t.get("gain_loss"),
            t.get("source_section"), t.get("source_line"), t.get("comments"),
            t.get("filename"),
        ])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col, width in {"A": 14, "B": 18, "C": 14, "D": 14, "E": 24, "F": 42,
                       "H": 12, "I": 14, "J": 12, "L": 14, "N": 22,
                       "O": 90, "P": 26, "Q": 42}.items():
        ws.column_dimensions[col].width = width

    ws = wb.create_sheet("Corporate Actions")
    ws.append(txn_headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for t in corporate_txns:
        ws.append([
            t.get("statement_date"), t.get("account_number"), t.get("trade_date"),
            t.get("settlement_date"), t.get("type"), t.get("security_name"),
            t.get("cusip"), t.get("symbol"), t.get("quantity"), t.get("price"),
            t.get("cost_basis"), t.get("amount"), t.get("gain_loss"),
            t.get("source_section"), t.get("source_line"), t.get("comments"),
            t.get("filename"),
        ])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.column_dimensions["O"].width = 90

    ws = wb.create_sheet("Source Share Events")
    ws.append(txn_headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for t in sorted(source_share_events, key=lambda item: (
        item.get("statement_date"), item.get("trade_date"), item.get("type", ""),
        item.get("security_name", "")
    )):
        ws.append([
            t.get("statement_date"), t.get("account_number"), t.get("trade_date"),
            t.get("settlement_date"), t.get("type"), t.get("security_name"),
            t.get("cusip"), t.get("symbol"), t.get("quantity"), t.get("price"),
            t.get("cost_basis"), t.get("amount"), t.get("gain_loss"),
            t.get("source_section"), t.get("source_line"), t.get("comments"),
            t.get("filename"),
        ])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col, width in {"A": 14, "C": 14, "E": 24, "F": 42, "H": 12,
                       "I": 14, "J": 12, "L": 14, "N": 20,
                       "O": 90, "P": 30, "Q": 42}.items():
        ws.column_dimensions[col].width = width

    _build_share_tracking(wb, holdings, sec_txns, summaries)
    _load_names_tickers_sheet(wb)

    ws = wb.create_sheet("Warnings")
    ws.append(["Filename", "Account", "Category", "Message"])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for warning in warnings:
        ws.append(warning)

    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (datetime.date, datetime.datetime)):
                    cell.number_format = "YYYY-MM-DD"

    wb.save(OUT_PATH)
    log.info("Wrote %s", OUT_PATH)


def main():
    packets = base.discover_statement_packets()
    log.info("Discovered %s monthly statement packets", len(packets))

    summaries = []
    holdings = []
    sec_txns = []
    cash_txns = []
    warnings = []
    packet_records = []

    for packet in packets:
        stmt_date = packet["statement_date"]
        filename = packet["filename"]
        pages_text = packet["pages_text"]
        fmt = base.detect_format(pages_text)
        log.info("Processing %s (%s) format %s", filename, stmt_date, fmt)
        try:
            if fmt == "A":
                result = base.parse_format_a(pages_text, stmt_date, filename, warnings)
            else:
                result = base.parse_format_b(pages_text, stmt_date, filename, warnings)
            summaries.extend(result["summaries"])
            holdings.extend(result["holdings"])
            sec_txns.extend(result["sec_txns"])
            cash_txns.extend(result["cash_txns"])
            account_num = result["summaries"][0].get("account_number") if result["summaries"] else ""
            packet_records.append({
                "statement_date": stmt_date,
                "filename": filename,
                "account_number": account_num,
                "text": _full_text(pages_text),
            })
        except Exception as exc:
            log.exception("Failed to parse %s", filename)
            warnings.append([filename, "", "Parse Error", str(exc)])

    name_to_ticker = base._build_name_to_ticker(holdings)
    corporate_txns = []
    source_share_events = []
    for packet in packet_records:
        packet_corporate = _parse_corporate_actions(
            packet["text"],
            packet["account_number"],
            packet["statement_date"],
            packet["filename"],
            name_to_ticker,
        )
        packet_reinvestments = _parse_reinvestment_events(
            packet["text"],
            packet["account_number"],
            packet["statement_date"],
            packet["filename"],
            name_to_ticker,
        )
        packet_transfers = _parse_transfer_events(
            packet["text"],
            packet["account_number"],
            packet["statement_date"],
            packet["filename"],
            name_to_ticker,
        )
        packet_splits = _parse_stock_split_events(
            packet["text"],
            packet["account_number"],
            packet["statement_date"],
            packet["filename"],
            name_to_ticker,
        )
        corporate_txns.extend(packet_corporate)
        source_share_events.extend(packet_corporate)
        source_share_events.extend(packet_reinvestments)
        source_share_events.extend(packet_transfers)
        source_share_events.extend(packet_splits)
    log.info("Corporate action events parsed: %s", len(corporate_txns))
    log.info("Source share events parsed: %s", len(source_share_events))

    sec_txns.extend(source_share_events)
    _write_rebuild_workbook(
        summaries, holdings, sec_txns, corporate_txns, source_share_events, warnings
    )

    base.validate_results(summaries, holdings, sec_txns, cash_txns, warnings)


if __name__ == "__main__":
    main()
