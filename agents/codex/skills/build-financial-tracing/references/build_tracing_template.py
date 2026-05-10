"""
Template: Forensic Accounting Tracing from Extracted Brokerage Data

Build forensic accounting tracing outputs from extracted brokerage data.
This is a second-pass script that reads the two XLSX workbooks produced
by the extraction script and generates a tracing workbook.

Adapt the load_data() column indices and field names to match
the specific institution's extraction output.

Outputs:
  1. Cash Activity Tracing (Ex 4a style) — all cash-impacting transactions, chronological,
     with running cumulative balance per account. Reconciles each period using the
     Account Summary's verified formula.
  2. Securities Unit Tracking (Ex 4b style) — per-security unit tracking with cumulative
     balances, anchored by holdings snapshots.
  3. Options Summary — all options transactions and holdings

Source reference: Fidelity implementation from Pels, Jared project (Trampe & Settles).
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict
import os

# ─── Configuration ───────────────────────────────────────────────────────────
DATA_DIR = os.path.dirname(os.path.abspath(__file__))
CASH_FILE = os.path.join(DATA_DIR, "INSTITUTION_cash_activity.xlsx")
HOLDINGS_FILE = os.path.join(DATA_DIR, "INSTITUTION_holdings_activity.xlsx")
OUTPUT_FILE = os.path.join(DATA_DIR, "INSTITUTION_tracing.xlsx")

# Styles
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, size=11, color="FFFFFF")
PERIOD_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
PERIOD_FONT = Font(bold=True, size=10)
RECON_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
RECON_FAIL_FILL = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
RECON_ITEM_FONT = Font(italic=True, color="C00000")
CHG_INV_FONT = Font(italic=True, color="808080")
MONEY_FMT = '#,##0.00'
UNITS_FMT = '#,##0.000'
THIN_BORDER = Border(bottom=Side(style='thin', color='D9D9D9'))
SEC_HEADER_FILL_A = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
SEC_HEADER_FILL_B = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")


def load_data():
    """Load all data from the two extracted Excel files.

    ADAPT THIS: Column indices must match your extraction output.
    The Account Summary sheet is expected to have columns:
      A=Period Start, B=Statement Date, C=Account Number, D=Account Name,
      E=Beginning Value, F=Ending Value, G=Additions, H=Deposits,
      I=Contributions, J=Subtractions, K=Exchanges Out, L=Distributions,
      M=Transaction Costs, N=Change in Investment Value,
      O=Dividends, P=Interest, Q=Total Income,
      R=Securities Bought, S=Securities Sold
    """
    wb_cash = openpyxl.load_workbook(CASH_FILE)
    wb_hold = openpyxl.load_workbook(HOLDINGS_FILE)

    summaries = []
    ws = wb_cash['Account Summary']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] is None:  # Statement Date is col B (index 1)
            continue
        summaries.append({
            'period_start': row[0],
            'date': row[1], 'account': row[2], 'account_name': row[3],
            'beginning_value': row[4] or 0, 'ending_value': row[5] or 0,
            'additions': row[6] or 0, 'deposits': row[7] or 0,
            'contributions': row[8] or 0, 'subtractions': row[9] or 0,
            'exchanges_out': row[10] or 0, 'distributions': row[11] or 0,
            'fees': row[12] or 0, 'change_investment': row[13] or 0,
            'dividends': row[14] or 0, 'interest': row[15] or 0,
            'total_income': row[16] or 0, 'bought': row[17] or 0,
            'sold': row[18] or 0,
        })

    cash_txns = []
    ws = wb_cash['Cash Transactions']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        cash_txns.append({
            'statement_date': row[0], 'account': row[1],
            'settlement_date': row[2], 'type': row[3],
            'description': row[4], 'amount': row[5] or 0,
        })

    sec_txns = []
    ws = wb_hold['Securities Transactions']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        sec_txns.append({
            'statement_date': row[0], 'account': row[1],
            'settlement_date': row[2], 'type': row[3],
            'security_name': row[4], 'cusip': row[5],
            'quantity': row[6] or 0, 'price': row[7] or 0,
            'cost_basis': row[8], 'amount': row[9] or 0,
            'gain_loss': row[10],
        })

    holdings = []
    ws = wb_hold['Holdings Snapshot']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        holdings.append({
            'date': row[0], 'account': row[1], 'asset_class': row[2],
            'security_name': row[3], 'symbol': row[4],
            'quantity': row[5] or 0, 'price': row[6] or 0,
            'beginning_value': row[7], 'ending_value': row[8],
            'cost_basis': row[9], 'unrealized_gl': row[10],
        })

    return summaries, cash_txns, sec_txns, holdings


def is_option(name):
    if not name:
        return False
    upper = name.upper()
    return upper.startswith('CALL ') or upper.startswith('PUT ')


def get_accounts(summaries):
    seen = {}
    for s in summaries:
        if s['account'] not in seen:
            seen[s['account']] = s['account_name']
    return seen


def style_header_row(ws, row, num_cols, font=HEADER_FONT, fill=HEADER_FILL):
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = font
        cell.fill = fill
        cell.alignment = Alignment(horizontal='center', wrap_text=True)


def style_row(ws, row, num_cols, font=None, fill=None, border=None):
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=col)
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
        if border:
            cell.border = border


def build_cash_tracing(wb, summaries, cash_txns, sec_txns):
    """
    Output 1: Cash Activity Tracing per account.

    Approach:
    - Each period anchors to the statement's Beginning Value
    - All individual transactions (cash + securities) listed chronologically
    - Running cumulative = Beginning + all individual transaction amounts
    - Period-end reconciliation check using decomposed formula
    - Market Movement = Chg_Inv - Income - sec_txn_total (pure unrealized G/L)
    - Cash gap = (Deposits + Contributions + cash_subs + Income) - cash_txn_total
    - Cumulative resets each period to avoid error propagation.

    RECONCILIATION FORMULA:
    The institution's verified identity is:
      End = Beg + Additions + Subtractions + Change_in_Investment_Value

    We decompose Change_in_Investment_Value into:
      Income + sec_txn_total + market_movement

    For cash reconciliation:
      - Use deposits + contributions (NOT broad additions — excludes non-cash transfers)
      - Compute unitemized_fees = summary fees - fee_txn_total (SEC/TAF fees baked into sec amounts)
      - cash_subs = subs - unitemized_fees
      - expected_cash = deposits + contributions + cash_subs + income
      - gap = expected_cash - cash_txn_total

    Securities buy/sell amounts cancel out since both sides use parsed amounts.
    """
    accounts = get_accounts(summaries)
    num_cols = 9

    for acct, acct_name in accounts.items():
        ws = wb.create_sheet(title=f"Cash {acct[-6:]}")

        # Title
        ws.merge_cells('A1:I1')
        ws['A1'] = f"Cash Activity Tracing - {acct_name} ({acct})"
        ws['A1'].font = Font(bold=True, size=14)

        headers = ['Date', 'Statement Period', 'Activity Type', 'Description',
                   'Symbol/Ticker', 'Units', 'Amount',
                   'Cumulative Balance', 'Notes']
        for col, h in enumerate(headers, 1):
            ws.cell(row=3, column=col, value=h)
        style_header_row(ws, 3, num_cols)

        acct_summaries = sorted(
            [s for s in summaries if s['account'] == acct],
            key=lambda x: x['date']
        )
        acct_cash = [t for t in cash_txns if t['account'] == acct]
        acct_sec = [t for t in sec_txns if t['account'] == acct]

        row_num = 4

        for period_idx, summary in enumerate(acct_summaries):
            period_date = summary['date']
            # Use full date range if period_start is available (catches bimonthly statements)
            ps = summary.get('period_start')
            if ps:
                period_str = f"{ps.strftime('%m/%d/%Y')} - {period_date.strftime('%m/%d/%Y')}"
            else:
                period_str = period_date.strftime('%b %Y')

            # ── Period Beginning ──
            cumulative = summary['beginning_value']
            beg_date = ps if ps else period_date
            ws.cell(row=row_num, column=1, value=beg_date)
            ws.cell(row=row_num, column=1).number_format = 'MM/DD/YYYY'
            ws.cell(row=row_num, column=2, value=period_str)
            ws.cell(row=row_num, column=3, value='Beginning Balance')
            ws.cell(row=row_num, column=4,
                    value='Account opening balance' if period_idx == 0
                    else 'Statement beginning value')
            cell = ws.cell(row=row_num, column=7, value=summary['beginning_value'])
            cell.number_format = MONEY_FMT
            cell = ws.cell(row=row_num, column=8, value=cumulative)
            cell.number_format = MONEY_FMT
            style_row(ws, row_num, num_cols, font=PERIOD_FONT, fill=PERIOD_FILL)
            row_num += 1

            # ── Gather all transactions ──
            period_txns = []

            cash_txn_total = 0
            fee_txn_total = 0
            for t in acct_cash:
                if t['statement_date'] == period_date:
                    period_txns.append({
                        'date': t['settlement_date'] or period_date,
                        'type': t['type'],
                        'description': t['description'] or '',
                        'symbol': '',
                        'units': None,
                        'amount': t['amount'],
                    })
                    cash_txn_total += t['amount']
                    if t['type'] == 'Fee':
                        fee_txn_total += t['amount']

            sec_txn_total = 0
            for t in acct_sec:
                if t['statement_date'] == period_date:
                    sec_name = t['security_name'] or ''
                    opt = is_option(sec_name)
                    symbol = ''
                    if opt and '(' in sec_name and ')' in sec_name:
                        symbol = sec_name.split('(')[1].split(')')[0]
                    activity = f"{t['type']} (Option)" if opt else t['type']

                    period_txns.append({
                        'date': t['settlement_date'] or period_date,
                        'type': activity,
                        'description': sec_name,
                        'symbol': symbol,
                        'units': t['quantity'],
                        'amount': t['amount'],
                    })
                    sec_txn_total += t['amount']

            # Sort by date, then sources before uses (inflows before outflows).
            # On the same day, receives/sells come before buys/withdrawals so the
            # running balance never shows an artificial negative.
            period_txns.sort(key=lambda x: (x['date'], 0 if x['amount'] >= 0 else 1))

            # ── Write individual transactions ──
            for txn in period_txns:
                ws.cell(row=row_num, column=1, value=txn['date'])
                ws.cell(row=row_num, column=1).number_format = 'MM/DD/YYYY'
                ws.cell(row=row_num, column=2, value=period_str)
                ws.cell(row=row_num, column=3, value=txn['type'])
                ws.cell(row=row_num, column=4, value=txn['description'])
                ws.cell(row=row_num, column=5, value=txn['symbol'])
                if txn['units'] is not None:
                    cell = ws.cell(row=row_num, column=6, value=txn['units'])
                    cell.number_format = UNITS_FMT
                cell = ws.cell(row=row_num, column=7, value=txn['amount'])
                cell.number_format = MONEY_FMT
                cumulative += txn['amount']
                cell = ws.cell(row=row_num, column=8, value=round(cumulative, 2))
                cell.number_format = MONEY_FMT
                style_row(ws, row_num, num_cols, border=THIN_BORDER)
                row_num += 1

            # ── Period End: Reconciliation Summary ──
            chg = summary['change_investment']
            income = summary['total_income']
            # When Account Summary omits income fields (sparse statements),
            # fall back to computing income from parsed dividend/interest transactions.
            if not income:
                income = sum(t['amount'] for t in acct_cash
                             if t['statement_date'] == period_date
                             and t['type'] in ('Dividend', 'Interest', 'Capital Gain'))
            subs = summary['subtractions']
            fees = summary['fees']
            deposits = summary['deposits']
            contributions = summary['contributions']

            # Exclude only UNITEMIZED transaction costs from subs
            unitemized_fees = round(fees - fee_txn_total, 2)
            cash_subs = round(subs - unitemized_fees, 2)

            # Market movement = the non-cash, non-trade residual
            market_movement = round(chg - income - sec_txn_total, 2)

            # Market Movement row (non-cash, always shown)
            ws.cell(row=row_num, column=1, value=period_date)
            ws.cell(row=row_num, column=1).number_format = 'MM/DD/YYYY'
            ws.cell(row=row_num, column=2, value=period_str)
            ws.cell(row=row_num, column=3, value='Market Movement')
            ws.cell(row=row_num, column=4, value='Unrealized gains/losses (non-cash)')
            cell = ws.cell(row=row_num, column=7, value=market_movement)
            cell.number_format = MONEY_FMT
            cumulative += market_movement
            cell = ws.cell(row=row_num, column=8, value=round(cumulative, 2))
            cell.number_format = MONEY_FMT
            style_row(ws, row_num, num_cols, font=CHG_INV_FONT, border=THIN_BORDER)
            row_num += 1

            # Cash gap: are parsed cash txns matching summary cash flows + income?
            expected_cash = round(deposits + contributions + cash_subs + income, 2)
            gap = round(expected_cash - cash_txn_total, 2)
            if abs(gap) >= 0.01:
                ws.cell(row=row_num, column=1, value=period_date)
                ws.cell(row=row_num, column=1).number_format = 'MM/DD/YYYY'
                ws.cell(row=row_num, column=2, value=period_str)
                ws.cell(row=row_num, column=3, value='Reconciling Adj')

                parts = []
                if deposits: parts.append(f"Dep={deposits:,.2f}")
                if contributions: parts.append(f"Contr={contributions:,.2f}")
                if cash_subs: parts.append(f"Subs={cash_subs:,.2f}")
                if income: parts.append(f"Income={income:,.2f}")
                ws.cell(row=row_num, column=4,
                        value=f"Expected cash={expected_cash:,.2f} ({'; '.join(parts)}) vs recorded={cash_txn_total:,.2f}")
                cell = ws.cell(row=row_num, column=7, value=gap)
                cell.number_format = MONEY_FMT
                cumulative += gap
                cell = ws.cell(row=row_num, column=8, value=round(cumulative, 2))
                cell.number_format = MONEY_FMT
                style_row(ws, row_num, num_cols, font=RECON_ITEM_FONT, border=THIN_BORDER)
                row_num += 1

            # Period End row
            ws.cell(row=row_num, column=1, value=period_date)
            ws.cell(row=row_num, column=1).number_format = 'MM/DD/YYYY'
            ws.cell(row=row_num, column=2, value=period_str)
            ws.cell(row=row_num, column=3, value='Ending Balance')
            ws.cell(row=row_num, column=4, value='Statement ending value')
            cell = ws.cell(row=row_num, column=7, value=summary['ending_value'])
            cell.number_format = MONEY_FMT
            cell = ws.cell(row=row_num, column=8, value=round(summary['ending_value'], 2))
            cell.number_format = MONEY_FMT

            # Summary amounts in Notes column
            notes = []
            if deposits: notes.append(f"Dep:{deposits:,.2f}")
            if contributions: notes.append(f"Contr:{contributions:,.2f}")
            if cash_subs: notes.append(f"Subs:{cash_subs:,.2f}")
            if fees: notes.append(f"TxnFees:{fees:,.2f}")
            if income: notes.append(f"Income:{income:,.2f}")
            if sec_txn_total: notes.append(f"SecNet:{sec_txn_total:,.2f}")
            notes.append(f"Mkt:{market_movement:,.2f}")
            if notes:
                ws.cell(row=row_num, column=9, value=' | '.join(notes))
            style_row(ws, row_num, num_cols, font=PERIOD_FONT, fill=RECON_FILL)
            row_num += 1

        # Column widths
        widths = [12, 12, 24, 55, 14, 12, 14, 16, 50]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A4'

        # Count reconciling items
        recon_count = sum(1 for r in ws.iter_rows(min_row=4, values_only=True)
                        if r[2] == 'Reconciling Adj')
        print(f"  Cash tracing: {acct} - {row_num - 4} rows, {recon_count} reconciling items")


def build_symbol_map(holdings, sec_txns):
    """
    Build a mapping from security names to canonical (symbol, display_name) pairs.
    Uses holdings symbols as the authoritative source, then matches transaction names.
    """
    symbol_display = {}
    name_to_symbol = {}

    for h in holdings:
        name = h['security_name']
        sym = h['symbol']
        if not name or h['asset_class'] == 'Core Account' or is_option(name):
            continue
        if sym:
            name_to_symbol[name] = sym
            if sym not in symbol_display or len(name) < len(symbol_display[sym]):
                symbol_display[sym] = name

    def base_name(full_name):
        if not full_name:
            return ''
        words = full_name.strip().split()
        base = []
        for w in words:
            if w.replace('-', '').isdigit() and len(w) >= 6:
                break
            elif w.startswith('ISIN') or w.startswith('SEDOL') or w.startswith('#'):
                break
            else:
                base.append(w)
        return ' '.join(base).rstrip()

    base_to_symbol = {}
    for name, sym in name_to_symbol.items():
        bn = base_name(name)
        if bn and sym:
            base_to_symbol[bn] = sym

    txn_name_to_key = {}
    for t in sec_txns:
        name = t['security_name']
        if not name or is_option(name):
            continue
        if name in txn_name_to_key:
            continue

        if name in name_to_symbol:
            sym = name_to_symbol[name]
            txn_name_to_key[name] = (sym, symbol_display.get(sym, name))
            continue

        bn = base_name(name)
        matched = False
        for known_base, sym in base_to_symbol.items():
            if bn.startswith(known_base.split()[0]) and known_base.startswith(bn.split()[0]):
                bn_words = bn.split()[:2]
                kb_words = known_base.split()[:2]
                if bn_words == kb_words or (len(bn_words) >= 1 and len(kb_words) >= 1
                                            and bn_words[0] == kb_words[0]):
                    txn_name_to_key[name] = (sym, symbol_display.get(sym, name))
                    matched = True
                    break

        if not matched:
            clean = bn or name
            txn_name_to_key[name] = (clean, name)

    holding_name_to_key = {}
    for name, sym in name_to_symbol.items():
        holding_name_to_key[name] = (sym, symbol_display.get(sym, name))
    for h in holdings:
        name = h['security_name']
        if name and name not in holding_name_to_key and h['asset_class'] != 'Core Account' and not is_option(name):
            bn = base_name(name)
            holding_name_to_key[name] = (bn or name, name)

    return txn_name_to_key, holding_name_to_key


def build_securities_tracking(wb, summaries, sec_txns, holdings):
    """
    Output 2: Securities Unit Tracking per account.

    Groups by security (using symbol-based normalization).
    Uses holdings snapshots to anchor positions each period.
    Shows transactions between snapshots.
    Position adjustments capture DRIP reinvestments and other
    unlisted unit changes.
    """
    accounts = get_accounts(summaries)
    num_cols = 8
    txn_name_map, hold_name_map = build_symbol_map(holdings, sec_txns)

    for acct, acct_name in accounts.items():
        ws = wb.create_sheet(title=f"Units {acct[-6:]}")

        ws.merge_cells('A1:H1')
        ws['A1'] = f"Securities Unit Tracking - {acct_name} ({acct})"
        ws['A1'].font = Font(bold=True, size=14)

        headers = ['Security', 'Date', 'Statement Period', 'Activity Type',
                   'Units', 'Price', 'Amount', 'Cumulative Units']
        for col, h in enumerate(headers, 1):
            ws.cell(row=3, column=col, value=h)
        style_header_row(ws, 3, num_cols)

        acct_sec = [t for t in sec_txns
                    if t['account'] == acct and not is_option(t['security_name'])]
        acct_holdings = [h for h in holdings
                        if h['account'] == acct
                        and not is_option(h['security_name'])
                        and h['asset_class'] != 'Core Account']

        security_groups = defaultdict(lambda: {'txns': [], 'holdings': [], 'display': ''})

        for t in acct_sec:
            key, display = txn_name_map.get(t['security_name'], (t['security_name'], t['security_name']))
            security_groups[key]['txns'].append(t)
            if not security_groups[key]['display']:
                security_groups[key]['display'] = display

        for h in acct_holdings:
            key, display = hold_name_map.get(h['security_name'], (h['security_name'], h['security_name']))
            security_groups[key]['holdings'].append(h)
            if not security_groups[key]['display'] or len(display) < len(security_groups[key]['display']):
                security_groups[key]['display'] = display

        sorted_keys = sorted(k for k in security_groups if k)

        row_num = 4
        total_adjustments = 0

        for sec_idx, sec_key in enumerate(sorted_keys):
            group = security_groups[sec_key]
            display_name = group['display'] or sec_key
            txns = sorted(group['txns'],
                         key=lambda x: (x['statement_date'], x['settlement_date'] or x['statement_date']))
            holdings_list = sorted(group['holdings'], key=lambda x: x['date'])

            sec_fill = SEC_HEADER_FILL_A if sec_idx % 2 == 0 else SEC_HEADER_FILL_B
            if sec_key != display_name and f'({sec_key})' not in display_name:
                label = f"{display_name} ({sec_key})"
            else:
                label = display_name
            ws.cell(row=row_num, column=1, value=label)
            ws.cell(row=row_num, column=1).font = Font(bold=True, size=11)
            for c in range(1, num_cols + 1):
                ws.cell(row=row_num, column=c).fill = sec_fill
            row_num += 1

            holdings_by_date = {h['date']: h for h in holdings_list}
            txns_by_period = defaultdict(list)
            for t in txns:
                txns_by_period[t['statement_date']].append(t)

            relevant_periods = sorted(set(
                list(holdings_by_date.keys()) + list(txns_by_period.keys())
            ))

            cum_units = 0
            first_period = True

            for period_date in relevant_periods:
                period_str = period_date.strftime('%b %Y')
                h = holdings_by_date.get(period_date)
                period_txns = sorted(
                    txns_by_period.get(period_date, []),
                    key=lambda x: x['settlement_date'] or x['statement_date']
                )

                if first_period:
                    if h and not period_txns:
                        cum_units = h['quantity']
                        ws.cell(row=row_num, column=2, value=period_date)
                        ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
                        ws.cell(row=row_num, column=3, value=period_str)
                        ws.cell(row=row_num, column=4, value='Opening Position')
                        cell = ws.cell(row=row_num, column=5, value=h['quantity'])
                        cell.number_format = UNITS_FMT
                        if h['price']:
                            cell = ws.cell(row=row_num, column=6, value=h['price'])
                            cell.number_format = MONEY_FMT
                        if h['ending_value']:
                            cell = ws.cell(row=row_num, column=7, value=h['ending_value'])
                            cell.number_format = MONEY_FMT
                        cell = ws.cell(row=row_num, column=8, value=round(cum_units, 4))
                        cell.number_format = UNITS_FMT
                        style_row(ws, row_num, num_cols,
                                 font=Font(italic=True, color="808080"), border=THIN_BORDER)
                        row_num += 1
                        first_period = False
                        continue
                    elif h and period_txns:
                        txn_unit_sum = sum(t['quantity'] for t in period_txns)
                        opening = h['quantity'] - txn_unit_sum
                        if abs(opening) > 0.001:
                            cum_units = opening
                            ws.cell(row=row_num, column=2, value=period_date)
                            ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
                            ws.cell(row=row_num, column=3, value=period_str)
                            ws.cell(row=row_num, column=4, value='Opening Position (derived)')
                            cell = ws.cell(row=row_num, column=5, value=round(opening, 4))
                            cell.number_format = UNITS_FMT
                            cell = ws.cell(row=row_num, column=8, value=round(cum_units, 4))
                            cell.number_format = UNITS_FMT
                            style_row(ws, row_num, num_cols,
                                     font=Font(italic=True, color="808080"), border=THIN_BORDER)
                            row_num += 1
                    first_period = False

                for t in period_txns:
                    ws.cell(row=row_num, column=2, value=t['settlement_date'] or t['statement_date'])
                    ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
                    ws.cell(row=row_num, column=3, value=period_str)
                    ws.cell(row=row_num, column=4, value=t['type'])
                    cell = ws.cell(row=row_num, column=5, value=t['quantity'])
                    cell.number_format = UNITS_FMT
                    if t['price']:
                        cell = ws.cell(row=row_num, column=6, value=t['price'])
                        cell.number_format = MONEY_FMT
                    if t['amount']:
                        cell = ws.cell(row=row_num, column=7, value=t['amount'])
                        cell.number_format = MONEY_FMT
                    cum_units += t['quantity']
                    cell = ws.cell(row=row_num, column=8, value=round(cum_units, 4))
                    cell.number_format = UNITS_FMT
                    style_row(ws, row_num, num_cols, border=THIN_BORDER)
                    row_num += 1

                if h:
                    pos_diff = round(cum_units - h['quantity'], 4)
                    if abs(pos_diff) > 0.001:
                        total_adjustments += 1
                        adj = round(h['quantity'] - cum_units, 4)
                        ws.cell(row=row_num, column=2, value=period_date)
                        ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
                        ws.cell(row=row_num, column=3, value=period_str)
                        ws.cell(row=row_num, column=4,
                                value=f'Adj (DRIP/other) to {h["quantity"]:.3f}')
                        cell = ws.cell(row=row_num, column=5, value=adj)
                        cell.number_format = UNITS_FMT
                        cum_units = h['quantity']
                        cell = ws.cell(row=row_num, column=8, value=round(cum_units, 4))
                        cell.number_format = UNITS_FMT
                        style_row(ws, row_num, num_cols, font=RECON_ITEM_FONT, border=THIN_BORDER)
                        row_num += 1

            # Final position
            last_hold_date = holdings_list[-1]['date'] if holdings_list else None
            last_txn_date = txns[-1]['statement_date'] if txns else None
            if last_hold_date and last_txn_date:
                final_date = max(last_hold_date, last_txn_date)
            else:
                final_date = last_hold_date or last_txn_date

            if final_date:
                ws.cell(row=row_num, column=2, value=final_date)
                ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
                ws.cell(row=row_num, column=3, value=final_date.strftime('%b %Y'))
                ws.cell(row=row_num, column=4, value='Final Position')

                last_hold = holdings_list[-1] if holdings_list else None
                if last_hold and last_hold['date'] == final_date:
                    cell = ws.cell(row=row_num, column=5, value=last_hold['quantity'])
                    cell.number_format = UNITS_FMT
                    if last_hold['ending_value']:
                        cell = ws.cell(row=row_num, column=7, value=last_hold['ending_value'])
                        cell.number_format = MONEY_FMT
                    pos_ok = abs(cum_units - last_hold['quantity']) < 0.001
                else:
                    cell = ws.cell(row=row_num, column=5, value=round(cum_units, 4))
                    cell.number_format = UNITS_FMT
                    pos_ok = True

                cell = ws.cell(row=row_num, column=8, value=round(cum_units, 4))
                cell.number_format = UNITS_FMT
                style_row(ws, row_num, num_cols, font=PERIOD_FONT,
                         fill=RECON_FILL if pos_ok else RECON_FAIL_FILL)
                row_num += 1

            row_num += 1  # blank separator

        widths = [50, 12, 12, 28, 14, 12, 14, 14]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A4'

        print(f"  Unit tracking: {acct} - {len(sorted_keys)} securities, "
              f"{total_adjustments} DRIP/position adjustments")


def build_options_summary(wb, sec_txns, holdings):
    """Output 3: Options transactions and holdings summary."""
    ws = wb.create_sheet(title="Options")

    ws.merge_cells('A1:K1')
    ws['A1'] = "Options Activity Summary"
    ws['A1'].font = Font(bold=True, size=14)

    # Options Transactions
    ws.merge_cells('A3:K3')
    ws['A3'] = "Options Transactions"
    ws['A3'].font = Font(bold=True, size=12, color="4472C4")

    txn_headers = ['Account', 'Settlement Date', 'Statement Period', 'Type',
                   'Security Name', 'CUSIP', 'Quantity', 'Price', 'Cost Basis',
                   'Amount', 'Gain/Loss']
    for col, h in enumerate(txn_headers, 1):
        ws.cell(row=4, column=col, value=h)
    style_header_row(ws, 4, len(txn_headers))

    opt_txns = sorted(
        [t for t in sec_txns if is_option(t['security_name'])],
        key=lambda x: (x['account'], x['settlement_date'] or x['statement_date'])
    )

    row_num = 5
    for t in opt_txns:
        ws.cell(row=row_num, column=1, value=t['account'])
        ws.cell(row=row_num, column=2, value=t['settlement_date'])
        ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
        ws.cell(row=row_num, column=3, value=t['statement_date'].strftime('%b %Y'))
        ws.cell(row=row_num, column=4, value=t['type'])
        ws.cell(row=row_num, column=5, value=t['security_name'])
        ws.cell(row=row_num, column=6, value=t['cusip'])
        cell = ws.cell(row=row_num, column=7, value=t['quantity'])
        cell.number_format = UNITS_FMT
        cell = ws.cell(row=row_num, column=8, value=t['price'])
        cell.number_format = MONEY_FMT
        if t['cost_basis'] is not None:
            cell = ws.cell(row=row_num, column=9, value=t['cost_basis'])
            cell.number_format = MONEY_FMT
        cell = ws.cell(row=row_num, column=10, value=t['amount'])
        cell.number_format = MONEY_FMT
        if t['gain_loss'] is not None:
            cell = ws.cell(row=row_num, column=11, value=t['gain_loss'])
            cell.number_format = MONEY_FMT
        style_row(ws, row_num, len(txn_headers), border=THIN_BORDER)
        row_num += 1

    # Options Holdings
    row_num += 2
    ws.merge_cells(f'A{row_num}:K{row_num}')
    ws.cell(row=row_num, column=1, value="Options Holdings Snapshots")
    ws.cell(row=row_num, column=1).font = Font(bold=True, size=12, color="4472C4")
    row_num += 1

    hold_headers = ['Account', 'Statement Date', 'Asset Class', 'Security Name',
                    'Symbol', 'Quantity', 'Price', 'Beginning Value',
                    'Ending Value', 'Cost Basis', 'Unrealized G/L']
    for col, h in enumerate(hold_headers, 1):
        ws.cell(row=row_num, column=col, value=h)
    style_header_row(ws, row_num, len(hold_headers))
    row_num += 1

    opt_holdings = sorted(
        [h for h in holdings if is_option(h['security_name'])],
        key=lambda x: (x['account'], x['date'], x['security_name'])
    )

    for h in opt_holdings:
        ws.cell(row=row_num, column=1, value=h['account'])
        ws.cell(row=row_num, column=2, value=h['date'])
        ws.cell(row=row_num, column=2).number_format = 'MM/DD/YYYY'
        ws.cell(row=row_num, column=3, value=h['asset_class'])
        ws.cell(row=row_num, column=4, value=h['security_name'])
        ws.cell(row=row_num, column=5, value=h['symbol'])
        cell = ws.cell(row=row_num, column=6, value=h['quantity'])
        cell.number_format = UNITS_FMT
        cell = ws.cell(row=row_num, column=7, value=h['price'])
        cell.number_format = MONEY_FMT
        if h['beginning_value'] is not None:
            cell = ws.cell(row=row_num, column=8, value=h['beginning_value'])
            cell.number_format = MONEY_FMT
        if h['ending_value'] is not None:
            cell = ws.cell(row=row_num, column=9, value=h['ending_value'])
            cell.number_format = MONEY_FMT
        if h['cost_basis'] is not None:
            cell = ws.cell(row=row_num, column=10, value=h['cost_basis'])
            cell.number_format = MONEY_FMT
        if h['unrealized_gl'] is not None:
            cell = ws.cell(row=row_num, column=11, value=h['unrealized_gl'])
            cell.number_format = MONEY_FMT
        style_row(ws, row_num, len(hold_headers), border=THIN_BORDER)
        row_num += 1

    widths = [14, 14, 12, 55, 10, 10, 10, 14, 14, 14, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A5'

    print(f"  Options: {len(opt_txns)} transactions, {len(opt_holdings)} holdings snapshots")


def main():
    print("Loading extracted data...")
    summaries, cash_txns, sec_txns, holdings = load_data()
    print(f"  {len(summaries)} account-months, {len(cash_txns)} cash txns, "
          f"{len(sec_txns)} securities txns, {len(holdings)} holdings")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    print("\nBuilding Output 1: Cash Activity Tracing...")
    build_cash_tracing(wb, summaries, cash_txns, sec_txns)

    print("\nBuilding Output 2: Securities Unit Tracking...")
    build_securities_tracking(wb, summaries, sec_txns, holdings)

    print("\nBuilding Output 3: Options Summary...")
    build_options_summary(wb, sec_txns, holdings)

    print(f"\nSaving to {OUTPUT_FILE}...")
    wb.save(OUTPUT_FILE)
    print("Done!")


if __name__ == '__main__':
    main()
