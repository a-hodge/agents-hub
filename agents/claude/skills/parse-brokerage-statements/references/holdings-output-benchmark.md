---
benchmark: brokerage-holdings-event-level
validated_from: Erusta MS x7870 event rebuild
updated: 2026-05-13
---

# Brokerage Holdings Output Benchmark

Use this as the target output for holdings extractions. The benchmark is the
Erusta Morgan Stanley x7870 event rebuild:

- Case artifact: `Analysis/parsed/ms_7870_event_reparse.xlsx`
- Parser artifact: `Analysis/parsed/parse_ms_7870_event_rebuild.py`
- Skill example copy: `references/examples/ms-7870-event-benchmark/ms_7870_event_reparse.xlsx`
- Skill parser copy: `references/examples/ms-7870-event-benchmark/parse_ms_7870_event_rebuild.py`
- Validation result: 84/84 holdings control months tied; 83/83 tracked
  securities passed share rollforward audit; 0 parser warnings.

## Workbook Tabs

The holdings workbook should include these tabs when the source statements
support them:

| Sheet | Purpose |
|---|---|
| `Holdings Control Audit` | Ties parsed holdings market value to statement ending account value by period. |
| `Holdings Snapshot` | One row per security position per statement period. |
| `Securities Transactions` | Normalized buy/sell/security activity ledger, including statement-sourced share events. |
| `Corporate Actions` | Narrow view of exchange delivered in/out and similar corporate-action rows. |
| `Source Share Events` | All non-standard but source-visible share-count events. |
| `Shares Tracking` | Per-security chronological rollforward of units. This is the primary usability/audit tab. |
| `Share Rollforward Audit` | One row per security showing final rollforward quantity vs expected final quantity. |
| `Names|Tkrs` | Security name/ticker authority table when needed for identifier cleanup. |
| `Warnings` | Parser warnings and unresolved issues. Empty is acceptable and preferred. |

## Source Share Events

Do not rely on inferred position changes if the statement contains source event
rows. Parse these into both `Source Share Events` and `Securities Transactions`:

- `Exchange Delivered Out` / `Exchange Received In`
- `Stock Split` / reverse split / split ratio rows
- `Dividend Reinvestment`
- `LT Cap Gain Reinvestment`
- `ST Cap Gain Reinvestment`
- `Cap Gain Reinvestment`
- `Transfer into Account`
- `Transfer out of Account`
- Any provider-specific "Other Activity" row that changes units

Each source event row should preserve:

- Statement Date
- Account Number
- Trade Date
- Settlement Date, if shown
- Type
- Security Name
- CUSIP, if shown
- Symbol
- Quantity, signed for unit movement
- Price, if shown
- Amount, if shown
- Source Section
- Source Line, copied from extracted text
- Comments, such as split ratio or conversion note
- Filename

## Shares Tracking Rules

`Shares Tracking` is the human-facing audit trail. It should be readable enough
to inspect without returning to the parser code.

Required columns:

- Security
- Date
- Statement Period
- Activity Type
- Units
- Price
- Amount
- Cumulative Units
- Expected Final Units
- Final Difference
- Audit Status
- Source Line

For each security:

1. Start with an `Opening Position` row.
2. Add all share-changing transactions and source share events in date order.
3. Add a `Final Position` row.
4. Expected final units equal the final statement quantity if the security is
   held on the last statement date; otherwise expected final units equal zero.
5. `Audit Status` is `OK` only when cumulative units equal expected final units
   within rounding tolerance.

## Audit Standard

The parser is not done merely because holdings market value ties. A litigation
grade holdings parse should also satisfy:

- Holdings control ties every statement period to the statement ending value.
- Share rollforward audit is `OK` for every security, or every exception is
  isolated with source-backed explanation.
- Corporate actions and transfers are represented as transactions, not just
  inferred adjustments.
- Any inferred adjustment is labeled as inferred, segregated from source events,
  and treated as a follow-up item.

## Complete Means No Open Audit Exceptions

The end state is a no-open-audit workbook set:

- Cash audit: every balance row ties running cash to statement ending cash.
- Holdings control: every statement period ties parsed holdings to statement
  ending account value.
- Share rollforward: every security is `OK`.
- Warnings: empty, or explicitly explained as document limitations/follow-ups.

If any cash balance row is off, any holdings-control row is `Review`, or any
security rollforward is `REVIEW`, the extraction is still in QC/repair. Do not
call it complete.

## Erusta x7870 Lessons

The original parse could tie ending holdings value while still missing critical
share events. The May 2020 AMLP example proved the issue:

- Statement source rows:
  - `5/15 Exchange Delivered Out ALERIAN MLP ETF (3,496.000)`
  - `5/15 Exchange Received In ALERIAN MLP ETF 699.000`
- Correct output:
  - two explicit transaction rows dated 2020-05-15
  - signed quantities `-3,496` and `699`
  - source lines preserved
  - share tracking rolls forward to 699 units after the event

Other x7870 repair classes that must be parsed source-first:

- Reinvestments were numerous and share-changing.
- Stock splits appeared as explicit source rows and should not be inferred when
  those rows exist.
- Transfer-out amounts may appear as dollar-parentheses strings, e.g.
  `$(15,128.64)`.
- Generic security-name matching can collide across related Invesco Equal Weight
  ETFs; use exact name/ticker authority where possible.

## Erusta x1890 Additions

MS x1890 confirmed the same event-level target, but added balance-sheet parsing
lessons:

- Strip production/Bates stamps before amount extraction; strings like
  `2026.02.10...` can be misread as dollar amounts.
- For Morgan Stanley open-end mutual funds, parse the fund `Total` row, not only
  the `Purchases` tax-lot row. The total row captures reinvested-share lots and
  is required for holdings control and share rollforward.
- For CDs, use the statement's market value including accrued interest when
  Morgan Stanley reports `TOTAL CERTIFICATES OF DEPOSIT`.
- Do not blindly subtract `NET UNSETTLED PURCHASES/SALES` from holdings control;
  first verify whether the statement ending value already includes the new
  position.
- For `Cash, BDP, MMFs` rows that show both beginning and ending balances, use
  the ending balance and skip embedded `OPENING CASH` references.

Cash extraction lesson:

- The same production/Bates stamp issue applies to brokerage cash activity
  parsers, not just holdings. In MS x1890, these stamps caused false `2026.02`
  cash amounts and made the running cash audit drift. Strip production metadata
  before applying dollar-amount regexes.
