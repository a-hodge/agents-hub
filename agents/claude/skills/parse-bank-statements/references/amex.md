---
provider: "American Express"
aliases: ["Amex", "AMEX", "American Express", "AmericanExpress"]
account_patterns: ["\\d-\\d{5}", "-\\d{5}", "XXXX-XXXXXX-\\d{5}"]
filename_patterns: ["^\\d{4}-\\d{2}-\\d{2}\\.pdf$", "year\\s+\\d{4}", "year to date \\d{4}"]
status: "validated"
cases_used: ["Gorena, Deana (2026)"]
---

# American Express

Amex statements come in two distinct formats from the same source folder. **Detect by filename, not content** — both are native digital PDFs (no OCR noise) but have completely different layouts.

## Two Formats

### Format A: Monthly Statements
- **Filename:** `YYYY-MM-DD.pdf` (closing-date naming). Sometimes `YYYY-MM-DD (1).pdf` for duplicates.
- **Coverage seen:** Platinum 2017–2022 in Gorena case
- **Pages:** typically 14–18 pages (Account Summary, transaction sections, fee/interest detail, legal text)
- **Reconciles to the cent:** verified across 68 statements

### Format B: Yearly Transaction Reports
- **Filename:** `*year YYYY*.pdf` or `*year to date YYYY*.pdf`
- **Coverage seen:** Platinum 2023, 2024, 2025-YTD in Gorena case (when monthly statements weren't available)
- **Pages:** 4–25+ depending on activity
- **Tabular layout** with Date | Description | CardMember | Account# | Amount | ExtendedDetails | Address | City/State | Zip | Country | Reference | Category columns
- **Use word-position extraction** (`page.extract_words`), not text-flow — the column layout smushes together with `extract_text()`
- **No per-period summary** to verify against — emit per-cardmember subtotals as audit anchors

### Format detection
```python
def detect_format(filename: str) -> str:
    if re.match(r'^\d{4}-\d{2}-\d{2}(\s*\(\d+\))?\.pdf$', filename, re.IGNORECASE):
        return 'monthly'
    if 'year' in filename.lower():
        return 'yearly'
    return 'unknown'
```

## Account Identifier
- Multiple cardmembers share an account: primary + additional cards (e.g., DAVID R GORENA + DEANA GORENA)
- **Account ending changes over time** for the same cardmember (e.g., `3-98008` → `3-99006` → `-93009` across years). Track by both name AND ending.
- Monthly: `Account Ending(\d+-\d+)` or `Card Ending(\d+-\d+)`. Cardmember sub-headers in New Charges section.
- Yearly: each row carries cardmember name + suffix in dedicated columns at fixed x-positions.

## Monthly Format Details

### Repeatable monthly workflow

1. Extract page 1 summary first and lock the reconciliation target: Account Total `Previous Balance`, `Payments/Credits`, `New Charges`, `Fees`, `Interest Charged`, and `New Balance`.
2. Parse transaction detail only after the `Payments and Credits` / `New Charges` detail sections begin. Page 1 summary text can contain the same labels and should not drive transaction extraction.
3. Keep a section state (`PAYMENT`, `CREDIT`, `CHARGE`, `FEE`, `INTEREST`) and only change state on real section headers. Continue `CHARGE` across `Detail Continued` pages.
4. After parsing each statement, compare component totals to the page 1 Account Total summary before moving to workbook assembly.
5. If a statement is off by a round transaction amount, search the PDF text for date-prefixed lines that failed the transaction regex before changing sign logic.

### Statement period detection
- Page 1 has: `Closing Date06/08/20 Account Ending3-99006` (no spaces around date)
- Regex: `Closing Date(\d{2})/?(\d{2})/(\d{2})` — captures MM, DD, YY (2-digit year)
- Year inference: `2000 + int(yy)` — Amex statements are post-2000

### Account Summary (page 1)
Three-column layout: Pay In Full | Pay Over Time | **Account Total** (rightmost). Same labels appear in each column. **Use the LAST occurrence on page 1** to get the Account Total values:

```python
def _last_match(pattern: str) -> Optional[Decimal]:
    matches = list(re.finditer(pattern, page1_text))
    return parse_amount(matches[-1].group(1)) if matches else None

previous_balance = _last_match(r'Previous Balance\s+\$?([\d,]+\.\d{2})')
payments_credits = _last_match(r'Payments/Credits\s+(-?\$?[\d,]+\.\d{2})')  # negative in PDF
new_charges      = _last_match(r'New Charges\s+\+?\$?([\d,]+\.\d{2})')
fees             = _last_match(r'Fees\s+\+?\$?([\d,]+\.\d{2})')
interest_charged = _last_match(r'Interest Charged\s+\+?\$?([\d,]+\.\d{2})')
new_balance      = _last_match(r'New Balance\s*=?\s*\$?([\d,]+\.\d{2})')
```

### Transaction sections (pages 3+)
Section state machine. Headers appear on their own line:
- `Payments and Credits` → enters PAYMENT/CREDIT block
- `Payments` (sub-header) → category=PAYMENT for following lines
- `Credits` (sub-header) → category=CREDIT for following lines
- `New Charges` → enters CHARGE block; per-cardmember sub-headers (`DAVID R GORENA` / `DEANA GORENA`) reset the active cardmember
- `Fees` → category=FEE
- `Interest Charged` → category=INTEREST

### Transaction line regex
```python
TXN_LINE_RE = re.compile(
    r'^(\d{2}/\d{2}/\d{2})(\*?)\s+(.+?)\s+(-?\$[\d,]+\.\d{2})t?\s*$'
)
```
- `*` after date = posting date marker
- **`t?` after amount is required** — Amex marks Pay Over Time transactions with a trailing `t`. Without this the regex silently drops these transactions.
- Multi-line descriptions: continuation lines have no leading date; append until next date-prefixed line

### Sign conventions (monthly format)
- **Charges:** positive in PDF (`$23.51`), positive in our output
- **Payments:** negative in PDF (`-$20,000.00`), negative in our output
- **Credits:** negative in PDF, negative in our output
- **Fees / Interest:** positive in PDF, positive in our output

### Reconciliation equation
```
sum(charges) + sum(payments+credits) + sum(fees) + sum(interest)
should equal
new_balance - previous_balance
```
Where `payments+credits` are already negative.

Per-component checks (this is what `_extract_summary` produces):
- `Payments/Credits extracted == Payments/Credits stated` (both negative)
- `New Charges extracted == New Charges stated`
- `Fees extracted == Fees stated`
- `Interest Charged extracted == Interest Charged stated`

### Running-balance verification (balance_check formula)
Emit `Beginning Balance` and `Ending Balance` marker rows around each monthly statement's transaction block in the output. Seed the first row's `balance_check` cell with the literal beginning balance, then use this Excel formula for all subsequent rows:
```
=IF(SUM(IFERROR(FIND("Balance",$G{row}),0),
        IFERROR(FIND("SUBTOTAL",$G{row}),0),
        IFERROR(FIND("RECONCILIATION",$G{row}),0)) > 0,
    $L{row-1},
    $L{row-1} + $H{row})
```
Carry-forward on marker rows; additive on transactions. Each "Ending Balance" row's computed value should equal its stated value.

### Missing-statement gap detection
If the production folder is missing one or more months, the running balance chain breaks at those boundaries. Detect this by comparing `ending_balance` of statement N to `beginning_balance` of statement N+1. When they differ, insert an explicit `⚠ MISSING STATEMENT(S)` warning row with `amount = gap_diff` so the cumulative chain auto-resyncs at the next present statement. Style red in the output xlsx. This surfaces data-production gaps that would otherwise show up as mysterious constant drift in every subsequent statement.

## Yearly Format Details

### Year detection
From filename only (page text is unreliable):
```python
m = re.search(r'year(?:\s+to\s+date)?\s+(\d{4})', filename, re.IGNORECASE)
```

### Tabular extraction — multi-line transaction blocks
Use `page.extract_words(x_tolerance=2, y_tolerance=2)` and group by Y-position. Each transaction is anchored by a **date at x ≈ 34–45** matching `\d{2}/\d{2}/\d{4}`.

**CRITICAL LESSON (v2):** Each transaction spans **2–3 Y-lines**. The rich merchant description lives on the 1–2 lines ABOVE the date line, NOT on the date line itself. The date line's "Description" column (x ≈ 77) often contains only a state abbreviation (`TX`, `CA`), a partial reference number, or a continuation word. A naive parser that reads only the date-line x77 token produces useless descriptions like `TX` or `4029357733` for significant transactions.

**Structure of a single transaction block:**
```
y=78   x244:101393614124029357733     x244:PAYPAL*NABAWIAKSA        ← reference + merchant (line N-2)
y=84   x77:PAYPAL*NABAWIAKSA          x286:PAYPAL*NABAWIAKSA  x536:BusinessServices-Internet   ← description + as-appears + category (line N-1)
y=90   x36:12/31/2023  x77:4029357733  x119:DAVIDRGORENA  x236:54.74ID  x244:33640040762DISCOUNT  ← DATE LINE (line N)
```

**Column x-position bands (wider tolerance, validated across 2023–2025):**

| Column | x-range | Notes |
|--------|---------|-------|
| Date | 30–45 | `MM/DD/YYYY` — anchor |
| Description | 65–115 | Merchant short name. **Usually empty or minimal on the date line; look up 1-2 lines.** |
| CardMember | 115–135 | `DAVIDRGORENA` / `DEANAGORENA` (word-extraction concatenates) |
| Account# | 150–180 | `-93009`, `-92019`, etc. |
| Amount | 225–260 | Leading numeric portion — jammed with extended detail (`54.74ID4029357733`). Extract with `re.match(r'^(-?[\d,]+\.\d{2})', token)` |
| AppearsOnYourStatement | 280–325 | **The cleanest merchant description.** Amex's canonical "as it appears on your statement" text. Often present on line N-1; rarely on the date line. |
| City | 365–410 | |
| Zip | 410–450 | |
| Country | 450–490 | |
| Reference | 485–520 | 15–20-digit transaction reference |
| Category | 520–610 | Amex merchant category (e.g., `Restaurant-Bar&Caf` → `Restaurant-Bar & Caf`). Very valuable for tracing. |

### v2 extraction algorithm (preceding-line walk)
```python
# 1. Find date anchor lines
date_idxs = [i for i, y in enumerate(ys)
             if re.match(r'^\d{2}/\d{2}/\d{4}$', sorted(by_y[y], key=lambda w: w['x0'])[0]['text'])]

# 2. For each date line, walk BACKWARD up to the previous date anchor,
#    collecting description/appears/category column words from preceding lines.
for di, idx in enumerate(date_idxs):
    prev_date_y = ys[date_idxs[di - 1]] if di > 0 else -999
    for back_idx in range(idx - 1, max(0, idx - 4), -1):
        y_back = ys[back_idx]
        if y_back <= prev_date_y:
            break
        # collect words in COL_DESCR, COL_APPEARS, COL_CATEGORY bands
```

**Best-description heuristic:** pick whichever is longer between the aggregated `Description` column text and the `AppearsOnYourStatement` column text; fall back to the other if one is empty.

### Word-splitting (post-extraction)
Column extraction concatenates words with no spaces (`KEITHGRIFFINATTORNDALLAS`). A `split_camel` helper improves readability:
```python
def split_camel(s):
    s = re.sub(r'(?<=[a-z])(?=[A-Z])', ' ', s)
    s = re.sub(r'(?<=[A-Z])(?=[A-Z][a-z])', ' ', s)
    s = re.sub(r'(?<=[A-Za-z])(?=\d)', ' ', s)
    s = re.sub(r'(?<=\d)(?=[A-Za-z])', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()
```
Note: pure uppercase runs like `KEITHGRIFFINATTORN` can't be split without a dictionary lookup. Accept smushed uppercase as good-enough for audit; a downstream NLP pass could split further if needed.

### Yearly category detection
Description text is despaced by extraction. Use `re.sub(r'\s+', '', descr).upper()` then check:
- `ELECTRONICPAYMENT` → PAYMENT
- `INTERESTCHARGE` → INTEREST
- `ANNUALMEMBERSHIP` / `LATEFEE` / `LATEPAYMENT` → FEE
- amount < 0 → CREDIT
- else → CHARGE

### Recommended yearly output columns
Separate `description`, `as_appears_on_statement`, `city`, `category_merchant`, `reference_id` into distinct columns rather than mashing into one. The `category_merchant` column is Amex's own merchant classification — very useful for grouping spending by type in the tracing.

## Critical Quirks

1. **The `t` Pay-Over-Time marker** trails amounts on Pay Over Time transactions: `-$3,561.43t`. Without `t?` in your amount regex, these transactions silently drop — and they tend to be larger transactions (people put bigger purchases on Pay Over Time), so missing them creates large reconciliation errors.

2. **3-column account summary on page 1** requires `last_match` semantics, not first match. The three columns left-to-right are Pay In Full, Pay Over Time, **Account Total** (your reconciliation target).

3. **Skip-list discipline (lesson learned).** Avoid broad keywords like `'Pay Over Time'`, `'Cash Advance'`, `'Detail'`, `'Summary'`, `'Amount'` in your skip list — they appear in legitimate transaction descriptions (especially Interest Charge lines which contain "Pay Over Time"). Always protect date-prefixed lines: `if _is_skip_line(s) and not _looks_like_txn(s): continue`.

4. **DEBIT/CREDIT distribution pairs.** When Amex moves money between Pay In Full and Pay Over Time portions of a payment, you'll see paired transactions:
   ```
   12/09/22* DAVID R GORENA CREDIT - DISTRIBUTION OF PAYMENT -$2,645.00
   12/09/22* DAVID R GORENA DEBIT - DISTRIBUTION OF PAYMENT $2,645.00t
   ```
   They net to $0. Both should be captured (they reconcile correctly because the negative goes to PAYMENTS/CREDITS and the positive goes to NEW CHARGES — net effect zero, but both must be present).

5. **Cardmember name in description.** For payments and credits (not New Charges), the cardmember is the first part of the description: `DAVID R GORENA ELECTRONIC PAYMENT RECEIVED-THANK`. Strip it into the cardmember field rather than leaving it in the description.

6. **Multi-line descriptions.** Transaction descriptions wrap to 1–3 additional lines (phone numbers, address, category labels). Concatenate continuation lines until the next date-prefixed line OR the next section header.

7. **Page 1 summary leaks into section state machine.** Page 1 contains "Interest Charged +$X" which triggers section detection. Subsequent skip-list filtering catches these lines, but be aware section state may flip several times on page 1 before real transactions begin on page 3.

8. **Filename duplicates.** Some folders contain `YYYY-MM-DD (1).pdf` duplicates. The format-detection regex must allow optional `(\d+)` suffix.

9. **Monthly statements also have:** Year-to-Date totals ("Total Fees in 2020 $725.00"), Interest Charge Calculation table (APR breakdown), and About Trailing Interest paragraphs. Skip these via section state (don't try to parse them as transactions).

10. **Yearly format descriptions live ABOVE the date line.** The merchant name / AppearsOnYourStatement text sits on lines y = N-6 and y = N-12; the date line at y = N often has only state codes (`TX`, `CA`) or partial reference numbers in the description column. Walk BACKWARD from each date anchor (up to the previous date anchor) to pull the full merchant name and category.

11. **Monthly spacing and Pay Over Time marker drift (Clark case, 2026).** Native AMEX monthly PDFs can extract with no space after the date (`12/29/21CTST* ...`), and newer Pay Over Time markers may extract as `⧫` instead of `t`. Confidentiality/footer letters can also glue to the amount (`L$100.00`, `I$251.53`). Use a tolerant transaction regex:
   ```python
   AMEX_TXN_RE = re.compile(
       r"^(\d{2}/\d{2}/\d{2})(\*?)\s*(.+?)\s+[A-Z]*(-?\$[\d,]+\.\d{2})(?:\s*[t⧫])?\s*$"
   )
   ```
   Also treat `Payments t Amount` as a Payments header:
   ```python
   re.match(r"^Payments(?:\s+t)?\s+Amount$", line)
   ```

12. **Pay Over Time charge detail can continue on later pages.** Do not assume all `New Charges` appear on the first detail page. Keep `section = CHARGE` through `Detail Continued` pages until a real stop marker such as `Fees`, `Interest Charged`, `About Trailing Interest`, or `Interest Charge Calculation`.

13. **Debugging missed monthly transactions.** When reconciliation is off, dump every line matching `^\d{2}/\d{2}/\d{2}` that does **not** match the transaction regex. This quickly exposes extraction artifacts such as missing spaces, `⧫`, or footer letters glued to the amount.
   ```python
   for line in text.splitlines():
       s = re.sub(r"\s+", " ", line).strip()
       if re.match(r"^\d{2}/\d{2}/\d{2}", s) and not AMEX_TXN_RE.match(s):
           print(repr(s))
   ```

## Reference parsers

- **`C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\parse_amex_platinum_gorena.py`** — full end-to-end for both formats. Validated: 68/68 monthly statements reconcile exactly across 2017–2022 (Gorena case); 1,296 yearly transactions extracted across 2023–2025. Includes balance_check formula column, Beginning/Ending Balance marker rows, `⚠ MISSING STATEMENT` gap detection, and audit XLSX with reconciliation subtotals.

- **`C:\Users\AdamHodge\_ai_sandbox_\junk_drawer\parse_amex_yearly_v2.py`** — yearly-only, with the preceding-line description-walk. Produces richer descriptions (transaction at 07/31/2025 previously extracted as `TX` now extracts as `KEITHGRIFFINATTORNDALLAS 3333 LEEPKWY TX`). Outputs separate CSV + XLSX covering only the 3 yearly files. Use this pattern when porting yearly parsing to other Amex cases.
