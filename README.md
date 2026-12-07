# Billing App

An automated billing processor for unbilled revenue reports.

## Features

- Processes Excel workbooks with billing data
- Extracts invalid billing records to a separate sheet
- Assigns staff members based on business rules
- Applies weekday-based non-billable service logic using date from filename
- Generates separate workbooks for each staff member

## Daily Billing Rules

The system uses the date extracted from the filename (MMDDYYYY format) to determine
the day's schedule automatically — there are no manual day-of-week toggles.

**Self Pay**: every row with `GROUPFLD2` = "Self Pay" goes to **CB**. Every Self Pay
service bills every day of the week, with no exceptions (including e-care).

**Insurance** (`GROUPFLD2` = "Insurance") rows are split between **Cathy** and
**Jasmine**. `GROUPFLD2` values other than "Insurance" or "Self Pay" never
reach Cathy or Jasmine — they are marked Unable to Bill.

**Every day of the week, everything that goes to Cathy or Jasmine is split
exactly in half between them.** That "shared pool" is every Insurance row
either of them would get:

- **Professional** services (Claim Type `CMS-1500`), which bill every
  day of the week — except e-care, which is Tuesday-only whatever the
  Claim Type. `UB-04` is **not** Professional: it's the paper version of
  the `837I` (institutional) claim, so UB-04 and 837I rows follow the
  same schedule below.
- **IOP** (including Telemed IOP), which bills every day of the week.
- **Day Treatment** (any service with "Day Treatment" in its name, e.g.
  "Telemed: Day Treatment Mass"), which is billed like IOP: every day of
  the week, whatever the Claim Type.
- **Programming** (Detox, Residential), which bills Tuesday, Thursday,
  Friday, and weekends; it is Unable to Bill on Monday and Wednesday.
- **E-care**, which bills on Tuesdays only (regardless of Claim Type).

Any other Insurance service on a claim type that isn't CMS-1500
(837I, UB-04, Standard Invoice, or blank), such as Case Management or
Acupuncture on a Standard Invoice, is **Unable to Bill every day**: it
isn't Professional, and it isn't one of the scheduled services above.
The same service on a CMS-1500 claim is Professional and bills every
day.

**PHP** (Partial Hospitalization) is not in the pool: Insurance PHP goes to
**Melissa**, every day, except PHP the O'Flynn Karen rule marks Unable to
Bill, which stays Unable to Bill (see the Melissa section below).

Cathy has no payers of her own: she gets her half of the shared pool and
nothing else.

### How the split works: Day A and Day B

The shared pool is sorted alphabetically by `Client` and cut at its exact
midpoint into a first half (the A-M side) and a second half (the N-Z side).
Which half each person gets alternates every day:

| Day   | Jasmine gets              | Cathy gets                |
|-------|---------------------------|---------------------------|
| Day A | First half (clients A-M)  | Second half (clients N-Z) |
| Day B | Second half (clients N-Z) | First half (clients A-M)  |

The days run A, B, A, B, … so whoever had A-M one day has N-Z the next.

- **Which day is which** is worked out automatically from the date in the
  filename: 09/23/2026 is Day A, and each calendar day after that flips
  (09/24/2026 is Day B, 09/25/2026 is Day A, and so on). Weekends count, so
  the rotation stays in step even when a day is skipped. The Day A anchor
  date is `SPLIT_DAY_A_ANCHOR` in `billing_rules.py`.
- **Forcing a day:** the app's "Jasmine/Cathy split day" dropdown (or the
  CLI's `--split-day A|B`) overrides the automatic day for one run, in
  case the rotation ever needs correcting. After processing, the app shows
  which day it used.
- **Even comes first; the alphabet comes second.** The cut sits at
  the midpoint of the sorted pool, so the two halves are equal even when
  most clients' names fall in A-M. "A-M" and "N-Z" describe which end of
  the alphabet each half comes from; the actual boundary is wherever the
  midpoint lands, even if that's in the middle of a letter (for example,
  Jasmine might get A through "Lopez" and Cathy "Lopez" through Z). A
  client with several rows can be split across the two halves if their
  rows sit right at the midpoint.
- **Odd row counts:** an exact half isn't possible, so the second (N-Z)
  half gets the one extra row.
- **Exclusions come first.** The split is counted in the rows that
  actually reach Jasmine's and Cathy's workbooks, after the per-run
  exclusions below (Exclude Aetna, Remove Anthem, the free-text
  payer/service/division exclusions, etc.):
  - A row excluded from both of their workbooks doesn't count. It still
    appears in the Masters workbook, owned by whoever's half it sorts into.
  - A row excluded from only one person's workbook (a free-text exclusion
    with "Apply only to these staff" set to just Jasmine or just Cathy)
    goes to the **other** person, and counts toward their half. The
    remaining rows are then divided around those so the two workbooks
    still come out even, which can shift the alphabetical cut a little.
  - The only time the two can't be evened out is when the rows excluded
    for one person outnumber everything else; the other person then gets
    all the remaining rows, which is as close to even as possible.

The system recognizes e-care variants 'e-care', 'e care', 'ecare', and
'extended care' (case-insensitive). An e-care service that also mentions PHP
(e.g. "E-care PHP Housing") is e-care, not PHP: it follows the
Tuesday-only e-care schedule instead of going to Melissa.

### Funding source updates (BCBS location doesn't match the division)

An Insurance row whose BCBS payer is for a different state than its
division (`GROUPFLD1`), for example `OP NYC` with `BCBS - Other CT`, is
**not given to Cathy or Jasmine**. It's marked **Update Needed** in the
Masters workbook and listed in its own report, **`Funding Source Updates -
MMDDYYYY.xlsx`** (same columns as the Masters, laid out like CB's report).
The app shows how many rows were flagged.

Each division's state:

| State | Divisions (`GROUPFLD1`) |
|-------|-------------------------|
| CT | Detox, OP Canaan, PHP Canaan, CA - PHP (Canaan PHP), OP Wilton, Residential |
| NY | OP Chappaqua, OP Huntington, OP NYC |
| NJ | OP Ramsey |
| MA | OP Massachussets (the export's spelling; "Massachusetts" also works) |

PHP divisions for other locations are covered too: any division with the
word **PHP** in its name takes the state of the location it names, so
`NYC - PHP` and `PHP Chappaqua` are NY, `PHP Wilton` and `CA - PHP` are CT
(`CA` is Canaan), `PHP Ramsey` is NJ, and `Mass PHP` is MA. A PHP division
that names no location (or locations in two states) isn't flagged.

- **The BCBS location is the state code at the end of the payer name**:
  `BCBS - Other CT` and `BCBS - Anthem CT` are CT, `BCBS - Anthem NY` is
  NY. The plan name in the middle doesn't count, so `BCBS - Mass CT` is a
  **CT** funding source, and an `OP Massachussets` row with it is flagged.
  `BCB` (as in `BCB Anthem CT`) counts as BCBS.
- **Only known locations are compared.** A BCBS payer that doesn't end in
  CT, NY, NJ or MA (`BCBS`, `Anthem BCBS`), or a division not in the table
  above (`Extended Care`, `General Charges`, ...), is never flagged. The division
  must match the whole `GROUPFLD1` value (case-insensitive).
- **Update Needed rows are out of the Jasmine/Cathy split**, so the rest is
  still divided exactly in half.
- **It applies whether or not the row bills today.** A Residential row with
  a NY payer is Update Needed on a Wednesday too, so the funding source is
  fixed before its billing day.
- **What comes first:** Self Pay (CB), Melissa's rows (WM, PHP,
  Aetna/Humana Detox/Residential) and the O'Flynn Karen Unable to Bill rule
  keep their owners. Update Needed comes before the custom report and the
  Jasmine/Cathy split. With "Give PHP to Jasmine", a mismatched Insurance
  PHP row is Update Needed rather than Jasmine's.
- The per-run exclusions don't apply to the Funding Source Updates report:
  it's the list of funding sources to fix, not anyone's billing work.
- The division-to-state table is `DIVISION_STATES` in `billing_rules.py`
  (and the same table in `browser/src/billing-core.js`).

**Melissa** and the O'Flynn Karen "Unable to Bill" rule take priority over the
Cathy/Jasmine schedule above:
- WM/OP WM Program Level rows always go to Melissa, and so does any
  Withdrawal Management service (e.g. "Outpatient Withdrawal Management
  (OWM Appeal)"), whatever its Program Level. (Self Pay still goes to CB.)
- Insurance PHP/Partial Hospitalization rows go to Melissa (unless "Give
  PHP to Jasmine" is checked for the run), every day,
  whatever the payer or claim type — except O'Flynn Karen OP Chappaqua/OP
  NYC PHP, which stays Unable to Bill (below). She does not get an
  individual report — PHP rows are assigned to her in the Masters
  spreadsheet only. PHP is billed only on Tuesdays as an operational
  matter. (Self Pay PHP still goes to CB, like all Self Pay.)
- Detox/Residential rows billed to Aetna or Humana (and not a drug screen) go to
  Melissa.
- Billing Provider "O'Flynn, Karen" with GROUPFLD1 "OP Chappaqua" or "OP NYC" is
  always Unable to Bill, PHP included.

## Optional Per-Run Options

The checkboxes in the app are per-run options for the file being processed.
All of them are off by default, so an unchecked run follows the standard daily
schedule above. The command-line script takes the same options as flags.

| Option | Flag | Effect |
|--------|------|--------|
| Exclude Optum insurance | — | Optum utox (drug screen) rows are left out of the individual workbooks. |
| Exclude BCBS Anthem CT for PHP, Residential, and Detox | — | Those BCBS Anthem CT rows (spelled `BCBS - Anthem CT` or `BCB Anthem CT`) are left out of the individual workbooks. |
| Remove Anthem from Cathy and Jasmine reports | — | Anthem rows are left out of Cathy's and Jasmine's workbooks. |
| Don't give anyone Detox or Residential | — | Detox/Residential rows are left out of every individual workbook. |
| Include Programming (Detox/Residential) today | `--include-programming` | Programming bills regardless of the weekday, so it can be worked on a Monday or Wednesday. Billable Programming rows are split between Jasmine and Cathy as usual. E-care is unaffected and stays Tuesday-only. |
| Exclude Aetna | `--exclude-aetna` | Every Aetna row is left out of the individual workbooks. |
| Give PHP to Jasmine | `--php-to-jasmine` | Insurance PHP rows go to Jasmine's workbook instead of Melissa, on top of her half of the Jasmine/Cathy split (they don't count toward it). Self Pay PHP still goes to CB, O'Flynn Karen OP Chappaqua/OP NYC PHP stays Unable to Bill, and Melissa keeps her non-PHP rows (WM, Aetna/Humana Detox/Residential). |
| Don't give Cathy anything | `--no-cathy` | Cathy is assigned no rows at all and gets no workbook; Jasmine gets the whole shared pool. |
| Give acupuncture to (text box: a staff name) | `--acupuncture-to NAME` | Every Insurance acupuncture row, on **any** claim type and any day, goes to that person, who gets their own workbook (with the same Status dropdown as Jasmine's). CMS-1500 acupuncture comes out of the Jasmine/Cathy split, and Standard Invoice/other acupuncture, otherwise Unable to Bill, goes to them too. Self Pay acupuncture still goes to CB. WM (Melissa), O'Flynn Karen and Update Needed rows keep their owners; acupuncture comes before the custom report. Must not be a reserved name (Jasmine, CB, Melissa, Cathy, Unable to Bill, Update Needed); it may be the custom report's name, giving that person one workbook. Leave blank to skip. |
| Jasmine/Cathy split day (dropdown: Automatic / Day A / Day B) | `--split-day A` or `--split-day B` | Forces that day's split for this run instead of working it out from the filename's date. See "How the split works" above. |

Rows excluded by any of these options are still assigned in the Masters
workbook — the option only controls what reaches the individual reports.
Exclusions are applied before the Jasmine/Cathy split, so the rows left in
their two reports are what gets divided in half (see "How the split works"
above).

### Custom exclusions (free text, no code change needed)

Alongside the fixed checkboxes above, the app has two free-text fields for
one-off exclusions that don't have a checkbox yet:

- **Exclude payers containing** — a comma-separated list of terms
  (case-insensitive substring match against the Payer column). Example:
  `Cigna, Humana`.
- **Exclude services containing** — the same, matched against the Service
  column. Example: `Group Therapy`.
- **Apply only to these staff** — an optional list limiting the two fields
  above to specific staff workbooks (Jasmine, Cathy, CB). If it names only
  one of Jasmine and Cathy, the matching rows go to the other one, so their
  two workbooks stay even (see "How the split works" above). Leave it
  empty to apply them to every individual workbook, the same way Exclude
  Aetna does.

These behave exactly like the checkboxes: matching rows are left out of the
individual workbooks for that run only, and still appear in the Masters
workbook. They exist so a payer or service that comes up once — "leave out
Cigna today" — doesn't need a new checkbox, a code change, and a redeploy;
type it into the box and process the file. A rule that turns out to be
needed every time is still a good candidate to become a real checkbox later.

The command-line script takes the same fields as flags: `--exclude-payers`,
`--exclude-services`, and `--exclude-scope` (all comma-separated).

Checking both "Include Programming (Detox/Residential) today" and "Don't give
anyone Detox or Residential" is contradictory; the exclusion wins, and the app
shows a warning saying so.

### Removing a funding source by division (optional, no code change needed)

"Remove a funding source by division" excludes a payer, but only within
specific divisions, instead of everywhere. Two comma-separated fields, both
supporting **multiple values**:

- **Funding source(s) to remove** — case-insensitive substring match against
  the Payer column. Example: `BCBS, Beacon`.
- **Division(s) to remove it from** — case-insensitive substring match
  against the `GROUPFLD1` column (e.g. Residential, Detox, OP Wilton, OP
  Canaan). Example: `Residential, Detox, OP Wilton, OP Canaan`.

A row is excluded from every individual workbook only when its Payer matches
**one of** the funding source(s) **and** its GROUPFLD1 matches **one of** the
division(s) — every combination of the two lists is removed, so entering
several funding sources and several divisions in the same run covers all of
them together, not just one pair at a time. Leaving either field blank (or
entering only one of the two) does nothing; the app warns if that happens.
Rows still appear in the Masters workbook.

The command-line script takes the same fields as
`--exclude-payer-by-division-payers` and
`--exclude-payer-by-division-divisions` (both comma-separated).

### Giving Cathy nothing (optional)

When "Don't give Cathy anything" is turned on, Cathy is assigned no rows at
all for that run and no workbook is generated for her. **Jasmine** gets the whole
shared pool instead. Nothing is left unassigned: every row still appears in the
Masters workbook with an owner, and the rules that never involved Cathy
(Self Pay to CB, Melissa's rows) are untouched. The Day A/Day B rotation
keeps counting on days Cathy is skipped, so the next day's split is the
same as if she hadn't been.

### Custom report (optional, no code change needed)

The "Custom report" fields route a specific payer's rows to a **different**
staff member (not Jasmine or Cathy) without a checkbox or a code change:

- **Staff name for this report** — who the matching rows go to. Must not be
  one of the reserved names (Jasmine, CB, Melissa, Cathy, Unable to
  Bill, Update Needed); the app rejects the run with an error if it collides.
- **Payers for this report** — comma-separated, case-insensitive substring
  match against the Payer column, same matching as the custom exclusion
  fields.
- **Professional claim types only** — checked by default (only
  CMS-1500 rows for these payers are claimed). Uncheck to match any
  claim type.

This report's rows are taken out of the shared Cathy/Jasmine pool before the
split (no row is worked twice). WM/OP WM, PHP, the O'Flynn Karen rule, and
Self Pay to CB all outrank this report. Its workbook gets the same Status dropdown as
Jasmine's and Cathy's (Batch Billings and IOP included). Both fields must be
set for the report to run — a name with no payers, or payers with no name,
do nothing.

The command-line script takes the same options as `--custom-report-name`,
`--custom-report-payers`, and `--custom-report-any-claim-type` (to turn off
the Professional-only restriction).

## Reports

Individual workbooks are generated for **Cathy**, **Jasmine**, and **CB**
(empty reports are skipped, and Cathy's is not generated at all when
"Don't give Cathy anything" is on), plus the
**custom report**'s staff member when that's configured, and
**Funding Source Updates - MMDDYYYY** when any row is Update Needed (see
"Funding source updates" above). All other staff
(Melissa, Unable to Bill, etc.) are still assigned in the Masters workbook
but do not receive separate reports.

Jasmine's, Cathy's, and the custom report's workbooks share a Status column
with a dropdown list: Billed, Unable to Bill, Contractual Adj, Incomplete
Billings, Utox Batch, Inclusive Services, Batch Billings, and IOP.

### Fallback Behavior

If the filename does not contain a valid 8-digit date (MMDDYYYY), the system will:
- Use today's date for determining weekday rules
- Show a warning in the UI (for Streamlit app)
- Print a warning to console (for command-line script)

## Usage

### Offline browser version (no install, nothing uploaded)

`browser/dist/Billing App.html` is the whole app in a single file: double-click
it and it runs in Chrome or Edge, entirely on your computer, with the same
options and the same output workbooks as the Streamlit app. See
[browser/README.md](browser/README.md), including the test that checks it
against the Python app.

### Streamlit Web App

```bash
streamlit run app.py
```

Upload an Excel file with MMDDYYYY in the filename (e.g., `Report_01252026.xlsx`).

### Command-Line Script

```bash
python "Unbilled Step 1.py" "path/to/Unbilled Revenue 01252026.xlsx"
```

Add any of the per-run flags as needed, for example:

```bash
python "Unbilled Step 1.py" "path/to/file.xlsx" --include-programming --exclude-aetna

# Nothing for Cathy today (Jasmine gets the whole shared pool):
python "Unbilled Step 1.py" "path/to/file.xlsx" --no-cathy

# Force today's Jasmine/Cathy split to Day B, and remove BCBS/Beacon from the
# Residential and Detox divisions:
python "Unbilled Step 1.py" "path/to/file.xlsx" --split-day B \
    --exclude-payer-by-division-payers "BCBS, Beacon" \
    --exclude-payer-by-division-divisions "Residential, Detox"
```

## Testing

Run the unit tests for weekday rules:

```bash
python tests/test_weekday_rules.py
python tests/test_assign_staff.py
```

Or use pytest if available:

```bash
pytest tests/ -v
```

## Requirements

```
streamlit
openpyxl
```

Install dependencies:

```bash
pip install -r requirements.txt
```

## File Structure

- `app.py` - Streamlit web application (UI only; the assignment logic itself
  lives in `billing_rules.py`)
- `Unbilled Step 1.py` - Command-line processing script (same relationship
  to `billing_rules.py` as app.py)
- `billing_rules.py` - The shared assignment engine: `assign_staff`,
  `finalize_workbook`, the weekday/payer/claim-type classifiers, and the
  free-text exclusion/custom-report helpers. app.py and
  `Unbilled Step 1.py` both import from here rather than keeping their own
  copies, so a rule change can't happen in one and not the other.
- `tests/test_weekday_rules.py` - Unit tests for the classifier helpers
- `tests/test_assign_staff.py` - End-to-end tests for staff assignment,
  loaded against `Unbilled Step 1.py` (which just re-exports
  `billing_rules.assign_staff`)
- `requirements.txt` - Python dependencies
- `browser/` - The offline single-file browser version (`dist/Billing App.html`),
  its sources, and the tests comparing it with the Python app. Its rules in
  `browser/src/billing-core.js` mirror `billing_rules.py`; change both together.

## License

Proprietary
