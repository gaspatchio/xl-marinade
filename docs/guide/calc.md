# Recalculating with `marinade calc` (experimental)

!!! warning "Experimental"
    `marinade calc` and `marinade values` are experimental. They sit outside the SemVer
    contract that covers the SQLite output: file formats, status names and refusal rules can
    change in any release. Do not build a pipeline that cannot absorb that.

An extracted workbook stores results only for the inputs sitting in it, often a single
policy. `marinade calc` answers a different question: given other input values, what do
the output cells become? It recalculates the workbook with [IronCalc](https://github.com/ironcalc/ironcalc),
proves itself against the workbook's own stored values first, and puts a **status** on
every value it returns. `marinade values` returns the stored values in the same row shape,
without recalculating.

The rule behind the design: a missing value costs a missing comparison, a wrong value with
an "ok" label costs a wrong conclusion. When the calculator cannot vouch for a value, it
refuses it and says why.

## Install

```bash
pip install 'xl-marinade[calc]'
```

`marinade values` works on the base install. `marinade calc` needs the extra (it pins
`ironcalc==0.9.1`); without it the command exits with code 5.

## The files in

| Option | File | What it holds |
|---|---|---|
| `WORKBOOK` | `.xlsx` / `.xlsm` | The model, saved by Excel so it carries stored values. |
| `--policies` | `policies.csv` | One row per input set. An id column plus one column per mapped field (one per period for a range field: `prem[1]`, `prem[2]`, ...). UTF-8 (save from Excel as "CSV UTF-8"). Values are read exactly as written, spaces included; ids stay text and lose surrounding spaces, also where the id is mapped to a cell. A blank value (empty or only spaces), a duplicate id, a duplicate column name, a row with more values than the header has names (an unquoted `250,000`) or a row that stops before the header's last named column (it would leave every later column blank, even where a blank is allowed) is an error, and so is a value under a column with no name. Columns with no name (the empty trailing columns some exports add) are ignored while they are empty, and so are empty values past the last column. |
| `--map` | `map.json` | Which cell or defined name each field sets. |
| `--outputs` | repeatable | Output cells, ranges or defined names (`'Results!B5:B64'`). Ranges expand to cells. |
| `--variables` | `vars.json` | Optional. Named output variables for `rows.csv`. |
| `--check-against` | `check.json` | Optional. Stored results for other input sets, to widen the trust run. |

You must give at least one of `--outputs` and `--variables`. A key repeated in the same
object of `map.json`, `vars.json` or `check.json` is an error: JSON would keep only the
last one.

### Targets

`--outputs` and `vars.json` take a cell (`Inputs!C3`), a range (`Proj!C11:C130`) or
a defined name. A `map.json` field takes a single cell, or a defined name over one, or
a range written as an object (see [range fields](#range-fields-vectors)); a range given
as a plain string is refused with the number of cells it covers. A `check.json` output
takes a cell, or a range with a run of results columns (`"Proj!C3:C7": "C:G"`). The
`check.json` selector takes a single cell. The `sheet` entries of `check.json` take a sheet name, in any case. Sheet names and defined names ignore case letter by
letter, as in Excel (`Straße` and `Strasse` stay two names), and names may use letters
of any script (`Ärger`, `税率`). A file that defines two names differing only in case,
which Excel itself does not allow, has a target naming them refused as ambiguous.

A name can be defined for the whole workbook or for one sheet only (a sheet copied in
from another workbook often brings its own). Write a sheet's own name as
`'Sheet'!Name`. A bare name means the workbook's definition; when a sheet defines the
same name too, a bare name is refused as ambiguous, and the error says how to write each.

A whole column or row (`Calc!B:B`, `Calc!3:3`, or a name over one) covers the part of it
the sheet uses: up to the last row (or column) that holds a cell. A target that covers
no cells is an error that names it: a name that holds a formula (`OFFSET(...)` dynamic
ranges included), a constant, a broken reference (`#REF!`) or cells in another workbook,
and a whole column or row outside the range the sheet uses. Give such a target as a
plain range instead. When several targets are wrong, the error names each of them.

A name whose reference is relative (written without `$` on its row or column, such as
`Calc!B5` or `Calc!$B5`) names different cells from each cell that uses it, so it is
refused as a target too.

Inside formulas, names are read the way Excel reads them: a formula reads its own
sheet's definition of a name first, and the workbook's only when the sheet has none.

### `map.json`

```json
{
  "id_field": "policy",
  "fields": {"age": "Inputs!C3", "term": "Inputs!C4", "rate": "Rate"}
}
```

`id_field` names the policies column that holds the id (default `id`). It may also appear
in `fields`, so the id is written into a workbook cell as well. Each target must be a cell
or defined name that holds a constant; mapping onto a formula is an error, and so is
mapping onto any cell of an array formula's range (Excel cannot hold a constant there).
The same holds for a `check.json` selector. Mapping two fields onto one cell (by
address, by name, or one of each), the id field included, is an error too, since the
cell can hold only one of their values.

A field that no formula can read is an error too: its value would change nothing, and
every policy would get the stored inputs' answer as `ok` (a map one cell off, on the
label beside the input, is the usual cause). A field counts as read when any formula's
cell or range reference covers its cell, an empty one included, or when a formula reads
it through a defined name in any form Excel resolves (`Name`, a sheet's own name,
`'Sheet'!Name`), through a name holding a formula, or inside `CELL`, `INFO` or
`GETPIVOTDATA`. A field is refused only when no read can reach it: where a read cannot be
placed (an `OFFSET` or `INDIRECT` landing beyond the cell it lands on with the stored
inputs, a name holding `OFFSET` or `INDIRECT`, a name with a relative reference, a 3-D
reference such as `S1:S3!B1`), every cell it may reach is accepted. A `Sheet!Name` that
no definition answers is `#NAME?` in Excel, so it reads nothing. The id field is never
refused, since it may be written into a display cell. A field read only by outputs you
did not request is accepted. `run.json` records, under
`inputs`, the cell each field sets and whether a requested output reads it, and for an
`"unknown"` cell `unknown_via`, the read that cannot be placed that may reach it (the
first by cell, `Proj!A3: INDIRECT with a reference built by a formula`, and how many
more).

One such read anywhere (an `INDIRECT` whose sheet comes from a cell, a formula calc
cannot parse) makes every cell it may reach `"unknown"`, so it can be all that keeps a
mis-mapped field from being refused. calc checks such a field (none of whose cells any
formula provably reads, requested or not) at run level:

- Where every read that may reach it is an `OFFSET` or `INDIRECT` whose landing calc
  reads for each policy (its probe was placed, or it is not upstream of a requested
  output), calc looks at every policy in the run. If no policy's dynamic references
  reach a cell of the field (none lands on it, nor on a formula that reads it), the
  field gets a warning, on stderr and in `run.json` `warnings`, and every output of
  every policy gets `input_not_read`, status `unverified_path`: a row nobody reads is
  what a field on the wrong cells looks like. If any policy reaches it, nothing is
  said, so an `OFFSET` schedule that a long-term policy reads to the end stays `ok`
  for a short-term policy in the same run too. A run of short-term policies alone
  flags the periods none of them reaches. This applies to one-cell and range fields
  alike; a range field counts as reached when any of its cells is.
- Where a read that may reach the field is anything else (a name holding `OFFSET`, a
  3-D reference, a formula calc cannot parse), or its dynamic-reference probe could
  not be placed or read, calc only warns.

The id field is exempt.

Before each input set, every mapped input is reset to its stored value. A value outside
the cell's data-validation list refuses that input set's outputs.

#### Range fields (vectors)

An input that holds one value per period, such as a premium schedule by year, a sum
assured schedule or a fund split, is written with the `vars.json` vocabulary:

```json
{
  "id_field": "id",
  "fields": {
    "rate": "Inputs!B1",
    "prem": {"range": "Inputs!B3:B7", "period_start": 1}
  }
}
```

`policies.csv` then has one column per period, numbered from `period_start`:

```
id,rate,prem[1],prem[2],prem[3],prem[4],prem[5]
A,0.10,200,210,220,230,240
```

The range becomes one input per cell: `prem[1]` sets `Inputs!B3`, `prem[2]` sets
`Inputs!B4`, and so on. Each cell is then an ordinary input, with every check above:
it is reset to its stored value before each input set, it is checked against its own
dropdown list, it must hold a constant, and it must be read by a formula. `run.json`
records each cell under `inputs` (`prem[1]`, ... with `vector` and `period`) and each
range field under `vectors` (`range`, `period_start`, `periods`, `cells`, `blank`).
Statuses stay per output cell; `results.csv`, `rows.csv` and `paths.csv` do not change.

Setting only the first cell of a range would leave the others at their stored values.
The trust run reproduces those stored values, so nothing would notice: a 5-year
schedule stored at 100 a year, set to 200 a year, would total 660 with status `ok`
instead of 1,100. So every cell of the range is set, and each of these is an error
that names the field and the cell:

- a 2-D range, or a name whose areas lie on more than one sheet (the same rule as
  `vars.json`);
- a whole column or row (`Inputs!B:B`, `Inputs!3:3`, or a name over one). It starts at
  row 1 or column A, usually a header, and ends where the sheet's used range ends, so
  its periods would move as the sheet grows. Give the first and last cell instead;
- a missing period column (`prem[5]` when the range has 5 cells from period 1);
- an extra period column (`prem[6]`, or `prem[0]` when periods start at 1): it would set
  nothing, so it is refused rather than ignored. A bare `prem` column, or a period
  written `prem[01]` or `prem[x]`, is refused too, and so is a column that differs from
  the field's name only in case (`Prem[6]` next to `prem[1]`..`prem[5]`), which would
  otherwise be ignored as unmapped;
- a cell of the range that holds a formula or lies in an array formula's range;
- a cell of the range that no formula reads. This catches a range one row off, which
  would put each value one period late; the error says the range may be shifted and
  names the cell just before or after it when a formula reads that one, and the range
  one row above or below (one column to the left or right, for a column) when a formula
  reads a cell of it;
- a cell of the range that another field sets too (checked cell by cell, against
  one-cell fields and other ranges alike);
- a cell inside a merged cell other than its top-left cell. Excel keeps a merge's value
  only in its top-left cell, so a value set into another cell of the merge is one Excel
  could never hold. This applies to one-cell fields too. To map a range of merged
  cells, such as premiums in `B3:C3`, `D3:E3` and `F3:G3`, define a name over each
  merge's top-left cell (`Inputs!$B$3,Inputs!$D$3,Inputs!$F$3`) and give that name as
  the range; the error suggests one;
- a blank value, as for a one-cell field, unless the field opts in.

A policy whose term is shorter than the range leaves the later periods blank. A blank is
refused unless the field opts in with `"blank": "stored"`: the cell then keeps the value
the workbook stores for that input set.

```json
"prem": {"range": "Inputs!B3:B7", "period_start": 1, "blank": "stored"}
```

There is no default, because keeping the stored value is not always what a blank means.
Clearing a blank cell is not supported yet: `"blank": "clear"` is refused when the map is
loaded, because the engine reads an empty date cell differently from Excel. The opt-in
applies to a blank cell of a `check.json` input table for that field too, and `run.json`
records it under `vectors`. A name for a range field must not hold `[` or `]`, and a
one-cell field may not have the name of one of its columns (`prem[2]`).

A policy value is converted by the input cell's number format, not by the value the cell
holds (calc reads each input cell's format from the workbook: the cell's own, or its
row's or column's for a cell the sheet does not list):

- A cell formatted Text (`@`) keeps the value as text, as written, spaces included
  (`"  A "` is four characters), even when it looks like a number or a date, less one
  leading apostrophe (`'123` sets the text `123`). The one exception is text a formula
  reads as a date before 1 March 1900 (below): it is refused by name, with the advice
  to enter a date from 1 March 1900 on.
- Any other cell, whatever it held before, reads a plain number (`40`, `-1.5`, `.5`,
  `4e1`, `0042`) as that number, an ISO date (`2024-06-30`) as its Excel serial (45473),
  and `TRUE` or `FALSE` in any case as a boolean; anything else is text (`abc`, `1_000`,
  `inf`). Spaces around a number, date or boolean are ignored; other white space, such
  as the non-breaking space pasted text often carries, is refused by name.

A policy value is the cell's *value*, not what someone would type into it. Excel's
typing rules for other formats are not applied: a cell formatted as a percentage takes
`0.05` for 5% (write `0.05`, not `5`, which sets 500%). Numbers keep Python float
precision, with no 15-digit truncation (see below).

So `200` set over a placeholder such as `-` is the number 200, which `SUM` and `COUNT`
count, and `5` set into a cell holding `TRUE` is the number 5. Keeping a number as text
because the cell held text would drop it from every total without a word.

On a cell not formatted Text, these are errors that name the policy, the field and
what is wrong, rather than a guess:

- spellings Excel reads by the locale's rules: `5%`, `1,000`, `1,5`, `1.234.567`,
  `$100`, `(100)`, `4 000`, digits other than 0-9 (`٤٠`, `１２３`), fractions (`1 1/2`),
  times and date-times (`12:30`, `3:2`, `2024-06-30T12:00`), and dates not written
  `YYYY-MM-DD`. Give a plain decimal or an ISO date instead;
- a leading apostrophe (`'123`): Excel makes the rest text, so give the value without
  it, or format the cell as Text;
- error values such as `#N/A`;
- numbers outside the range Excel accepts (`1e-400`, `1e400`);
- ISO dates before 1900-03-01, on a cell formatted Text too. Excel's 1900 date system
  counts a 29 February 1900 that never was, so its serials before March 1900 are a day
  off the calendar, and it has no dates before 1900. Give the serial number instead;
  in a cell formatted Text, where a serial is text read as a date too, enter a date
  from 1 March 1900 on.
- in any cell, a value set as text (in a Text cell, or one a General cell keeps as
  text) that is not a plain number, when the engine reads it as a date before 1 March
  1900. Calc asks the engine how it reads the text: it evaluates `=DATEVALUE(A1)` and
  `=A1+0` with the text in a scratch cell, and refuses the value when `DATEVALUE`
  gives a number below 61, or when the text is not number-like and `A1+0` gives a
  whole number below 61 (a date reads as a whole number; `12:00`, 0.5, is kept).
  Number-like text is text that is a number once currency symbols (`$ € £ ¥`), `%`,
  thousands commas, white space and one sign or one pair of surrounding parentheses
  are removed (`5%`, `-$1,000.00`, `(5)`); it never goes through the `A1+0` check.
  Calc does not keep a list of date shapes. Other text stays as it was. A plain
  number (`5`, `1899`) is never refused this way. Known gap: text Excel reads as a
  date but the engine does not (`DATEVALUE` and `A1+0` both give `#VALUE!`, as for
  `Jan 1900`, which Excel reads as 1 January 1900) is not refused and stays text.
  A midnight time held as text (`0:00`, `00:00`, `0:00:00`, `12:00 AM`; `12 AM` in
  any cell) reads as serial 0 and is refused too, with a message saying so: give a
  later time or a date from 1 March 1900 on.

A number below 61 (1 March 1900) set into a cell that a formula passes directly as a
date argument (`YEAR(Inputs!B1)`, `DATEDIF(Inputs!B1,Inputs!B2,"d")`, `EDATE`,
`EOMONTH`, `WEEKDAY`, `YEARFRAC`, `DAYS`, `NETWORKDAYS`, `WORKDAY` and the other date
functions) refuses that input set for the outputs that formula feeds, with
`input_date_unsupported` naming the cell and the value. Serials 1 to 60 are a day off
the calendar in Excel's 1900 date system, and on serial 0 the engine gives `#NUM!` where
Excel computes. Enter a later date. Only a reference to the cell itself, as the date
argument, is found: a date that reaches a date function through another formula
(`YEAR(Calc!C1)` where `Calc!C1` is `=Inputs!B1`) is not checked.

A date not written `YYYY-MM-DD` is text some locale reads as a date: digits joined by
`/`, `-` or `.` whose parts can be a day (1-31), a month (1-12) and a year (one or two
digits, or four from 1900), in day-month-year, month-day-year or year-month-day order
(`30/06/2024`, `6/30/2024`, `30.06.2024`, `2024/06/30`), or two of them (`10-20`,
`6/2024`, `2024-06`); or an English month name, in any case, with a day or year
(`30-Jun-2024`, `June 30, 2024`, `Jun 2024`). Other text stays text, so ids and codes
such as `123-45-6789`, `1234-5678` or `100-200` written into a display cell are kept as
written. `--check-against` table values are set with the type they are stored with: a
table cell holding `TRUE` sets a boolean.

A number keeps every digit a Python float holds. Excel keeps 15 significant digits of a
number typed into a cell and turns the rest to zeros (`1234567890123456789` becomes
`1234567890123450000`), so a policy value with more than 15 significant digits (a long
policy number used as a lookup key, or a value written by a script with 17 digits) can
compute differently from Excel typing it. Values set by a macro or a query keep full
precision in Excel too.

The list is the validation's literal items, or the stored values of its source: a range,
a whole column (the cells it holds) or a defined name over cells (the validation sheet's
own name first, as in a formula). As in Excel, the check compares the value as it is
entered in its cell. Items typed into the validation itself (`"01,02"`) are text as
written: they match ignoring case, or by value when the entry is a number. Items read
from cells keep the cells' types: text ignores case, and a number matches number items
only, so `2025-01-01` set into a date cell matches a list of cells holding that date,
while `1` set into a number cell does not match a cell holding the text `001`. What is
not checked:

- A list fed by a formula (`INDIRECT`, `OFFSET`, a name holding one, as in cascading
  dropdowns) or by a table column (`Table1[Code]`, or a name over one) is not checked
  in this version: any value is accepted there.
- A list held in formula cells is read from the values the workbook stored, not
  recomputed for the input set.
- Only list validations are checked. Whole-number, decimal, date, length and custom
  validations are not.

### `vars.json`

```json
{
  "premium": {"range": "Proj!C11:C130", "period_start": 0},
  "reserve": {"range": "Proj!H11:H130", "period_start": 1},
  "npv":     {"cell": "Summary!B4"}
}
```

A range runs down one column or across one row of one sheet; a 2-D range, or a name
whose areas lie on more than one sheet, is an error. A name with several areas on one
sheet runs in row order, whatever order its areas were written in.
**`period_start` is required on every range and has no default**, because workbooks differ
on whether periods count from 0 or 1. Periods count from it: the first cell of the range is
period `period_start`, the next one `period_start + 1`. A single `cell` has no period (the
column is empty) and must not carry `period_start`.

### `check.json`

Optional. It names results the workbook already holds for other input sets, such as a
batch-results sheet, so the trust run can recalculate those input sets too and compare.

```json
{
  "results": {"sheet": "Results", "id_column": "A", "first_row": 2,
              "outputs": {"Summary!B13": "C"}},
  "inputs": {"table": {"sheet": "Inputs", "id_column": "A", "first_row": 2,
                       "fields": {"age": "B", "term": "C"}}}
}
```

`results.outputs` maps an output cell to the results-sheet column holding its stored value
per input set; two outputs that resolve to one cell are an error. A range output, such
as a cash-flow row by projection year, takes a run of columns written left to right:
`{"Proj!C3:C7": "C:G"}` compares `Proj!C3` with column C, `Proj!C4` with column D, and so
on. A range field in `inputs.table.fields` uses the same form (`{"prem": "C:G"}`). The
run must have exactly as many columns as the range has cells; a run of another length,
one written right to left (`G:C`), a single column for a range, a run for a single cell
and a 2-D range are each an error that names the output (or field) and its cells, since
pairing a cell with another period's column would compare the wrong numbers. Two
outputs that read one results column, two input-table fields that read one table column,
and two input-table entries that set one cell (such as `"prem[3]": "E"` next to
`"prem": "C:G"`) are errors too. `inputs` has exactly one
of `table` (a column per `map.json` field) or `selector` (a single cell, e.g.
`"Control!C4"`, that picks the input set by id; it may be a mapped field's cell too). Only
input sets the engine reproduced count towards the exercised paths.

A **mismatch** (an input set whose recalculated output differs from the stored one by more
than `--tolerance`) refuses that output only for policies that took the same path to it:

- For the mismatching set, the run records its path to the output: the outcome of every
  branch and lookup-edge probe upstream of the output.
- A policy whose own outcomes for those probes are all the same gets
  `check_against_mismatch` on that output, and the output is `refused`.
- If any of those probes is unplaced, or its reading is unsure (for the set or for the
  policy), the paths count as the same and the output is refused. The rule errs toward
  refusing.
- An output with no branch or lookup probes upstream has only one path, so a mismatch on it
  refuses it for every policy.
- A policy on a different path is judged by the usual rules: `ok` if a matching input set
  (or the stored inputs) checked its path, `unverified_path` if nothing did.

`trust_report.json` lists every mismatch under `check_against.mismatches`: the input set
id (`input_set`), the output (`cell`), `stored`, `computed`, and `relative_difference`
(measured the way the tolerance is: relative, or absolute below 1).

#### When you need `--check-against`

When a workbook stores results for only one input set, give `--check-against` whenever it
holds results for others (a batch-results sheet, a scenario table). Without it, the trust
run sees only the paths the stored inputs take. A lookup that lands in the middle of a
table for a new policy (a different age row, a different year) and a branch the stored
inputs do not take stay unverified, so most new values come back `unverified_path`.
Measured on lifelib BasicTerm (10,000 model points stored in `Batch_Results`, selector
`Control!C4`): with no check set, 100% of new values came back `unverified_path`; with 200
checked points, 100% came back `ok`, and all of them were correct.

## How a run works

1. Read the workbook's calculation settings. 1904 dates, precision as displayed or a
   Strict Open XML file refuse the whole workbook (exit code 6).
2. Extract the formula graph into a temporary database, or reuse `--ir` if it matches the
   workbook. Give `--ir` a database extracted with 0.8.1 or later: earlier ones trimmed
   formulas' text results and dropped `""` results, which the trust run then fails. An
   older one is refused (exit code 1) with "re-extract with marinade extract". The
   version checked is the one the extracting install stamped into the database.
3. Scan the formulas for [refused patterns](#refused-patterns).
4. Load a copy with every formula's stored value deleted, so the engine has to compute.
   The **trust run** compares each formula cell with what Excel stored, within
   `--tolerance` (default `1e-9`, relative or absolute), on the stored inputs and on every
   `--check-against` input set. A refused cell is not compared. A cell that reads one
   and fails (a wrong value or an engine error, directly or through other failing
   cells) is put on it: calc removed a data table's formula before loading, and
   `TODAY()` without `--as-of` or `RAND()` give another value than Excel stored. Its
   failure in `failures` is `refused_pattern`, with a detail that names the refused cell
   and keeps the stored and engine values, and the refused cell is the root in
   `failure_roots` (with its own detail, such as `data table`, and `inherited_by`). The
   reader carries no `silently_wrong` reason of its own, and its trust-run outcomes are
   still never used as branch or lookup evidence. `reads_refused` counts these cells,
   and `share` is `reproduced` out of `checked` less `reads_refused`: the share of the
   cells the trust run could judge that the engine reproduced.
5. Add probe cells on a hidden sheet that report which branch, lookup row, rounding
   input and dynamic reference each input set reaches. Probes go only into cells upstream
   of the requested outputs and into the cells a dynamic reference among them can land
   on (see [Statuses](#statuses)), and never into a cell that is already refused. A probe is
   the part of the cell's formula it reports on, lifted onto that sheet so it computes
   what the cell computes: references keep their sheet (quoted where Excel needs it,
   as for `'2024'`), operators keep Excel's precedence (`A&B="x"` is `(A&B)="x"`), and
   under `--as-of` `TODAY()` and `NOW()` read the as-of date, as the cells do.
6. For each policy: reset, set the inputs, recalculate, read outputs and probes.
7. Walk the graph from each output back to its roots and assign a status.

The extraction database is never written by `calc`. The run clears its own known output
files from `-o` at the start (`results.csv`, `rows.csv`, `paths.csv`, `trust_report.json`,
`run.json`), so a failed run cannot leave stale ones behind. Nothing else in the directory
is touched. Before clearing anything, the run refuses (exit code 1) an `-o` that is a file
rather than a directory, and an input file that is one of those output files (the same
name in `-o`, or the same file through a link): clearing it would delete your input.

The probe cells go on a hidden sheet named `_marinade_probes`. A workbook that already
has a sheet of that name (in any case) is refused when the run needs probes; rename the
sheet in a copy of the workbook.

## The files out

All in the `-o` directory, UTF-8, `\n` line endings, no timestamps.

| File | Contents |
|---|---|
| `results.csv` | `policy_id`, `output` (`Sheet!A1`), `value`, `status`, `reasons`. One row per policy and output cell. |
| `rows.csv` | With `--variables`: `policy`, `variable`, `period`, `value`, `status`, `reasons`. |
| `paths.csv` | `policy_id`, `cell`, `family`, `kind`, `ordinal`, `outcome`, `exercised`. The branch or lookup edge each policy took, in the cells that fed its outputs: through the cells its dynamic references landed on for that policy, not the cell an `OFFSET` starts from or where it landed with the stored inputs; `ordinal` tells apart several probes of one kind in one cell; `exercised` is `true` when the trust run took it too. |
| `trust_report.json` | `formula_cells`, `checked`, `reproduced`, `share`, `reads_refused`, `failures`, `failure_roots` (the failures where a chain starts, each with `cell`, `kind`, `detail` and `inherited_by`, the number of failing cells downstream of it; most first), `refused_patterns`, `settings` (with `settings.refused`), `held_external_links`, `locale_formula_text` (each `cell` and `detail`), `check_against` (`input_sets`, and `mismatches` with `input_set`, `cell`, `detail`, `stored`, `computed`, `relative_difference`), `probes_unplaced` (probes that could not be placed, for any reason) and `probes_over_cap` (those left out only because `--probe-cap` was reached). |
| `run.json` | `ironcalc_version`, `marinade_version`, `workbook_sha256`, `tolerance`, `as_of`, `probe_cap`, `probes_unplaced`, per variable its range, `period_start` and the cell period 0 falls on, per map field (`inputs`, one entry per cell of a range field, such as `prem[1]`, with its `vector` and `period`) the cell it sets (`target`) and whether a requested output reads it (`read_by_requested_outputs`: `true`, `false`, or `"unknown"` when only a read that cannot be placed, as above, may reach it), per range field (`vectors`) its `range`, `period_start`, number of `periods`, `cells` and `blank` opt-in, and `warnings` (also printed on stderr), such as a map field no formula provably reads. |

`marinade values` writes `rows.csv` and `run.json` (variables only). Its rows carry status
`stored`, and the policy is `stored`, or the stored value of the id field (`id_field`,
default `id`) when `--map` maps it, written as `policies.csv` would hold it (`555`,
`TRUE`), so its rows join `calc`'s rows for the same input set.

In `reasons`, each entry reads `kind@root:detail`, joined by `; `, in a stable order. The
root is the cell the problem starts at; it can be upstream of the output. A cell that
fails only because a cell it reads fails is not a root: an error in one cell that flows
through thousands of others is reported at the one cell.

## Statuses

Every output gets a value. A value can carry several reasons; its status is the most
serious.

| Status | Meaning |
|---|---|
| `refused` | The output depends, through the graph, on a cell that failed the trust run or matches a refused pattern, or a `--check-against` input set on the same path did not reproduce it. The value is returned for inspection but must not be used. The reason names the root cell. |
| `uncertain` | The value rests on something implementation-dependent: a rounding function whose input sits within about 1e-12 relative of the point where the result flips, or a comparison or sorted lookup whose two sides are that close (but not equal). A rounding or comparison probe that could not be placed also lands here (`not_checked_value`), and so does a `FORMULATEXT` that Excel shows in its own language (`locale_formula_text`). |
| `unverified_path` | The policy took a branch or lookup position the trust run never exercised, so those formulas were never checked against Excel. A branch or lookup probe that could not be placed also lands here (`not_checked_path`). |
| `ok` | None of the above. |
| `stored` | `marinade values` only: the workbook's own stored value. |

Details worth knowing:

- Exact whole-number inputs to `INT`, `TRUNC`, `ROUNDUP`, `ROUNDDOWN`, `CEILING` and
  `FLOOR` are not uncertain (nothing can flip). Exact halves into `ROUND` and `MROUND`
  are.
- A comparison whose two sides are exactly equal is decided, not near: `IF(t=0, ...)`
  with `t` exactly `0` stays `ok`. Only sides that differ by more than nothing and at
  most about 1e-12 relative are `near_comparison`. The same holds for an approximate
  lookup whose value equals its matched key.
- Branches are `IF`, `IFS`, `SWITCH`, `CHOOSE`, `IFERROR` and `IFNA`, and an `XLOOKUP`
  with an `if_not_found` argument (outcomes `found` and `not_found`; the argument counts
  only when nothing was found). A branch counts as exercised if any cell in the same
  canonical formula family took it in the trust run. Lookups (`VLOOKUP`, `HLOOKUP`,
  `MATCH`, `LOOKUP`, `XLOOKUP` and `XMATCH`, in every match and search mode calc accepts)
  count per family too, but the table's first row, last row and "beyond the end" must
  each have been hit. For `XLOOKUP` and `XMATCH` first and last are positions in the
  lookup array, whichever way the search runs.
- Only evidence that was checked counts. A cell that failed the trust run, or is a
  refused pattern, exercises nothing for its family. A branch or lookup inside an arm
  the formula did not evaluate (the `FALSE` arm of an `IF` that went `TRUE`) is not
  exercised by the trust run and is not a path a policy took. A `--check-against` input
  set exercises only the branches and lookups upstream of the outputs it was compared on,
  following its own dynamic references: the cells an `OFFSET` or `INDIRECT` landed on
  for that set count, the cell an `OFFSET` starts from and the cell it lands on with the
  stored inputs do not (unless the set landed there).
- Because probes are placed only upstream of the requested outputs, asking for fewer
  outputs can make a status more conservative: a family member that is not upstream of
  any requested output is not probed, so it cannot vouch for the branches it took. This
  holds while every probe fits under `--probe-cap`; past it, more outputs means more
  probes competing for the cap, and a status can become more conservative with more
  outputs too.
- Inside an array formula (legacy or dynamic), a probe is placed only when every part
  it reads is provably one value that computes the same there as in a plain formula:
  constants, one-cell references and names, operators, and a fixed list of functions
  over those (arithmetic and rounding, `IF`, `IFERROR`, `CHOOSE`, `AND`, `OR`, the `IS`
  functions, text functions, the date functions, `SUM`/`AVERAGE`/`MIN`/`MAX`/`COUNT`
  and `COUNTIF`/`SUMIF`/`AVERAGEIF` over plain ranges, and `VLOOKUP`/`HLOOKUP`/`MATCH`
  with a plain table; `ARRAY_SCALAR_FUNCTIONS`, each pinned by a test that the engine
  gives the same value in a plain cell and an array cell). So `{=IF(B1>5,B1*2,B1*3)}`
  and the condition of `{=IF(B1>5,C1:C3*2,C1:C3)}` are probed like plain formulas. An
  element-wise part stays unplaced: `C1:C3>=x`, `SUM(D1:D3*x)`, a range joined as
  text, `INDEX`, `OFFSET` with a size, date text in a date function. An array formula
  whose trust-run value is not Excel's exactly (a `-0` for `0`, an engine error where
  Excel holds text spelled like it) keeps every probe unplaced, as before, and its
  readings are no evidence.
- A probe that cannot be placed (cap hit, or inside `LET`/`LAMBDA`/an always-array
  function such as `SUMPRODUCT`, or an element-wise part of an array formula) never
  yields `ok`: a branch or lookup probe gives `unverified_path`, a rounding or
  comparison probe `uncertain`, and a dynamic-reference or number-to-text probe
  `refused`. The exception is a cell calc proves is the same for every policy: every
  formula upstream of it uses only plain cell, range, whole-column or whole-row
  references and pure functions (no names, `OFFSET`, `INDIRECT`, `CELL`, `TODAY`,
  `RAND`, `LET`, `LAMBDA`, `SUMIF`, `LOOKUP` or dynamic arrays), no range it reads
  holds a mapped input or the selector, and none meets cells a dynamic array may spill
  into. Its branches and comparisons always go the way they went in Excel, and the
  trust run compares its value with the value Excel stored, so an array formula over
  constants such as `{=SUM(IF(LEFT(B1:D1,4)="2023",B2:D2))}` is `ok` when the engine
  reproduces it.
- `OFFSET` and `INDIRECT` are followed to where they point for each input set; if that
  cannot be read, the outputs behind it are refused (`dynamic reference not checked`).
  So is a range whose end is a call, such as `SUM(C5:OFFSET(C5,Term-1,0))` or
  `B1:INDIRECT(...)`: it covers the smallest rectangle holding both ends, read per input
  set; one whose ends lie on two sheets is refused (Excel gives `#VALUE!` there).
  IronCalc 0.9.1 answers `#VALUE!` for a range ending in `INDEX` (`A1:INDEX(...)`) and
  `#ERROR!` for one whose start names its sheet (`Proj!C5:OFFSET(...)`), so the trust
  run refuses those. The cells that decide where a reference points (`OFFSET`'s
  rows, columns, height and width, the cells `INDIRECT`'s text is built from) are
  precedents of the cell, so a failure or an untried branch there reaches it.
  An `OFFSET` whose base is a sheet's own (sheet-scoped) name is always refused this
  way, and a branch, lookup, rounding or comparison on such a name is never `ok`: the
  probe sheet cannot read the name as the formula's sheet does. Such an `OFFSET` brings
  no sheet into the landing region below, and a name with a relative reference counts
  as no fixed cells among the cells that decide where a reference points.
- The cells a dynamic reference lands on are checked like cells upstream of an output.
  Every formula cell on the sheet an `OFFSET` starts from (or a built range lies on),
  or that an `INDIRECT` text names literally (`"Rates!B"&row`), is probed, with
  everything upstream of it, so the trust run and `--check-against` input sets exercise
  their branches and lookups and a policy landing on an untried arm is
  `unverified_path`. These probes count toward `--probe-cap` after those of the
  requested outputs. An `INDIRECT` whose text names no sheet (`"A"&row`, or a sheet
  name read from a cell) can land anywhere, so its landing cells are not probed: each
  formula cell it lands on that no probe covers, and each such cell upstream of it,
  gives `not_checked_path` (`reached through a dynamic reference, not probed`), plus
  what its own probes give when they cannot be placed (`not_checked_value` for a
  rounding or comparison, `refused` for a dynamic reference or number-to-text). A
  landing on a constant needs no check.
  An `INDIRECT` text that addresses a cell off the grid (row 0, below row 1,048,576 or
  right of column `XFD`) counts as unread: Excel gives `#REF!` there, while IronCalc
  0.9.1 reads `Rates!B0` as 0.
- An error code Excel does not have (IronCalc's `#N/IMPL!`, `#ERROR!`, `#CIRC!` and the
  like) in an output or in a probe is an `engine_error` for that policy, so the output is
  `refused`, even when an `IFERROR` around it would have turned it into a plausible
  value. Excel's own error codes (`#N/A`, `#DIV/0!`, `#VALUE!` and the rest) are values
  like any other, with one exception: a `#NAME?` in an output for a policy, where the
  trust run had none in that cell, is an `engine_error`. Excel's `#NAME?` comes from
  the formula's text, not its inputs, so one only a new policy reaches is a function
  the engine lacks on an arm the trust run never took.
- Every cell of an array formula's range is a formula cell, whether a legacy
  (Ctrl+Shift+Enter) array or a dynamic array that spills. Excel stores the formula on
  the range's top-left cell only; calc reads the other cells as computed by it. Each is
  compared in the trust run (and counted in `formula_cells`), and each carries the
  formula's status: a refusal, failure or probe that could not be placed (any probe
  over an element-wise part of the formula) reaches it and every cell reading it. When a policy makes a
  dynamic array spill past the range the workbook stored (`SEQUENCE(n)` with a larger
  `n`), the cells it spills into carry the formula's status too.
- A passing trust run proves only the paths the stored inputs take. That is what
  `unverified_path` and `--check-against` are for.

### Reason kinds

`silently_wrong` (engine value differs from Excel's, no error), `engine_error`,
`macro_function`, `unsupported_function`, `no_stored_value`, `refused_pattern`,
`check_against_mismatch`, `input_outside_allowed_values` and `input_date_unsupported`
give `refused`.
`near_rounding_flip`, `near_comparison`, `not_checked_value` and `locale_formula_text`
give `uncertain`.
`unexercised_branch`, `unexercised_lookup_edge`, `not_checked_path` and
`input_not_read` give `unverified_path`. `external_link_held` is informational and leaves the status `ok`.

A `#NAME?` from the engine is `macro_function` when the cell, or any cell upstream of it,
calls a VBA function (the engine cannot run VBA); the root is that UDF cell, the smallest
one if several feed it. It is `unsupported_function` only when no UDF is involved: the
engine does not know a function the cell uses.

## What `ok` means, and what it does not

`ok` means every formula and every path behind the value was checked against values Excel
stored: on the stored inputs, or on a `--check-against` input set that took the same
branches and lookup edges. It does not guarantee that a new input set's value is within
`--tolerance` of what Excel would compute for it. Floating-point differences between the
engine and Excel are tiny, but cancellation can amplify them: a net figure that is a small
difference of large present values can move by more than 1e-9 relative even when every
formula reproduced. On lifelib BasicTerm_SE one model point's net cash-flow present value
came out at 1.003e-9 relative to Excel's, against the default tolerance of 1e-9. Choose
`--tolerance` for the outputs you compare, and treat agreement with Excel beyond it as
likely, not proven.

## Memory and output size

`results.csv`, `paths.csv` and `rows.csv` are written one policy at a time, flushed as each
policy finishes, so memory does not grow with the number of policies. Nor does it grow
with the number of `--check-against` input sets: each matching set's branch and lookup
outcomes are folded into the exercised set as it finishes and its readings dropped; a
mismatching set keeps only its path to the output it missed. Peak memory is set by the
workbook (the formula graph, the engine's copy of the workbook and the probe plan) and by
the output cells you request: a range is expanded cell by cell, so `Calc!B1:B1048576`
costs memory for a million cells. A whole column (`Calc!B:B`) expands only over the rows
the sheet uses.

The files on disk do grow with the policies. `paths.csv` has one row per policy per
branch or lookup probe it reached, which for an actuarial projection can be over a
thousand rows per policy: about 1.2 million rows and 126 MB for 1,000 lifelib
BasicTerm_S policies. An `OFFSET` that sums over a projection adds more, since every row
it covers fed the output. Leave room in `-o` for it.

### `--probe-cap`

`--probe-cap` (default 50,000) bounds the probe cells a run places. A probe left out
because the cap was reached never yields `ok` (see [Statuses](#statuses)), so a run
that hits the cap is more conservative, not wrong. When it happens, `probes_over_cap`
in `trust_report.json` counts the probes left out, and `marinade calc` prints one line
on stderr with the cap that would place them all:

```
warning: 73006 probes did not fit under --probe-cap 50000, so the values behind them
are not ok; rerun with --probe-cap 123006 to place them all
```

`OFFSET` projections use the cap fastest. Every formula cell on the sheet an `OFFSET`
starts from is probed, with everything upstream of it, so a projection of 3,000 rows by
40 columns needs well over 50,000 probes. Those landing-region probes are planned after
the probes of the requested outputs' own cells, in sheet, row and column order, so the
end of the projection is the first to go past the cap: policies landing late in the
term come back `uncertain` or `unverified_path` with `not checked` reasons. Raise the
cap to the number the warning gives; a larger cap costs memory and run time roughly in
proportion, and `paths.csv` grows with the probes each policy reaches.

A run that stops part-way (a bad value in `policies.csv`, for instance) deletes
`results.csv`, `paths.csv` and `rows.csv`, so partial results never look complete.

## Refused patterns

Some formulas reproduce Excel on the stored inputs only by luck and silently disagree on
the next. They are refused even when the trust run reproduces them. The `detail` is:

| Detail | What triggers it |
|---|---|
| `approximate lookup on unsorted column` | `VLOOKUP`/`HLOOKUP`/`MATCH`/`LOOKUP` in approximate mode over keys that are not sorted, or that are text outside plain a-z, 0-9 and space (Excel's collation differs from a plain sort). Also `XLOOKUP`/`XMATCH` with a binary-search mode, or a search mode the scan cannot read. |
| `approximate lookup on mixed text and numbers` | The key column mixes types. |
| `approximate lookup on a non-range table` | The table is not a plain reference. |
| `approximate lookup on whole column` | The table is a whole column or row, or a name over one. IronCalc counts empty cells; Excel skips them. |
| `implicit intersection on multi-cell name` | A single-cell use of a defined name that covers several cells (a name over a whole column or row always does). |
| `implicit intersection on multi-cell range` | A multi-cell range used outside a function argument. Also, in a cell that is not an array formula, an array that Excel computes element by element but IronCalc reads as the one cell in line with the formula. That covers a range given to a one-value function inside `SUMPRODUCT`, `MMULT` and similar, as in `SUMPRODUCT(SQRT(A1:A3)*B1:B3)`, also behind a sign or a percent (`ABS(-A1:A3)`, `SQRT(A1:A3%)`). It covers a reference or array from `INDEX(r,0,c)`, `CHOOSE` or `TRANSPOSE` inside such a function, and a range in an argument Excel computes per element, such as a `SUMIFS`, `COUNTIF` or lookup criterion, the `k` of `LARGE` or the row of `INDEX`. The engine agrees with Excel only while those cells hold equal values. Fine: ranges given directly to `SUMPRODUCT`; the range arguments of functions that take one (`SUM`, `LARGE`, `INDEX`, the lookups, `ROW`, `CHOOSE`...); a `SUMIF` criterion; and arithmetic over a range (`SQRT(A1:A3*1)`). The same check applies to a defined name over several cells, and to a table column (`T[x]`; one row, `T[@x]`, is a single cell), which the engine reads like a range. |
| `name holds a formula` | A formula reads a defined name whose definition is a formula or a constant rather than cells (the detail text says "formula" for both). IronCalc 0.9.1 rejects such names. |
| `name with a relative reference: <Name>` | A formula reads a defined name whose reference is relative (no `$` on its row or column). Excel reads it relative to the cell using it; IronCalc 0.9.1 reads the stored reference as it is. Also put on a mapped input whose dropdown list is such a name, which refuses everything that input feeds. |
| `RAND`, `RANDBETWEEN`, `RANDARRAY` | Always. |
| `TODAY`, `NOW` | Unless `--as-of YYYY-MM-DD` is given; then they are replaced by that date. |
| `circular reference` | Always (iterative calculation is noted in the report, not honoured). |
| `data table` | What-If data tables are removed before loading and their cells refused. |
| `unparseable formula` | The formula could not be parsed. Error literals typed into a formula, such as `#N/A`, are a known source of these. |
| `external reference not held` | The formula reads an external reference the engine copy cannot hold: a range, one with no cached value (IronCalc returns `#ERROR!` or `#REF!` for those), or a defined name that points into another workbook. |
| `approximate lookup on input-dependent keys` | An approximate lookup whose key cells change with a mapped input (an input cell, or a formula that depends on one). The keys may be sorted for the stored inputs and not for the next policy. |
| `function IronCalc does not implement: NAME` | The formula calls a function the installed IronCalc cannot compute. calc asks the engine about every function the workbook calls, so this covers Excel functions IronCalc 0.9.1 does not have (`AGGREGATE`, `BAHTTEXT`, `CALL`, the `CUBE…` functions, `DBCS`, `DETECTLANGUAGE`, `EUROCONVERT`, `FIELDVALUE`, `FILTERXML`, `GETPIVOTDATA`, `GROUPBY`, `IMAGE`, `JIS`, `PHONETIC`, `PIVOTBY`, `REGISTER.ID`, `RTD`, `SQL.REQUEST`, `STOCKHISTORY`, `TRANSLATE`, `WEBSERVICE`), ones it knows but has not implemented (the `FORECAST.ETS` family), functions newer than the engine, and VBA and add-in functions (also when Excel lacks them too). The engine answers `#NAME?` or `#N/IMPL!`, error values an `IFERROR`, `ISERROR` or `ISNUMBER` around the call would turn into a plausible value. LET and LAMBDA parameters called like functions are not affected; a LAMBDA held in a defined name gets every check in this table through its body, for every cell that calls it. Calls the engine computes only for some arguments are refused by shape: `SHEETS with a reference` for `SHEETS(ref)`; `RANK over a single cell` or `RANK over a computed reference` (also `RANK.EQ`, `RANK.AVG`) unless the list is written as a range; `NAME over a range` for `DATEDIF`, `DATEVALUE`, `FORMULATEXT`, `N` and `UNICODE` given a range, a LET or LAMBDA parameter, or an expression over one (a range inside a function that returns one value does not count: `SUM`, `COUNT` and the like, `INDEX` with literal non-zero row and column, or a lookup of one value). Excel computes these cell by cell in an array formula or `SUMPRODUCT`; the engine answers one `#N/IMPL!`. `NAME over an array` for a function given an array it must compute element by element, inside `SUMPRODUCT` or anywhere in an array formula, unless IronCalc is known to do so as Excel does (`IF`, `IFERROR`, `INT`, `ABS`, `SQRT`, `LN`, `EXP`, `YEAR`, `MONTH`, `DAY`, `DATE`, `LEN`, `LEFT`, `RIGHT`, `MID`, `TEXT`, `FIND`, `SUBSTITUTE` and others, listed in `ARRAY_SAFE`). Given an array, `ROUND`, `MOD`, `TRUNC`, `VALUE`, `EOMONTH` and the like answer `#VALUE!` or `#N/IMPL!`, and `ISNUMBER` answers FALSE. |

Some refusals are per policy, read from the probes:

| Detail | What triggers it |
|---|---|
| `lookup value type differs from keys` | An approximate lookup matches a key of a different type than its lookup value (text against numbers). Excel finds nothing there (`#N/A`); IronCalc 0.9.1 returns a row. |
| `number-to-text at a decimal tie` | `TEXT`, `FIXED` or `DOLLAR` rounds a number that sits within about 1e-12 of a tie at the format's decimals: `TEXT(1234.5,"#,##0")`, `TEXT(0.0125,"0.0%")`, `FIXED(1.005,2)`. Excel rounds the tie away from zero on the 15-digit value (`1,235`); IronCalc 0.9.1 rounds the binary value and can land on the other side (`1,234`). At an exact binary tie `FIXED` and `DOLLAR` happen to agree with Excel; they are refused all the same. |
| `number-to-text of a negative value that rounds to zero or one unit` | `TEXT` with a one-section format shows a negative number that rounds to zero or to one unit of its last place: `TEXT(-0.01,"0%")`, `TEXT(-1,"0")`, `TEXT(-0.4,"0")`. Excel keeps the minus sign (`-1%`, `-1`, `-0`); IronCalc 0.9.1 drops it. A format with a negative section (`0;(0)`), `FIXED` and `DOLLAR` are not affected. |
| `number-to-text where Excel's 15-digit text differs` | A number becomes text through `&`, `CONCAT`, `CONCATENATE`, `TEXTJOIN` or a text function (`LEN`, `LEFT`, `MID`, `SUBSTITUTE`, `EXACT`, `FIND`, `VALUETOTEXT`, the `REGEX` functions, `TEXTSPLIT` and the like), and its text needs more than 15 significant digits (`7/12`, `0.1+0.2`) or the number lies outside 0.0001 to 1e15, where Excel may write scientific notation. Excel writes at most 15 significant digits; IronCalc up to 17. Also `TEXT`, `FIXED` or `DOLLAR` showing more than 15 digits. |
| `criterion built with & from a non-integer number` | A `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`, `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS` or `MINIFS` criterion such as `"<="&x` where `x` is not a whole number. Excel compares against the 15-digit text it wrote. |

Integers, and decimals with up to 15 significant digits that sit on no tie, stay `ok`.
`TEXT` with a date or time format needs no check, and a format's third section (shown
only for an exact zero) does not decide the rounding. A range joined by `TEXTJOIN`,
`CONCAT` or `CONCATENATE` is read cell by cell: constants that are text, booleans,
blanks or numbers Excel writes as the engine does need nothing; formula cells (every
cell of an array formula's range among them, and the empty cells below or right of a
dynamic array that its spill can grow into), mapped inputs and other numbers are read
per policy. Each such cell is probed once, however
many joins read it, and these probes are planned after every other probe, so they
never take `--probe-cap` room from a branch or lookup check; a join whose cells did not
fit under the cap is refused as `number-to-text not checked` for its own cell and what
depends on it, nothing else. A function result joined as text (`XLOOKUP`, `INDEX`,
`IF`) is read like a number when it is one value; when it is an array, or the join
names a range with more than 1,000 cells to read, or a sheet's own name or a name with
a relative reference, the join is refused as
`number-to-text not checked` for the policies that evaluate it, not for those whose
branch skips it.

A conversion calc cannot check at all is refused for every policy as `number-to-text
not checked`, whatever the policy, unless calc proves its cell the same for every
policy (see above; then the trust run's comparison with Excel's value is the check): a `TEXT` format that is not literal text, or that
calc cannot read (`General`, `@`, scientific, fractions, conditions, first two sections
that round differently); a range given to a text function such as `LEN`; or a
conversion of a range or of an element-wise part inside an array formula, one inside
`LET`/`LAMBDA`, or beyond `--probe-cap`.

## Fixed points

| Case | Behaviour |
|---|---|
| External link with a cached single value | Replaced by the cached value. Outputs stay `ok`, with the reason `external_link_held`. |
| External link that cannot be held | Refused, see above. |
| 1904 date system | Whole workbook refused. |
| Precision as displayed | Whole workbook refused. |
| Strict Open XML (`.xlsx` saved as "Strict Open XML Spreadsheet") | Whole workbook refused (`strict OOXML`). |
| Iterative calculation | Circular cells refused as usual; the report records the setting. |
| Manual calculation mode | Recorded, not refused; stale stored values show as mismatches. |
| Negative zero | IronCalc 0.9.1 can give `-0.0` (`=-A1` with `A1` = 0) where Excel never shows a negative zero. Numbers compare equal either way, and `results.csv`, `rows.csv` and the `computed` values in `trust_report.json` write it as `0.0`; a reason's detail still shows the engine's `-0.0`. Inside the engine it stays negative, so text built from it (`=X&""` gives `"-0"` where Excel gives `"0"`) and `ATAN2(-1,X)` (−π where Excel gives π) can differ from Excel: the trust run and the number-to-text check catch these on the stored inputs. |
| `FORMULATEXT` stored by a non-English Excel | Excel's `FORMULATEXT` gives the formula in Excel's display language (a Dutch Excel stores `=SOM(B1:B3)`, `=ALS(B1>0;1;2)`), and wraps a legacy array formula in braces (`{=SUM(B1:B3*2)}`); the file holds the en-US formula, which is what the engine gives. A cell whose whole formula is `FORMULATEXT` of one cell, whose engine text is that cell's formula as the file stores it (compared without the `=`, spacing or case) and whose stored text differs, is not a trust failure: it gets `locale_formula_text`, status `uncertain`, listed in `trust_report.json` under `locale_formula_text` and left out of `checked`. Its readers carry the reason and are compared with Excel's stored values as usual, so a `LEN` that differs (`=ALS(B1>0;1;2)` is 14 long, `=IF(B1>0,1,2)` 13) still fails. Its value is never branch or lookup evidence. Any other mismatch stays a failure. |
| `TODAY`, `NOW` | Refused unless `--as-of`. |
| Date text such as `December 2023`, `1-Dec-2023` or `31-12-2023` read by a date function (`YEAR`, `MONTH`, `DAY`, `EDATE`, `EOMONTH`, `DATEDIF`, `YEARFRAC`, `DAYS`, `NETWORKDAYS`, `WORKDAY` and the like) | IronCalc reads only ISO and US month-day-year text. When the argument is a cell whose text can mean only one date (a month name in English or Dutch with a four-digit year, or numbers with a four-digit year and a day over 12), the engine copy and the probes read it as that date. The cell is a constant that is not an input, or a formula calc proves is the same for every policy (as above for unplaced probes): a label built as `=C2&" "&C3` from a month name and a year qualifies. The call is converted in plain and array formulas, and in copied-down (shared) formulas when the reference is absolute on both column and row (`Labels!$C$4`); the trust run checks each such cell against Excel's value, and branches are probed as usual. The call is converted only when every function around it passes an error on (arithmetic, comparisons, `IF`, `CHOOSE`, `AND`, `OR`, `SUM`, `MAX`, `MIN`, `ROUND`, `INT`, `DATE`, `TEXT`, the date functions and a few more): a locale that does not read the text gives `#VALUE!`, which then shows in the stored value. Under `IFERROR`, `ISNUMBER`, a `COUNTIF` criterion or any other function it is left alone. Anything else that reads date text (arithmetic such as `A1+1`, `01-02-2023`, `Dec-23`, an input cell) is refused as before, and the reason names the date text: enter it as a date, or as `yyyy-mm-dd` text. |

Known IronCalc 0.9.1 gaps, each with a synthetic reproduction and the way `calc` handles
it, are listed in `ref/calc/upstream/` in the repository.

## Exit codes

| Code | Meaning |
|---|---|
| 0 | Success. |
| 1 | Error: bad input file, unknown sheet or name, a target that covers no cells, mapping onto a formula, IR from another workbook or from an extractor older than 0.8.1, an input that is one of the output files, an `-o` that is a file, a sheet named `_marinade_probes`, or the engine crashing on a formula (an IronCalc panic, such as on `XNPV(1,1)`; the error names the workbook and the policy or input set, not the cell). |
| 5 | The `[calc]` extra is not installed. |
| 6 | The workbook is refused outright (1904 dates, precision as displayed, Strict Open XML). `trust_report.json` and `run.json` are still written. |

## Example

```bash
marinade calc model.xlsx --policies policies.csv --map map.json \
    --outputs 'Summary!B4' --variables vars.json \
    --check-against check.json --as-of 2026-01-01 -o out/

marinade values model.xlsx --variables vars.json --map map.json -o stored/
```

Read `trust_report.json` first (`share`, `failure_roots`, `failures`), then filter `results.csv` or
`rows.csv` on `status`. Only `ok` rows can be used as they stand.

See the [CLI reference](../reference/cli.md) for every option.
