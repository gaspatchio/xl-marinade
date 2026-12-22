# Changelog

All notable changes to this project are documented here. The format is based on
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres
to [Semantic Versioning](https://semver.org/spec/v2.0.0.html). The SQLite output
schema is a versioned public contract.

## [Unreleased]

## [0.9.1] - 2026-12-22

Five changes to the experimental `marinade calc`. It flags a mapped field that no
formula provably reads, which could pass as `ok` (#99); puts a failure on the
refused cell that causes it (#98); no longer fails a `FORMULATEXT` stored by a
non-English Excel (#101); probes the one-value parts of array formulas (#102); and
writes the engine's negative zero as `0.0` (#100). The SQLite schema is unchanged at
3.0. `trust_report.json` gains `reads_refused` and `locale_formula_text`, and its
`share` leaves out cells that fail only because they read a refused cell.

### Changed
- **`marinade calc` probes the one-value parts of an array formula (#102).** Every
  probe inside an array formula (legacy or dynamic) went to `probes_unplaced`, and
  `--probe-cap` could not help, so a one-cell array formula that reads an input, such
  as `{=IF(B1>5,B1*2,B1*3)}`, was never `ok`. A probe is now placed when every part it
  reads is provably one value that computes the same in an array formula as in a plain
  one: constants, one-cell references and names, operators and a fixed list of
  functions (`ARRAY_SCALAR_FUNCTIONS`, with plain ranges only where the function reads
  them whole, as in `SUM(C1:C3)` or `MATCH(x,C1:C3,0)`). A test pins, for every
  function on the list, that the engine gives the same value in a plain cell, a legacy
  array cell and a dynamic array cell. Element-wise parts (`C1:C3>=x`,
  `SUM(D1:D3*x)`, a range joined as text) stay unplaced, so
  `{=SUM(IF(LEFT(C1:C3&"",1)="1",D1:D3))*B1}` is still refused. An array formula whose
  trust-run value is not Excel's exactly keeps every probe unplaced, as before.

### Fixed
- **`marinade calc` no longer fails a `FORMULATEXT` stored by a non-English Excel
  (#101).** Excel's `FORMULATEXT` gives the formula in its display language (a
  Dutch Excel stores `=SOM(B1:B3)`, `=ALS(B1>0;1;2)`) and wraps a legacy array
  formula in braces, while the file and the engine hold the en-US formula. The trust
  run counted these as `silently_wrong` and refused them and everything downstream.
  A cell whose whole formula is `FORMULATEXT` of one cell, whose engine text is that
  cell's formula as the file stores it and whose stored text differs, now gets the
  reason `locale_formula_text`, status `uncertain`: it is not a failure, a failure
  root or a refusal, `trust_report.json` lists it under `locale_formula_text`, and it
  is never branch or lookup evidence. Its readers carry the reason and are checked
  against Excel's stored values as usual. Any other mismatch stays a failure.
- **`marinade calc` no longer lets one `INDIRECT` or `OFFSET` silently accept a
  mis-mapped field (#99).** A read calc cannot place (an `INDIRECT` whose sheet comes
  from a cell, an `OFFSET` on a sheet, a formula it cannot parse, a name holding
  `OFFSET`) makes every cell it may reach `"unknown"`, so a range field mapped onto a
  row nothing reads was accepted and every policy got the stored inputs' answer as
  `ok`, with no warning. Now each `"unknown"` cell gets `unknown_via` naming the
  read. A field none of whose cells any formula provably reads is checked at run
  level: where every such read is an `OFFSET`/`INDIRECT` whose landing calc reads
  per policy and no policy in the run reaches the field (directly or through a
  formula that reads it), it gets a warning on stderr and in `run.json` `warnings`,
  and every output of every policy gets `input_not_read`, status
  `unverified_path`. If any policy reaches it, nothing is said, so an honest
  `OFFSET` schedule with short- and long-term policies stays `ok`. Where the
  landing cannot be read, calc only warns. No new refusal. The "may be
  shifted" error for a range field also names the row above or below (the column to
  the left or right) when a formula reads it.
- **`marinade calc` writes the engine's negative zero as `0.0` (#100).** IronCalc
  0.9.1 gives `-0.0` for `=-A1` with `A1` = 0, which `results.csv` and `rows.csv`
  wrote as `-0.0` and `trust_report.json`'s check mismatches as `"computed": -0.0`;
  Excel never shows a negative zero, so a diff against Excel showed a difference.
  These now write `0.0`. Numbers already compared equal either way. The value inside
  the engine is unchanged, so text built from it (`"-0"`) and `ATAN2` over it can
  still differ from Excel. The trust run catches that only where the stored inputs
  show it (#107); the calc guide says so.
- **`marinade calc` puts a cell that reads a refused cell on that cell (#98).** A
  cell that read a What-If data table, `TODAY()` without `--as-of` or `RAND()` and
  so failed the trust run was listed as its own `silently_wrong` failure root, and
  its outputs carried a `silently_wrong` reason next to the refused cell's. Calc
  removes a data table's formula before loading and `TODAY`/`RAND` give another value
  than Excel stored, so the reader is not the cause. Its failure is now
  `refused_pattern` with a detail that names the refused cell (`reads refused
  Inp!F3 (data table); stored 6000000.0, engine 0.0`), `failure_roots` names the
  refused cell with `inherited_by`, and the reader adds no reason of its own. A
  missing stored value or `#NAME?` keeps its own reason. The reader still counts as
  failing, so its trust-run outcomes are never used as branch or lookup evidence, and
  statuses are unchanged (everything downstream of a refused cell is `refused`).
  `trust_report.json` gains `reads_refused`, the number of such cells, and `share`
  leaves them out: it is `reproduced` out of `checked` less `reads_refused`.

## [0.9.0] - 2026-12-21

The experimental `marinade calc` takes ranges as inputs and checks ranges as
outputs, so a model with per-period assumptions can be run without one field per
cell. Policy values now take the cell's number format, and date text the engine
would read as a date before 1 March 1900 is refused by name. The SQLite schema is
unchanged at 3.0; `run.json` gains `vectors` and per-cell `inputs` entries.

### Added
- **`marinade calc` takes vector inputs and checks vector outputs (#79).** A
  `map.json` field can be a range, written as in `vars.json`:
  `"prem": {"range": "Inputs!B3:B7", "period_start": 1}`, with one `policies.csv`
  column per period (`prem[1]` .. `prem[5]`). The range becomes one input per cell,
  so every cell is reset between input sets, checked against its dropdown list,
  moved for the probes and scanned for input-dependent lookups like any one-cell
  field. Setting only the first cell would leave the other periods at their stored
  values, which the trust run reproduces: a wrong number with status `ok`. So each of
  these is refused, naming the field and the cell: a 2-D range or one over several
  sheets, a missing or an extra period column, a cell holding a formula or in an
  array formula's range, a cell no formula reads (a range one row off), a cell
  another field sets, and a blank value. A field opts in to blanks with
  `"blank": "stored"` (keep the workbook's value), recorded in `run.json`, which
  also gains `vectors` and per-cell `inputs` entries. Clearing a blank cell is not
  supported yet, because the engine reads an empty date cell differently from
  Excel, so `"blank": "clear"` is refused when the map is loaded. In
  `check.json`, a range output takes a left-to-right run of as many results
  columns (`"Proj!C3:C7": "C:G"`), and so does a range field in `inputs.table`.
  An input mapped inside a merged cell, other than at its top-left cell, is now
  refused too, for one-cell fields as well: Excel holds a merge's value only there;
  for a range over merged cells the error suggests a name over the merges' top-left
  cells. Also refused: a whole column or row as a range field, a period column that
  differs from its field's name only in case, two `check.json` outputs on one results
  column, and two input-table fields on one table column or one cell. A cell of a
  range field that no formula reads says the range may be shifted.
- **`policies.csv` refuses a row that stops before the header's last named column.**
  It would leave every later column blank, even where a blank is allowed.

### Fixed
- **`marinade calc` converts a policy value by the cell's number format.** It
  decided by the value the cell held, so `200` set over a placeholder `-` stayed
  text and dropped out of `SUM` and `COUNT` with status `ok`, and `200` set into an
  empty cell formatted Text became a number. Calc now reads each input cell's
  number format from the workbook: a cell formatted Text keeps the value as text,
  and any other cell reads a plain number, an ISO date or `TRUE`/`FALSE` as that
  value, and anything else as text. A number cell no longer refuses other text; it
  keeps it as text. Inputs are the cell's *value*, not typing: a cell formatted as a
  percentage takes `0.05` for 5% (write `0.05`, not `5`), and numbers keep Python
  float precision (no 15-digit truncation).
- **`marinade calc` refuses a date before 1 March 1900 set into a cell a date function
  reads.** On serial 0 the engine gives `#NUM!` for `DATEDIF` and `EDATE` where
  Excel computes, and serials 1 to 60 are a day off the
  calendar in Excel's 1900 date system; such a value came back with status `ok`. A
  policy that sets a number below 61 into a cell a formula passes directly as a date
  argument is now refused, for the outputs that formula feeds, with
  `input_date_unsupported` naming the cell and the value. A date that reaches a date
  function through another formula is not checked. An ISO date before 1900-03-01
  set into a cell formatted Text is refused by name too, as in any other cell: a
  date function reads that text as a date in the same leap-year region. And any
  value calc sets as text (in a Text cell, or a General cell value that stays text)
  that is not a plain number is refused by name when the engine reads it as a date
  before 1 March 1900: calc asks the engine, evaluating `=DATEVALUE(A1)` and `=A1+0`
  with the text in a scratch cell, rather than matching date shapes. It refuses the
  value when `DATEVALUE` gives a number below 61, or when the text is not
  number-like and `A1+0` gives a whole number below 61. Number-like text (a number
  once currency symbols, `%`, thousands commas, white space and one sign or
  surrounding parentheses are removed, such as `-$1,000.00` or `5%`) never goes
  through the `A1+0` check, and `12:00` (0.5) is kept. Before, text the engine read
  as an early date gave wrong numbers with status `ok` (`+1/15/1900`: DATEDIF 44984
  where Excel gives 44985; `Dec-31-1899`: DATEDIF 44999 where Excel gives
  `#VALUE!`). Other text is left as it was. Known gap: text Excel reads as a date
  but the engine does not (`Jan 1900`) is not refused and stays text. A midnight
  time held as text (`0:00`, `12:00 AM`) reads as serial 0 and is refused with a
  message that says so.

## [0.8.5] - 2026-12-20

Two fixes to the experimental `marinade calc`, so date labels built by formulas and
read by array formulas compute instead of being refused. The output schema is
unchanged at 3.0.

### Fixed
- **`marinade calc` reads date text in array formulas, in copied-down formulas, and
  when a formula builds it.** 0.8.4 read date text such as `December 2023` only from a
  typed cell into a plain formula. A period label is often built from a month name and
  a year (`=C2&" "&C3`) and read by an array formula such as
  `{=SUM(IF(YEAR(Labels!$C$4)=years,amounts))}` copied across a sheet, so those cells
  still gave `#VALUE!`. The text is now read when a formula builds it, as long as
  calc proves that formula gives the same text for every policy; the call is converted inside array formulas, and in
  copied-down formulas when the reference is absolute. Reported by Klaas Stijnen.
- **`marinade calc` no longer refuses an array formula over constants.** calc cannot
  place a probe inside an array formula, and refused such a cell for every policy
  (`branch not checked`, `comparison not checked`, `number-to-text not checked`), and
  everything downstream of it, even when it read only constants. When calc proves the
  cell is the same for every policy (only plain references and pure functions upstream,
  no input in any range it reads, no spill reaching it), its branches go as they did in
  Excel and the trust run compares its value, so the unplaced probe now counts for
  nothing. Any other such cell is refused as before.

## [0.8.4] - 2026-12-20

Two fixes. The experimental `marinade calc` now reads date text such as
`December 2023` where a date function takes it, instead of refusing the cell, and
`marinade document` confidence scores no longer fall back to a neutral score on
bindings with many neighbours. The output schema is unchanged at 3.0.

### Fixed
- **`marinade calc` reads date text such as `December 2023` where a date function
  takes it.** Excel reads `YEAR` of a cell holding `December 2023` as 2023; IronCalc
  gives `#VALUE!`, which refused the cell and everything downstream of it. When a
  date function's argument is a constant cell whose text can mean only one date (a
  month name in English or Dutch with a four-digit year, or numbers with a
  four-digit year and a day over 12), the engine now reads it as that date, and the
  trust run checks every such cell against the value Excel stored. Only calls whose
  surrounding functions pass errors on are converted (not under `IFERROR` or a
  `COUNTIF` criterion, for example). Date text with two readings (`01-02-2023`), no
  four-digit year, in arithmetic or in an input cell is still refused, and the
  reason now names the text and says how to enter it. Reported by Klaas Stijnen.
- **`marinade document` confidence scores stay right on bindings with many
  neighbours.** The scores that compare a binding with its parents and children
  looked them all up in one statement, so a binding with more of them than SQLite's
  variable limit (32,766 by default, 999 on older builds) hit "too many SQL
  variables" and silently fell back to a neutral score. They are now looked up 900
  at a time, as the binding writer has done since 0.8.2.

## [0.8.3] - 2026-12-18

Two fixes to the experimental `marinade calc`. It no longer reports a wrong
`SUMPRODUCT` result with status `ok` when the engine reads a range as one cell,
and a map field or check entry given a range now says what to do instead. The
output schema is unchanged at 3.0.

### Fixed
- **`marinade calc` says what to do when a map field or check entry is a range.**
  The calc guide said `map.json` fields and the output and selector entries of
  `check.json` take a range; they take a single cell, and the error said only "must
  be a single cell". The guide is corrected and the error now gives the number of
  cells the range covers and says to give each cell its own entry. Reading only the
  first cell of a range would leave the others at their stored values and give a
  wrong number the trust run cannot see, so the range stays refused.
- **`marinade calc` no longer reports a wrong `SUMPRODUCT` result as `ok`.**
  Excel computes a function such as `SQRT`, `INT`, `YEAR` or `LEN` once per cell
  when it is given a range inside `SUMPRODUCT`. IronCalc reads only the cell in line
  with the formula, so `SUMPRODUCT(SQRT(A1:A3)*B1:B3)` matched Excel while `A1:A3`
  held equal values and was wrong, with status `ok`, once a policy changed one of
  them. The same happened with a sign or percent on the range (`ABS(-A1:A3)`), with
  `INDEX(r,0,c)`, `CHOOSE` or `TRANSPOSE` inside such a function, and with an array
  as a `SUMIFS`, `COUNTIF` or lookup criterion. These are now refused as `implicit
  intersection on multi-cell range` outside an array formula. A function IronCalc
  cannot compute once per element (`ROUND`, `MOD`, `VALUE`, `ISNUMBER`...) given an
  array inside `SUMPRODUCT` or an array formula is refused as `function IronCalc
  does not implement: NAME over an array`. Ranges given to `SUMPRODUCT` itself, the
  range arguments of `SUM`, `LARGE`, `INDEX`, `ROW` and the lookups, a `SUMIF`
  criterion, and arithmetic over a range (`SQRT(A1:A3*1)`) are unaffected.

## [0.8.2] - 2026-12-18

Two fixes. `marinade extract` no longer fails on workbooks with more bindings
than SQLite allows variables in one statement, and `marinade calc` reports the
cell a failure starts at instead of the cells it flows into. The output schema
is unchanged at 3.0.

### Fixed
- **`marinade extract` no longer fails with "too many SQL variables" on large
  workbooks.** A workbook with more bindings than SQLite allows variables in
  one statement (32,766 by default, 999 on older builds) failed while writing
  the bindings, after the grouping work had finished, and nothing was saved.
  The lookup now runs in chunks of 900. Output is unchanged for workbooks that
  extracted before.
- **`marinade calc` names the cell a failure starts at, not the cells it flows
  into.** When one cell failed the trust run, every cell downstream of it
  failed too, and each was reported as a root. An output's `reasons` then
  listed the first five failing cells by address, which were rarely the
  cause: one `#VALUE!` flowing into thousands of cells had to be traced by
  hand. A failing cell that reads a failing cell is now reported under the
  cell where the chain starts. `trust_report.json` gains `failure_roots`: each
  such cell with the number of failing cells downstream of it, most first.
  `failures` still lists every failing cell, and statuses are unchanged.

## [0.8.1] - 2026-11-25

Fixes found by a deliberate search for wrong results in `marinade calc` and
`marinade values`. Most of them make `calc` refuse, by name, cases it used to
answer wrongly with status `ok`. One fix is in extraction: a formula's cached
text result is now stored exactly as Excel saved it. The output schema is
unchanged at 3.0.

### Fixed
- **A formula's text result is stored exactly as Excel saved it.** The
  extractor trimmed leading and trailing whitespace (spaces, tabs, line
  breaks) from every cached `<v>` value, and stored nothing for a formula
  whose result is the empty string. So `="  "&"Total"` was stored as `Total`,
  and a projection that blanks periods beyond term with `=IF(t>Term,"",x)`
  had no stored value in those cells. Text results (`<c t="str">`) are now
  kept as cached, and `""` is stored as a value. This includes the members
  of an array or spill range, which Excel saves as text results without a
  formula. Numeric, boolean and error caches are read as before, and
  constants (shared and inline strings, resolved by index) were never
  trimmed. The output schema is unchanged at 3.0.

  Who sees a difference:
  - `agent_cells.value` and the value blobs of those cells.
  - The label-scan context of bindings next to them, which records
    neighbouring values, and documentation that prints sample values.
  - `marinade values`, which returned the trimmed text.
  - `marinade calc`, whose trust run failed those cells (`silently_wrong` for
    edge whitespace, `no_stored_value` for a whitespace-only or `""` result)
    and refused every output downstream of them.
  - `marinade calc --check-against`: the walk down a results or input-table id
    column stops at the first cell with no stored value. A formula id cell
    whose result is `""` used to stop it; it is a value (not blank in Excel),
    so the walk now goes on and reads the input sets below it.
  - Array and spill ranges whose members hold a whitespace-only or `""`
    result: those members were empty cells and are now cells with that
    value. Re-extracting can add cells, and add, resize or remove the
    constant bindings around them (`BINDING_ADDED`, `BINDING_RESIZED`,
    `BINDING_REMOVED`, with their binding edges). A constant binding that
    grows to take in the new members can also get a different label.

  Re-extract a workbook to pick this up, and pass `marinade calc --ir` only a
  database extracted with this version. `marinade diff` between a database
  extracted before this fix and one extracted after:
  - reports `VALUE_CHANGED` on text results with edge whitespace, except text
    that reads as a number (`"1.50 "` against `"1.50"`), which diff compares
    numerically;
  - does not report a `""` or whitespace-only formula result that was missing
    before: it counts as a recalculation gap, like any other cached value that
    appears on an unchanged formula. An array or spill member has no formula,
    so its new `""` or whitespace-only value is reported as `VALUE_CHANGED`
    and `DTYPE_CHANGED` when the older database already had a row for that
    cell, and only through `BINDING_ADDED` when it did not;
  - reports `BINDING_METADATA_CHANGED` (layer `ir_inference`) on every binding
    whose label scan quotes a changed cell.

  `marinade diff` also now treats a stored `""` as a value, not as a missing
  one, so `""` turning into text on an unchanged formula is reported as
  `VALUE_CHANGED`.
- **`marinade calc`: defined names are read the way Excel reads them.** A formula reads
  its own sheet's definition of a name before the workbook's, so a sheet-scoped name
  that shadows a workbook name (common in sheets copied from another workbook) no
  longer feeds the wrong cells to the implicit-intersection and sortedness scans or to
  an `OFFSET` base, and a probe on it is left unplaced instead of reading the
  workbook's definition; either could leave a wrong value marked `ok`. Names and sheet
  names ignore case letter by letter, as in
  Excel, in targets, `check.json` sheets and the sheet in an `INDIRECT` text; names
  may start with a letter of any script. A sheet's own name can be a target, written
  `'Sheet'!Name`; a bare name that a sheet also defines is refused as ambiguous
  instead of silently setting the workbook's cell.
- **`marinade calc`: names with a relative reference are refused.** A defined name
  written without `$` (such as `Calc!B5`) names different cells from each cell that
  uses it; IronCalc reads the stored reference as it is, so such a formula could come
  back `ok` with the wrong value. It is now a refused pattern (`name with a relative
  reference: <Name>`), and such a name is refused as a target or dropdown list.
- **`marinade calc` / `marinade values`: targets that cover no cells are errors.** An
  output or variable range naming a defined name that holds a formula (`OFFSET`
  dynamic ranges included), a constant, a broken reference or another workbook's cells
  used to resolve to nothing and be dropped while the run exited 0; it now stops with
  an error naming the target and the fix, and every bad target is named at once.
  Whole-column and whole-row targets (`Calc!B:B`, and names over them) are accepted and
  cover the rows the sheet uses. A single-cell use of a whole-column or whole-row name
  is refused as implicit intersection, which an `IFERROR` around it used to hide.
- **`marinade calc` / `marinade values`: a variable range across two sheets is an
  error.** A `vars.json` range naming a defined name whose areas lie on two sheets
  passed the one-column check and its periods alternated between the sheets.
- **`marinade calc`: data-validation lists are checked the way Excel checks them.** A
  list whose source is a defined name (a sheet's own name first), `=Name` or a whole
  column was never checked, so a value outside it came back `ok`; it is now read from
  the cells the source covers. The check compares the value as entered in its cell,
  and text ignores case (`yes` against `Yes,No` is accepted). Items typed into the
  validation (`"01,02"`) are text as written and also match a number entry by value
  (an ISO date typed into a date cell is its serial); items read from cells keep their
  type, so `1` no longer matches a cell holding the text `001`. Lists fed by a formula
  (`INDIRECT`, `OFFSET`, cascading dropdowns) or by a table column are still not
  checked; the guide now says so.
- **`marinade calc`: a function the engine cannot compute is refused by name.** IronCalc
  0.9.1 answers `#NAME?` for a function it does not know (`AGGREGATE`, `BAHTTEXT` and 25
  other Excel functions, any VBA or add-in function, and functions newer than the
  engine), and `#N/IMPL!` for some it knows but has not implemented. An `IFERROR`,
  `IF(ISERROR(…))` or `IF(ISNUMBER(…))` around the call (the `AGGREGATE(14,6,…)` "largest
  ignoring errors" idiom, or a VBA function with a fallback) turned that error into the
  fallback value, which came back `ok` where Excel computes a number. calc now asks the
  installed engine about every function the workbook calls and refuses each call it
  cannot compute, on every input set: `function IronCalc does not implement: MYFN`. A
  workbook whose VBA function is missing in Excel too is refused as well. Calls the
  engine computes for some arguments only are refused by shape: `SHEETS` with a
  reference; `RANK`/`RANK.EQ`/`RANK.AVG` unless the list is written as a range; and
  `DATEDIF`, `DATEVALUE`, `FORMULATEXT`, `N` or `UNICODE` given a range, a LET or LAMBDA
  parameter, or an expression over one (not through a function that returns one value,
  such as `SUM`, `INDEX` with literal non-zero row and column, or a lookup of one value).
  A LAMBDA held in a defined name gets every check a cell formula gets, through its
  body, for every cell that calls it. A `#NAME?` that appears in an output for a
  policy, where the trust run had none, is an `engine_error`.
- **`marinade calc`: an `INDIRECT` address off the grid is refused.** IronCalc reads
  `INDIRECT("Rates!B0")` as 0 (and a range from row 0 as starting on row 1) where Excel
  gives `#REF!`, so a policy just below a table's first row came back `ok` with 0. An
  address on row 0, below row 1,048,576 or right of column `XFD` now counts as an unread
  dynamic reference (`dynamic reference not checked`).
- **`marinade calc`: probes compute what their cells compute.** Under `--as-of`, a
  probe lifted from a formula holding `TODAY()` or `NOW()` read the machine clock while
  the cell read the as-of date, so branch readings, `paths.csv` and statuses followed
  the day the run happened (an arm the stored inputs never took could count as
  exercised); probes now read the as-of date too. calc read `&` looser than the
  comparisons, the reverse of Excel, so a probe of `IF(Sex&Smoker="MN",…)` computed
  `Sex&(Smoker="MN")`, read "error" for every input set and let the untaken arm count as
  exercised; calc now parses with Excel's precedence (the extractor's parser is
  unchanged). A sheet whose name starts with a digit (`2024`, `1Q`) was not quoted in
  probes, so every probe on it gave `#ERROR!` and its outputs were refused; probe
  references now quote such names, and names that read as a cell, an R1C1 reference or
  a boolean.
- **`marinade calc`: `XLOOKUP` and `XMATCH` are path-checked like `MATCH`.** They had no
  lookup-edge probe, so a policy landing on the table's first or last row, or beyond it,
  came back `ok` where the same `VLOOKUP` or `MATCH` came back `unverified_path`; and
  `XLOOKUP`'s `if_not_found` arm counted as checked although the trust run never used
  it. Both now get the edge probe (exact, next smaller, next larger and wildcard
  matches; first-to-last and last-to-first search), and `XLOOKUP` with `if_not_found`
  gets a `found`/`not_found` branch that guards the probes inside that argument.
- **`marinade calc`: number-to-text conversions are refused where Excel's text can
  differ.** IronCalc 0.9.1 rounds `TEXT`, `FIXED` and `DOLLAR` ties the other way
  (`TEXT(1234.5,"#,##0")` gives `1,234`, Excel `1,235`; `FIXED(1.005,2)` gives `1.00`,
  Excel `1.01`) and writes numbers turned into text with up to 17 significant digits
  where Excel writes 15 (`"t="&(7/12)`, `VALUETOTEXT`, `REGEXTEST`), and it drops the
  minus sign of `TEXT(-1,"0")` or `TEXT(-0.01,"0%")`; these came back `ok`. Per policy,
  a value is now refused (`number-to-text at a decimal tie`, `number-to-text of a
  negative value that rounds to zero or one unit`, `number-to-text where Excel's
  15-digit text differs`, and `criterion built with & from a non-integer number` for
  `SUMIF`-family criteria). A range joined by `TEXTJOIN` or `CONCAT` is read cell by
  cell, each cell probed once and after every other probe, so a range of text or
  integer constants stays `ok` and joins never crowd branch checks out of the cap. A `TEXT` format calc cannot
  read is `number-to-text not checked`. Integers and short decimals off a tie stay
  `ok`. Correcting the value
  instead of refusing it is planned for 0.9.
- **`marinade calc`: every cell of an array formula is a formula cell.** Excel stores an
  array formula (a legacy Ctrl+Shift+Enter block or a dynamic-array spill) only on its
  top-left cell; calc treated the other cells as constants. They were never compared in
  the trust run, a refusal, failure or unplaced probe of the formula did not reach them
  or the cells reading them, and a map field or selector on one was accepted and
  silently ignored. So a cell of a refused array came back `ok`, and a wrong value in a
  non-anchor cell on the stored inputs came back `ok` too. Each such cell now reads its
  array's formula in the graph, is compared in the trust run (so `formula_cells`,
  `checked` and `share` in `trust_report.json` count them), is read per policy when a
  `TEXTJOIN` or `CONCAT` joins it (as are the empty cells a dynamic array can spill
  into), and is an error as an input target. A dynamic array that spills past the range the workbook stored, for a policy,
  carries its formula's status to the cells it spills into.
- **`marinade calc`: dynamic references are followed through their arguments, built
  range ends and landing cells.** Three gaps let a value come back `ok` where Excel
  computes another. The cells deciding where an `OFFSET` or `INDIRECT` points (rows,
  columns, height, width, the address text) were not precedents, so a failure or an
  untried branch there never reached the output. A range ending in an `OFFSET` or
  `INDIRECT` call (`SUM(C5:OFFSET(C5,Term-1,0))`, `B1:INDIRECT(…)`) was read as a
  function named `C5:OFFSET` and never followed. And the cells a policy landed on away
  from the stored inputs' landing cell were never probed, so their branches, lookups
  and roundings went unchecked unless those cells were requested too, which made asking
  for fewer outputs give a less conservative status. Now argument cells are precedents
  (including for the input-dependent-keys scan), built ranges are probed at both ends,
  and every formula cell on the sheet an `OFFSET` starts from or an `INDIRECT` names
  literally is probed, so the trust run and `--check-against` input sets exercise it. A
  check set vouches only for the cells its own references landed on: before, it also
  credited the cell an `OFFSET` starts from and the stored inputs' landing cell, even
  when it landed elsewhere, so a policy landing there could come back `ok` on an arm
  nothing had checked.
  An `INDIRECT` whose text names no sheet is not probed where it lands: a landing on
  formula cells gives `not_checked_path` (`not_checked_value` for their roundings and
  comparisons), never `ok`. Books with `OFFSET` or `INDIRECT` get more probes (a large
  `OFFSET` projection can need a higher `--probe-cap`: `trust_report.json` now reports
  `probes_unplaced` and `probes_over_cap`, and the command prints the cap needed), and
  `paths.csv` lists the cells each policy's references reached, not the stored inputs'
  landing cell.
- **`marinade calc`: an input file can no longer drop a value without a word.** A
  `policies.csv` row with more values than the header has names (an unquoted
  `250,000`) set the field to the first part and filed the rest under no column, so the
  output came back `ok` with the wrong number; it is now an error naming the policy
  and the line, and so is a value under a column the header leaves unnamed (`id,sa,`
  with `A,250,000`). Empty values there, as exports write them, are still accepted. A
  key repeated in `map.json`, `vars.json` or `check.json` kept only its last value; it
  is now an error naming the key. Two map fields that resolve to one cell (by address
  or by name) and two `check.json` outputs on one cell are errors too: one value or one
  comparison was dropped, and which one depended on key order.
- **`marinade calc`: policy values are converted by Excel's entry rules.** A value for
  a cell the workbook saved empty stayed text, so `2024-06-30` compared greater than
  every number, `TRUE` was not a boolean, and outputs came back `ok` with the wrong
  number; such a cell now takes an ISO date as its serial, `TRUE`/`FALSE` as a boolean
  and a plain decimal as a number; other text, such as an id like `123-45-6789`, stays
  text. Spellings Excel reads by the locale's rules (`5%`, `1,000`, `$100`, `(100)`,
  dates such as `30/06/2024` or `30-Jun-2024`, times, other scripts' digits), a leading
  apostrophe, error values and numbers outside Excel's range (`1e-400` used to become
  0) are now errors that name the policy and field, on empty and number cells, and so
  is `1_000` on a number cell. On a text cell a leading apostrophe is dropped, as
  Excel's entry prefix (`'123` sets the text `123`). ISO dates before 1900-03-01 are
  refused: their serial was one too high (a 1900-01-01 placeholder date became 2), and
  Excel has no dates before 1900.
  `--check-against` table values keep their stored type: a stored `TRUE` was set as
  the text `"TRUE"`, which made a false mismatch and refused the output.
- **`marinade values`: the stored row is labelled with the default id field.** With
  `fields.id` mapped and no `id_field`, `values` labelled its row `stored` while `calc`
  used the id, so the two files did not join; it now reads the same default (`id`). A
  boolean id cell is written `TRUE`, as `calc` reads it, not `True`.
- **`marinade calc` / `marinade values`: a run never touches your files or sheets.** The
  run clears its own output names from `-o` before reading its inputs, so an input
  stored there under one of those names (a `map.json` saved as `run.json`) was deleted
  and the run then failed; such an input, through any path or link, is now refused
  before anything is cleared. An `-o` that is a file is refused up front instead of
  failing with a traceback after the whole run. A workbook with a sheet named
  `_marinade_probes` is refused by name instead of failing with a traceback when the
  probe sheet is added. An IronCalc panic (`XNPV(1,1)` raises one) is a calc error
  naming the workbook and the policy or input set, exit code 1, instead of a raw
  traceback.
- **`marinade calc` / `marinade values`: `--ir` refuses databases from extractors older
  than 0.8.1.** Only the workbook hash was checked, so an older IR was reused as is:
  before 0.7.1 no cell was marked as an array formula (probes then landed inside array
  formulas), and before 0.8.1 formulas' text results were trimmed and `""` dropped. Such
  an IR is now refused, naming its version and the floor, with "re-extract with
  marinade extract". The version is the one the extracting install stamped; an IR
  stamped with the running install's own version is always accepted.
- **`marinade calc`: a map field that no formula reads is an error.** A field aimed one
  cell off (at the label beside the input) was accepted, so every policy got the stored
  inputs' answer reported `ok` and nothing recorded that the field had no effect. It is
  now an error naming the field and its cell, but only when no formula can read it: a
  reference covering the cell (an empty one included), a defined name in any form Excel
  resolves (`'Sheet'!Name` included), a name holding a formula, or a `CELL`, `INFO` or
  `GETPIVOTDATA` argument counts as a read, and a cell an `OFFSET` or `INDIRECT` may
  land on, a name holding one may reach, or a 3-D reference may read is accepted. The
  id field is exempt (it may be written into a display cell).
  `run.json` gains `inputs`: per field, the cell it sets and whether a requested output
  reads it (`true`, `false` or `"unknown"`).
- **`marinade calc`: a policy value keeps its spaces.** Every value in `policies.csv`
  was trimmed before it reached its cell, so `"  A "` set the text `A` in a text cell
  and a formula reading it (`LEN`, a comparison, a lookup key) came back `ok` with the
  value for `A`. Values are now set as written; a number, date or boolean cell still
  reads through surrounding spaces, as Excel's entry does (ordinary spaces only: a
  non-breaking space makes a number entry text, which is refused by name), and a value of only
  spaces is still a blank value. Ids are still trimmed, and so is an id mapped to a
  cell.

## [0.8.0] - 2026-11-24

Adds `marinade calc` and `marinade values`, both experimental. `calc` recalculates
a workbook for new input sets with IronCalc, through the optional
`xl-marinade[calc]` extra, and puts a trust status on every output value.
`values` writes a workbook's stored values in the same row shape. Neither is
covered by SemVer yet. Extraction, documentation and the output schema (3.0)
are unchanged.

### Added
- **`marinade calc` and `marinade values` (experimental).** `calc` recalculates a
  workbook for new input sets with IronCalc (the optional `xl-marinade[calc]` extra),
  first proving itself against the workbook's own stored values, and puts a status
  (`refused`, `uncertain`, `unverified_path`, `ok`) on every output value. It writes
  `results.csv`, `rows.csv`, `paths.csv`, `trust_report.json` and `run.json`. `values`
  writes the stored values in the same variable/period row shape and needs no extra.
  Experimental: outside the SemVer contract until it settles. See `docs/guide/calc.md`;
  synthetic reproductions of the IronCalc 0.9.1 gaps are in `ref/calc/upstream/`.
  - **Refusals.** Formulas that match Excel only by luck are refused (approximate
    lookups on unsorted, mixed, whole-column or non-plain-text keys, implicit
    intersection, names holding a formula or constant, `RAND*`, unheld external
    references and names pointing into another workbook, approximate lookups on
    input-dependent keys, and others). An engine-only error code (`#N/IMPL!` and the
    like) or an approximate lookup matching a key of another type refuses that policy's
    outputs. A `#NAME?` downstream of a VBA UDF is reported as `macro_function`, rooted
    at the UDF cell. Exit code 5 means the extra is missing, 6 that the workbook is
    refused outright (1904 dates, precision as displayed, Strict Open XML).
  - **Exercised paths.** Only cells that reproduced vouch for their formula family's
    branches and lookup edges.
  - **`--check-against`** recalculates input sets whose results the workbook already
    holds (such as a batch-results sheet) and compares them. A mismatch refuses an
    output only for policies that took the mismatching set's path to it (the same
    outcome at every branch and lookup-edge probe upstream); an unplaced or unsure probe
    counts as the same path, and an output with no such probes is refused for every
    policy. Mismatches in `trust_report.json` carry `stored`, `computed` and
    `relative_difference`.
  - **What `ok` means.** Every formula and path behind the value was checked against
    Excel's stored values. It does not promise a new value is within the tolerance of
    what Excel would compute: cancellation can amplify floating-point differences past
    1e-9. The calc guide explains why `--check-against` is effectively required when a
    workbook stores results for one input set only.
  - **Memory.** Results are streamed to disk one policy at a time, and each
    `--check-against` set is folded in as it finishes, so memory does not grow with the
    number of policies or check sets (448 MB peak on lifelib BasicTerm_SE with 9,949
    check points). A run that stops part-way deletes its partial CSVs.
  - **`policies.csv`** may have unnamed columns, such as the empty trailing columns
    spreadsheet exports leave; they are ignored.

## [0.7.1] - 2026-11-11

Two fixes to the agent-facing views, both found by agents tracing models.
`agent_dependencies` now lists reads of empty cells, and `is_array_formula`
is set for array formulas. Re-extract a workbook to pick up both. The output
schema is unchanged at 3.0.

### Fixed
- **`agent_dependencies` lists reads of empty cells.** A formula that reads a
  cell holding nothing -- `=B20` on an untouched cell, a formatted-but-empty
  cell, `=Empty!A1` on a sheet with no cells -- had its edge in
  `cell_edges_internal`, but the view dropped it because the target has no
  row in `cells`. The view now decodes the target's address from its cell ID,
  so every internal edge is listed. Range edges were not affected. Databases
  extracted earlier keep the old view; re-extract to see the edges.
- **`is_array_formula` is set for array formulas.** The extractor wrote 0
  for every cell, so an array formula (`{=G1:G3*2}` over H1:H3, stored as
  `<f t="array" ref="H1:H3">`) looked like an ordinary one in `agent_cells`.
  The cell that holds the formula -- the top-left of its range -- now has
  `is_array_formula = 1`; this includes Excel 365 dynamic-array formulas,
  which Excel stores the same way. `marinade diff` between a database
  extracted before this fix and one extracted after reports
  `ARRAY_FORMULA_FLAG_CHANGED` on those cells; re-extract both sides to
  compare like with like.

## [0.7.0] - 2026-11-11

VBA macros are read by every install. A plain `pip install xl-marinade` now
parses them, with `olefile` (BSD-2-Clause) as the only new dependency; the
`[vba]` extra and its `oletools` dependency -- which pulled in the GPLv3
`pcodedmp` -- are no longer needed. Extraction output is unchanged apart from
`vba_modules.security_findings_json`, which now comes from a new keyword
scan. The output schema is unchanged at 3.0.

### Changed
- **VBA macros are read by every install; the `[vba]` extra is no longer
  needed.** A plain `pip install xl-marinade` now parses VBA: module source
  is read from `xl/vbaProject.bin` with `olefile` (BSD-2-Clause, pure Python)
  and decoded by XL Marinade itself, following Microsoft's published MS-OVBA
  format. `oletools` is no longer used. Its required dependency `pcodedmp` is
  GPLv3, which an Apache-2.0 package should not pull in, and it brought eight
  more packages (among them `cryptography`, `msoffcrypto-tool` and the GUI
  toolkit `easygui`). The `[vba]` extra is kept, empty, so existing install
  commands keep working. On the five lifelib example workbooks, the
  extracted databases are identical to 0.6.1's (31 tables, 1,893,947 rows,
  80 VBA modules byte for byte), except for:
- **`vba_modules.security_findings_json` comes from a new keyword scan.**
  olevba's scan flagged every lifelib model -- `Base64 Strings` and `Hex
  Strings` heuristics, the word "run" in a comment, a column named
  `pv_av_change` as an auto-run macro. The new scan reports `AutoExec` for
  procedures Office runs on its own (`Workbook_Open`, `Auto_Open`, ...) and
  `Suspicious` for calls that reach outside the workbook: shell, network,
  file writes, DLL declarations, the registry, `CreateObject`, editing the
  VBA project. It reports nothing on the lifelib models.
- `vba_extraction = skipped_no_oletools` is no longer produced. A database
  stamped with it came from 0.5.0-0.6.x without the extra: re-extract it.

## [0.6.1] - 2026-11-11

A fix to the VBA status reported without the `[vba]` extra (#57): a workbook
with no macros no longer reads as one whose macros were skipped. Only
`ir_metadata.vba_extraction` and the extraction progress line change; the
output schema is unchanged at 3.0.

### Fixed
- Without the `[vba]` extra, a workbook with no macros no longer reports its
  macros as unread (#57). The oletools check ran before the workbook was
  opened, so every plain `.xlsx` recorded `vba_extraction =
  skipped_no_oletools` and printed `VBA: 0 procs, … (skipped_no_oletools)` --
  exactly what an `.xlsm` whose macros were never read produced, so the two
  could not be told apart, and AI agents read both as "no macros". Now a
  workbook without a VBA project records `no_vba_project` whether or not
  oletools is installed, and only one that has a VBA project, extracted
  without oletools, records `skipped_no_oletools`. Its progress line reads
  `VBA: present, NOT READ -- … install 'xl-marinade[vba]' …` instead of a row
  of zero counts, and the warning names the workbook.

## [0.6.0] - 2026-11-10

A diff-correctness release for structural edits. Inserting or deleting a row
or column inside a sheet is now reported where it happened, with only its real
consequences (#53). Before, an interior column deletion was placed at the
sheet's tail, every column after it read as renamed or edited, and the deleted
columns' bindings were never reported. Diff output changes for any pair with
such an edit: `summary.{rows,cols}_{inserted,deleted}` now count rows and
columns, removed bindings are reported, and every `binding_map` row gains
`shifted`. Extraction output and the schema (3.0) are unchanged.

### Changed
- `summary.rows_inserted`, `rows_deleted`, `cols_inserted` and `cols_deleted`
  in a `marinade diff` changelist now count rows and columns, not
  `ROWS_*`/`COLS_*` events (#53). Deleting seven columns in three blocks used
  to read `cols_deleted: 3`. Each event's `at_row`/`at_col` and `count` now
  also describe one contiguous block: a run of deleted occupied columns
  separated by empty ones used to be one event whose `count` overstated the
  block at `at_col`.

### Fixed
- `marinade diff` placed interior row and column deletions at the sheet's
  tail (#53). Deleting columns from the middle of a formula block changes
  the relative references of every column to their right (`RC[-5]` becomes
  `RC[-3]`), so none of those columns matched themselves, and a fallback
  paired each with whatever now sat at its old address. On a lifelib
  CashValue_SE workbook with four `Projection` columns deleted, the diff
  reported the deletions at the wrong columns, 19 label changes that never
  happened, 21,698 formula changes and no removed bindings: 154,521 changes
  in all. It now reports the deletions at AD, AP:AQ and AU, the four deleted
  columns' bindings as removed, no label changes, and formula changes only
  for the four columns whose formulas became `#REF!`: 7,007 changes. In
  detail:
  - rows and columns that no longer match on their full contents are
    re-aligned with reference offsets ignored, then by their labels and
    constants, and the position-based fallback can no longer pair across
    other matches;
  - relative references that span an inserted or deleted row or column, and
    defined names whose ranges shifted, are compared as Excel rewrites them;
  - a binding that lay entirely in deleted rows or columns is reported
    `BINDING_REMOVED` (with `with_axis_deletion: true`) instead of vanishing,
    and one that lost only its first row or column is still compared;
  - every `binding_map` row gains `shifted`: true when a binding's address
    changed only because rows or columns were inserted or deleted before it.
    Such a binding stays `unchanged`, so filtering on `diff_state` still
    yields only what was edited;
  - `RC[-1]`, `R[-1]C` and `RC5` are recognised as references when formulas
    are canonicalized; only references with a number on both parts were.

## [0.5.0] - 2026-11-09

A VBA release. `marinade diff` now reports macro changes (#47); before this, a
VBA edit, even deleting every module, diffed to nothing. The extracted
database also records whether its VBA was read at all (#48), so a macro
workbook extracted without the `[vba]` extra no longer looks like one with no
macros. Diff output gains `VBA_*` change types and eight `summary.vba_*`
counts, and `ir_metadata` gains `vba_extraction`. The output schema is
unchanged at 3.0.

### Added
- The extracted database records whether its VBA was read (#48):
  `ir_metadata` key `vba_extraction` is `extracted`, `no_vba_project`,
  `skipped_no_oletools` or `failed`. Previously, extracting a macro workbook
  without the `[vba]` extra left every VBA table empty and nothing in the
  database said so, so it read exactly like a workbook with no macros.
  `ir_metadata` is a base table, so `schema_version` is unchanged at 3.0.

### Fixed
- `marinade diff` now reports VBA changes (#47). It never read the VBA tables,
  so a macro edit diffed to nothing: deleting all 13 modules from a lifelib
  SmithWilson workbook produced only `IR_METADATA_CHANGED`. The changelist now
  carries `VBA_MODULE_*`, `VBA_PROCEDURE_*` and `VBA_DECLARATIONS_*` entries
  (all `layer: "workbook"`, ordered after every other change), and `summary`
  gains eight `vba_*` counts, which are zero for workbooks without VBA. Along
  the way, three defects in the previously unused VBA comparison are fixed:
  - the two branches of an `#If` block that define the same procedure
    overwrote each other, so an edit to one branch could go unreported;
  - a procedure with several equally likely rename targets was dropped from
    the result instead of being reported as removed;
  - a rename with an unchanged body was always classified as renamed *and*
    modified, because the comparison included the line naming the procedure.

  Code outside procedures (`Option` statements, `Declare`s, module-level
  variables and constants) is compared too, so any edit to a module's code shows
  up as at least one change.
- A damaged `xl/vbaProject.bin` is now reported as a failed VBA extraction.
  olevba fell back to reading it as plain text, which found no modules, so the
  workbook was silently treated as having none.

## [0.4.0] - 2026-10-03

A correctness release for lookups and diffs. Lookups written against defined
names or `LET` variables now resolve into the graph (#43), and a one-cell edit
no longer makes `marinade diff` report unedited cells as edits (#42). The
first is a **breaking change to extraction output**: the same name-based
workbook extracts to different edges under 0.3.0 and 0.4.0. The output schema
is unchanged at 3.0.

### Changed
- **Breaking (extraction output): lookups written against defined names or
  `LET` variables now resolve like their explicit-range equivalents** (split
  from #42). `INDEX(MP_Age, MATCH(PointID, MP_ID, 0))` previously stopped at
  `partial_resolved` and left `UNRESOLVED:MP_Age` in `cell_edges_external`,
  while the same lookup written with ranges resolved to the row its key
  selects. For every such lookup:
  - it gains a cell edge to the cell its key selects in the cached values;
  - its `UNRESOLVED:<name>` external edge is removed;
  - `resolution_metrics` counts it `resolved`, not `partial_resolved`;
  - the binding edge between the lookup and its table changes from
    `kind = 'range_static'` (weight = table size) to `kind = 'formula'`
    (weight = resolved cells), as it already did for explicit-range lookups.

  Which binding depends on which is unchanged, and workbooks without name-based
  lookups extract identically. Across the five lifelib example workbooks the
  change adds 8–1,155 cell edges and removes 216–4,582 `UNRESOLVED` edges per
  workbook, with no measurable change in extraction time. Formula-valued,
  external and multi-area names keep the previous fallback.
- **Every entry in a `marinade diff` changelist now carries a `layer`** —
  `"workbook"` for an edit, `"ir_inference"` for extractor output that moved as
  a consequence. Previously only inference entries were tagged, so an untagged
  entry had to be read as an edit. `summary.ir_inference_changes` counts the
  inference layer.
- `BINDING_METADATA_CHANGED` is now in the `ir_inference` layer: every field it
  compares (confidence, orphan flag, extraction source, evidence and label-scan
  hashes) is extractor output.

### Fixed
- `marinade diff` reported cells nobody edited as changed (#42). A one-cell
  edit to a lifelib BasicTerm_S workbook produced 13–29 extra entries: every
  table candidate, the bindings around the edited cell, and — once lookups
  resolve — the edges of every lookup keyed by the edited cell. Now:
  - table-candidate members are compared by binding position, not by
    `binding_id` (which is seeded with the workbook's hash, so it differs
    between any two versions);
  - neighbouring bindings whose label-scan context picked up the edited
    cell's value are reported as `ir_inference`, not as edits;
  - an edge change out of a cell whose formula did not change — a lookup
    re-resolved because its key changed value — is `ir_inference`; edges that
    moved because their formula changed stay in the `workbook` layer.

## [0.3.0] - 2026-08-15

A platform-hardening release. 0.2.0 could not complete a single extraction on a
non-UTF-8 Windows console, and several outputs were not byte-reproducible
between two runs of the same input — against determinism being the point of the
artifact. The output schema is unchanged at 3.0.

### Added
- `marinade --version` (and `-V`) report the installed version. Previously the
  only way to learn it was package metadata.

### Changed
- **`ir_metadata` key `extractor_git_sha` is replaced by `extractor_version`.**
  `ir_metadata` is a base table and carries no compatibility guarantee, so
  `schema_version` is unchanged — but anything reading that key by name needs
  updating.
- Extraction telemetry is written to `<database>.telemetry.json` beside the
  output rather than a fixed `telemetry.json`. The old fixed name silently
  overwrote any same-named file in the chosen directory, and two extractions
  sharing an output directory clobbered each other's telemetry.

### Fixed
- Two extractions of the same workbook could disagree. The IR stamped
  `extractor_git_sha` from `git rev-parse` run in the caller's working
  directory with a 5-second timeout, so under load the timeout fired on one
  run and not the next (and any run outside a git checkout recorded
  `unknown`), producing a non-empty self-diff. The stamp is now
  `extractor_version`, taken from package metadata: constant per installed
  version, no subprocess, no dependence on the caller's directory.
- `marinade document` is now byte-reproducible: the generation timestamp in
  `documentation.md` and `model_spec.json` honours `SOURCE_DATE_EPOCH` (the
  reproducible-builds convention), so two runs over one IR database produce
  identical artifacts. Without the variable the wall clock is used, as before.
- `agent_bindings.formula_pattern` now reports the binding's **dominant**
  formula instead of its top-left cell's. On a binding the init merger created
  by folding an initialisation cell into the range it seeds, the top-left is the
  one-off — observed reporting a formula holding 1 cell of 111 on a real UL
  projection. Worse on a recurrence: the init formula carries no self-reference,
  so a consumer reading `formula_pattern` to detect recursion saw none. Ties
  keep the top-left, so single-formula bindings are unchanged.
- `marinade extract -o <dir>/<file>` now creates a missing output directory
  instead of failing with SQLite's bare `unable to open database file`, which
  named neither the cause nor the path and arrived after the CLI had already
  printed the output path as though it were fine. If the directory cannot be
  created, the error now names it.
- A database path containing `#`, `%HH` or `'` no longer opens the wrong file.
  Read-only opens built a SQLite URI by interpolating the path into
  `file:{path}?mode=ro`, so SQLite parsed filename characters as URI syntax: a
  `#` truncated the path at a fragment marker and took `?mode=ro` with it,
  silently opening — and creating — a different, empty database with no
  read-only guarantee, which surfaced as "no bindings" rather than an error.
  Paths now go through `Path.as_uri()`, and ATTACH binds the filename as a
  parameter.
- Generated text artifacts are now byte-identical across platforms.
  `documentation.md`, `model_spec.json`, the `marinade diff` changelist,
  `telemetry.json` and the mutation/usage logs were written in text mode
  without `newline=`, so Python translated every `\n` to `\r\n` on Windows —
  spurious diffs for anything hashing or comparing two runs, against a tool
  whose stated contract is determinism. All text writes now pin `newline="\n"`.
- `apply_actuarial_classification` no longer reports failure for a run that
  succeeded. Its completion banner was the package's only non-ASCII write to
  stdout, which Windows encodes with the ANSI code page under `errors='strict'`
  when redirected — and the banner fires after the overlay database is
  committed, so the `UnicodeEncodeError` turned a finished run into a non-zero
  exit. The banner is now ASCII and goes to stderr.
- A failed or interrupted `marinade extract` no longer destroys the previous
  output database. The final VACUUM wrote to the target after unlinking it, so
  a full disk or a Ctrl-C left the user with neither the old database nor a new
  one; the write now goes to a sibling temp file moved into place atomically.
  Note the tradeoff: the previous database is retained until the new one is
  complete, so extraction now needs room for both at once and fails cleanly on
  a nearly-full disk where it previously succeeded destructively.
- `marinade extract` crashed on ANY workbook under a non-UTF-8 locale
  (`'charmap' codec can't decode byte 0x90` on Windows): text files were
  read and written with the platform's default encoding. All text I/O now
  passes `encoding="utf-8"` explicitly, enforced by ruff's PLW1514.

## [0.2.0] - 2026-08-06

### Changed
- **Breaking (output schema 2.0 → 3.0):** the unified node view `atlas_nodes`
  is renamed to `marinade_nodes`. Same columns and semantics; only the view
  name changes. Databases stamped `schema_version` 3.0 no longer contain an
  `atlas_nodes` view. The bundled `using-xl-marinade` skill queries the new
  name.

### Fixed
- Extraction of rolling-window models no longer spills unbounded SQLite temp
  space ("database or disk is full") in the range-collapse step; replaced by
  chunked breadth aggregation + disjoint-box union counting with identical
  output.
- Lookup-dense sheets (INDEX/MATCH ledgers) no longer re-scan the lookup array
  once per formula, and no longer pay a `runtime_checkable` Protocol check per
  cell read. Bounded-range MATCH scans are memoized per immutable snapshot —
  never from a live `Workbook` source, whose mutations must stay visible — and
  the value source is classified once at construction. A 15k-formula
  INDEX/MATCH probe goes 111s → 5s and a ledger-style benchmark 231s → 17s,
  with byte-identical extraction verified on 8 real workbooks. The memo costs
  ~194 MB peak RSS on a 2.3M-formula model.

## [0.1.0] - 2026-08-02

### Added
- Deterministic Excel formula-graph extraction to SQLite (`marinade extract`).
- Deterministic documentation generation (`marinade document`); optional
  bring-your-own-key LLM enrichment via the `xl-marinade[llm]` extra.
- IR diff (`marinade diff`) emitting a JSON changelist.
- Importable library API: `xl_marinade.extract`, `xl_marinade.diff`,
  `xl_marinade.docs.document`, `xl_marinade.llm.document`.
