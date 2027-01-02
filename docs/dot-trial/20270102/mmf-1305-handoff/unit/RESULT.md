# Ordinary calculated unit display follows report policy — 2027-01-02

Fixed dedicated 5afe8d2149d77ed4f83fabe62952ede49eb1eaf2 and
cumulative formal detached 818c89be8340c867a910abc87974d728db703c83.

## Root cause
Ordinary ReferenceResults account-summary and transaction-detail grids
bound directly to AccountSummary.UnitCost and CalculatedTrade.UnitCost
(the latter delegates Balance.UnitCost). The getter performs decimal
division and returns null for no holdings; the general cell formatter
turns null into a blank. A positive quotient below decimal display
precision can round to numerical 0, although holdings and yen cost are
positive. A quotient outside decimal's representable coefficient range
can throw the getter; exact WPF behavior is not assumed. For example
actual Calculator.Calculate can create a buy balance from quantity
2 and yen 1e-28, or quantity 0.1 and yen decimal.MaxValue, without
division or overflow in the balance itself.

The existing Excel/PDF report policy ReferenceReports.PerQuantityYen
already distinguishes these presentation states: 正常数値, "—",
"表示精度未満" and "表示範囲超過". The normal table was using a different
presentation boundary. The demo synthesized UI also eagerly executes
Balance.UnitCost while constructing its anonymous rows.

## Narrow fix
Only the ordinary reference-unit column requests a typed whole-row,
one-way WPF converter; it passes exact original quantity and book
values to the SAME existing report helper. It is not a new core
property, so persisted snapshot shape and calculation/tax arithmetic
stay unchanged. The sample-only table uses the same helper on its
anonymous projection. Unknown row type shows "表示対象不明", not an
inferred zero. This presentation column remains right-aligned,
resizable, full text with tooltip, and yen-primary emphasis where
opted in. String/warning sorting is disabled, like existing
PerQuantityUnitText special result columns, avoiding lexical sorting
or triggering the original overflowing getter. Other numeric columns
retain their former independent sorting, exact scale and values.
The account objects themselves remain typed AccountSummary /
CalculatedTrade and their selected identity, currency, amount and
transaction source columns are unchanged. Existing foreign upper
small parentheses and yen lower primary rich-format report paths
are byte-identical (Core ReferenceReports and InlineReportAmount).
No basis, storage, tax or official release approval changes.

## Evidence
- Exact pinned source files on both bases and cold patch exact byte
  comparisons verified. No actual app data or environments.
- Independent executable Python Fraction bounded decimal-96 numerical
  model + physical synthetic OOXML via openpyxl: each lane 169 quantity/
  cost inputs, including 156 positive Calculator buy inputs, 22
  positive-underflow UI 0→warning, 11 overflow→warning, 1 empty blank→
  em dash, 135 unchanged numeric text (including numerical zero
  controls). No assumption of exact native WPF error rendering.
- Physical model XLSX 507 rows per lane (same synthetic identity/
  different USD, AUD, JPY). Verified reopened exact quantity and
  identity, literal unit string model equality, foreign parenthetical
  8pt upper run where present, yen 11pt bold lower, no formulas.
  This is an independently generated model, NOT product ClosedXML.
- Independent D exact source review and second Fraction/Decimal96
  model: 399 across typed account/detail/sample routes, 54 positive
  underflows and 42 overflow states corrected, 300 ordinary numeric
  values and 3 zero-hold em-dash states retained.
- Existing CurrencyDetailSmoke now asserts real UI branch uses '.'
  typed binding; actual source Calculator.Calculate buy output
  test cases cover underflow, overflow, normal repeating/decimal,
  smallest representable value; zero-hold and unknown type controls;
  same exact existing report helper expected values. Added tests
  remain NOT_RUN because local CLR/.NET/WPF not available. No C#
  build claim, native Windows/PDF/Excel/physical layout NOT_RUN.
- Existing display/tax model unchanged; full formal acceptance HOLD.
  No GitHub mutation, PC, Runner, Action, external API, real data,
  dependency installation or extra fees.

Source / patch / model pins: RESULT.json and branch REFERENCE_UNIT.patch.
