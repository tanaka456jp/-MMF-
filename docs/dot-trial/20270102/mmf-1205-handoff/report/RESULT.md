# Customer general-account reference report review binding (2027-01-02)

Scope: source/selection identity and review consent only. Dedicated base
0183e818319773d6e29d0cbcf75cc28afb1eba72; cumulative formal detached base
d14f98dee1cb1d310dbdf2cde917913989f5ffee. No product arithmetic, rounding,
currency conversion, report rendering/font/layout, raw-source preservation,
storage/write policy or tax acceptance is changed.

## Defect and fix

The actual WPF CustomerUnitsScreen review button calls
PrepareCustomerGeneralUnits and CustomerGeneralUnitInventory to display
the selected rows and all-account original holdings. After the user
confirms them, the actual report button previously discarded the row and
inventory values, calling BuildCustomerGeneralUnitReport with only the
history choices. The latter reopens both sets of data and builds a
report without checking that the findings the user approved are still
the findings being published. A legitimate concurrently added native
history can change coverage/required checks while the selected history
ID, calculation amounts and basis quote remain exactly the same. It
does not require corruption of stored history.

The new reviewed-report entry point rereads selected rows and inventory
and compares the actual typed records to the arrays from the review
screen. Mismatch fails before constructing a report; the UI discards
stale rows/inventory/checkbox and requests a fresh review. On equality
the same arrays are passed to the normal report builder, without
rereading after equality. Existing choice-only method remains intact for
noninteractive reference generation/tests. Both bases use the new
entry point only on the interactive confirmed path.

This binds displayed semantic values and coverage findings, not the
bytes of all contributing native statements, a cryptographic approval,
or an all-database transaction. An append after the equality read
cannot change the contents of the report constructed from those arrays;
the report is the reviewed snapshot, not a claim of globally latest
data. Identical output findings after a redundant history append are
permitted. Ordering changes conservatively request fresh review.
Existing row arithmetic admission and native comparison correctness
are distinct and not broadened. Display precision, foreign-upper
parentheses/yen-main lower line, and warning "検証用・申告不可" remain intact.

## Verification status

- Exact GitHub file hashes verified on both frozen source bases.
- Independent executable Python model uses physical temporary synthetic
  SQLite, exact fixed WorkStore 'work' DDL, two independent connections,
  model payload with digest, materialized/reopened synthetic string
  XLSX. It does NOT execute C# or deserialize product WorkSnapshot.
- Each base: 2 underlying changed-inventory source additions would
  publish under choice-only model and HOLD under reviewed model; 1
  source addition preserving identical displayed findings accepted;
  initial unchanged review plus 2 fresh reviews accepted. Additional
  5 inventory-field/missing controls and 10 selected-row-field controls
  held. Existing output unchanged; staged rejection produces no XLSX.
- Source-bound structural checks verify guard before report builder,
  no reread after comparison, exact interactive caller, reset behavior,
  and C# integration fixture path.
- Added native C# test in existing Mmf.Tests/Program.cs with actual
  WorkStore no-trade source fixture: save a reviewed single-code Z then
  peer Save of a valid two-code Z/Y source (no real customer data).
  Original choices-only report would newly show 2 holdings/1 confirmed/
  1 pending; reviewed overload must reject old consent. Fresh review
  produces actual ClosedXML bytes and checks coverage warning. Also
  tests mismatched reviewed quantity/cost/unit/quote/decimals/status,
  missing inventory and changed original total.
- C# / ClosedXML execution, WPF, Windows, actual print and real data:
  NOT_RUN (no dotnet/Mono/C# compiler in selected cloud). Python model
  success is not CLR/product or Windows acceptance.
- Cold patch apply/check and exact byte comparison on each base PASS.
- GitHub writes, Runner, Actions, PC, credentials, external fees/data:
  none. Formal adoption and official release remain separate holds.

Exact outputs are in RESULT.json and per-base CUSTOMER_REVIEW.patch.
