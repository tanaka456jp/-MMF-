# D independent review — LIMITED_REVIEWED
## Scope and identity

This is a subsequent candidate independent from frozen f0da native handoff. Parent product f0da4376; inert handoff registration 2a0531a8 must not be silently retargeted.

Actual candidate patch SHA256 4702318ea6af670560c97f6c18698fd50889fa3ed815e7ca77471f5f823004ff. Independently regenerated exact GNU diff bytes against prior fixed source files; matches candidate. Only two files:
- desktop/Mmf.Core/ReferenceReports.cs blob 9d5e274b232aa668cfb2d32fe9a48b6129970757.
- desktop/Mmf.Tests/Program.cs blob aa9987e7b93916e20ccc5aafd9e4009c316ed3a0.

## Findings

The old ordinary report summary uses AccountSummary.UnitCost and detail uses CalculatedTrade.UnitCost → Balance.UnitCost; both perform direct decimal division if quantity != 0. This can expose a false numeric zero (positive ratio below Decimal precision) or throw OverflowException while presenting data that otherwise legitimately passed ReferenceCalculation.Run. The proposal reuses the existing immutable Opening value snapshot and PerQuantityYen presenter already used by transfer reports. It evaluates the same unchanged YenCost/Quantity, with explicit text for positive underflow and overflow. No product calculation, StoredBasis, quantity/basis checks, account association, export authorization, totals, comparator, report page warning or geometry algorithm change. Ordinary labels, 5-row and 500-page caps remain. The number of pages for previously misrepresented boundary values can legitimately change with truthful longer text: existing height guards remain rather than clipping.

Independently modeled 392 both-account quantity/yen pairs with rational exact intermediate arithmetic, then nearest-even at scale 0–28 with 96-bit coefficient bound. 322 old/new outputs unchanged, 44 positive underflows become 表示精度未満 (rather than 0), and 26 out-of-range ratios become 表示範囲超過 (rather than a thrown exception). Models do not emulate the whole CLR decimal runtime. Controls: 0 holding gives —; 0 yen/nonzero quantity remains 0; 12345/8 -> 1,543.125; 1e-28/2 -> 表示精度未満; Decimal.MaxValue/0.1 -> 表示範囲超過. Negative finite ratios preserve sign; negative subprecision still displays 0 in helper (not new). ReferenceCalculation.Run/Calculator.Calculate rejects negative openings and nonpositive transaction values/FX; helper is a formatter, not new validation of arbitrarily fabricated DTOs or every possible intermediate rounding residue.

The new six default-entry tests actually construct Trade/Preview/checkpoint, pass Scope.Select/Requirements and ReferenceCalculation.Run with original positive yen (no need for quote), then check correct account summary, opposite-account —, one detail line, unchanged exact stored yen and qty. Prior full-liquidation zero test and negative N formatter/control tests are retained. Fixture-only CLI flags bypass this default path. No compilation or C# execution here. Independently applied existing conservative 700-point geometry heuristic to the boundary rows: detail maximum heights 138/138/106 points vs 484-point predicted budget; both account labels fit as modeled, not Excel/PDF proof. New boundary tests inspect ReportBook, not SaveExcel or true rendered PDF.

## Explicit residual UI gap / next stage

Ordinary WPF ReferenceResults currently binds UnitCost directly in Program.cs lines 1977/1982; legacy Demo Results directly materializes Balance.UnitCost at line 2043. WPF may produce binding errors/blank cells, or the direct read can throw for extreme ratios. Neither this nor normal WPF typed numeric sorting/fallback behavior is repaired by the report-only patch. A separate UI change should preserve right alignment, string precision, legible HOLD states and avoid converting ordinary decimal sort semantics to text sort unnoticed. Direct CLR/UI verification needed. No claim of complete display repair.

Verdict: LIMITED_REVIEWED for report presentation-only improvement, distinct from f0da handoff. Source/tests present and independently reconstructed, synthetic rational-model results only; C#/CLR, WPF, actual XLSX/PDF, Windows, actual customer data and tax acceptance NOT_RUN/HOLD. No repo writes, PC interaction, Runner/Actions execution, new fees or model metering verification.
