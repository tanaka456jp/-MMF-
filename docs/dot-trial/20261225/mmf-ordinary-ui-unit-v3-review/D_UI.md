# D independent UI review — HOLD V1 pending normal-display parity and unconditional sort validation

Patch SHA256 68fc9caa9d5cea1347ec4d4a66bb84a563d6dcf3dab7ec2e7b12b19cb3d272db; three changed App files, candidate exact 10,312 bytes equal independently regenerated difflib unified diff. Old/new Git blob checks:
- DetailGridLayout.cs 00996de0e7e9ca0e48799093069948f0f04b39ea → 7b83e3e9895da00cf1f908975621185ccd1ffba3
- Program.cs 29609704c88c3af30a4a2506c5e064a453dd2557 → e096bb7dfeabf75e59f5547a5a715944116734e3
- CurrencyDetailSmoke.cs 1df47005182487a570803739a0a503321bef3522 → f1812083f043aa356632347d760116890cdb5fc6

Correct design direction: original decimal sort path explicitly configured as UnitCost; full-row OneWay Binding('.') no longer accesses the unsafe getter for display. Other columns, currency/account filter selecting same security+currency+account, existing Grid Configure width/alignment/wrap/style/font and tooltip binding to TextBlock.Text remain intact. Demo uses actual Balance with Trade.AccountName/KindName/Date nested paths rather than eager anonymous getter; path policy uses final segment, valid matches. csproj target net10.0-windows/UseWPF/ImplicitUsings enable. The complete immutable original detail source is inspected before any selection, so every filtered subset of those rows remains safe with original conservative CanUserSort policy. A safe subset in a mixed exceptional result does not regain unit sorting until a fresh result screen, while other columns remain sortable; explain all-data policy rather than falsely claim dynamic re-enable. No sorting by text conditions. Smoke invocation exists at RunSmoke line2126. Smoke validates Binding expression display through TextBlock and flag toggles, not actual user sort/filter clicks or physical pixels.

Concerns to fix rather than silently change:
1. Existing DisplayValue formatter preserves decimal's original scale in N+scale, passes null as blank. V1 unconditional PerQuantityYen uses different normalized #,##0.### formatting (trailing zeros dropped) and null becomes —. Numerically identical for representable values, yet contrary to existing normal grid display policy. Use the existing formatter directly for successful guarded decimal quotient; retain blank null unless explicitly selecting a new intentional “not held” marker. Tests should compare nontrivial source scale and null with the established formatter, not assume normalized invariant output. It is appropriate to display explicit precision/range text for exceptions only.
2. BindOrdinaryUnits prevalidation short-circuits division with YenCost>0. It fails to check overflow of a negative ratio, or negative nonzero cost rounded to zero, and could leave the unsafe numeric getter enabled. Negative direct inputs are forbidden by Core, but preexisting partial-sale arithmetic with individually rounded decimal operations can theoretically create negative residual: Fraction model source q=.6, y=1e-28, sell=.55, product rounds to 1e-28 and division by .6 rounds to 2e-28, remaining y=-1e-28. This is not CLR evidence. Independent of domain validation, unconditionally evaluate ratio when quantity !=0 in the try; guard any nonzero cost becoming zero, any sign of OverflowException. Synthetic negative extreme DTO is enough to exercise this helper guard, not evidence that actual user data are valid. Existing calculation residual issue is separate and may merit isolated actual CLR regression; no calculation policy change by UI patch.

C#/WPF compile, binding runtime and sorting interactions NOT_RUN; no Windows or repo action performed. Frozen prior f0da native request remains separate.

## V3 final re-review: LIMITED_REVIEWED (supersedes V1 HOLD for static UI scope)

Exact revised patch candidate-v3.patch SHA256 adf6e1e4e4364f31d04529dc9b14b1e45a75693e60d92d2554c408e4b91e8f0e, independently reconstructed 11,836 bytes identical. Final App blob pins:
- DetailGridLayout.cs a419411ff2e6af81d4a036a1389583b0593e82f5
- Program.cs e096bb7dfeabf75e59f5547a5a715944116734e3
- CurrencyDetailSmoke.cs c69cec47b2fc8b1be48af8215013e8be7346c16e

Both V1 objections corrected:
- Guarded quotient on same decimal operands; normal cases use the original DisplayValue.Convert(..., true, ...) including grouping and actual decimal scale, zero quantity uses prior blank. No representable numeric formatting change.
- All nonzero cost underflow and all signed overflow handled in both converter and pre-sort scan. Positive and negative extremes disable numeric sort instead of sorting warning text. For empty or true-zero balance, numeric path remains safe.
- Smoke now includes positive/negative underflow and overflow, normal negative signed scale, normal positive scale, blank position, normal fractional amount, no-sort guard for each negative case, and rebind normal-source sort availability. Existing currency, source, font and MinWidth checks stay. Tests are assertions in actual WPF RunSmoke entry, not completed execution.
- No other source changes. Full-original-results sorting guard unchanged; filtered safe subsets of mixed results conservatively remain disabled while other columns retain sorting. This avoids introducing unsafe UnitCost calls on filter reset. Runtime WPF binding/sort and physical display remain NOT_RUN.
- Prospective separate Core risk: rational-model partial-sale rounding example above is not a confirmed CLR defect and no calculation behavior is modified here. Likewise existing report-only PerQuantityYen helper still positive-only for underflow, which is a distinct follow-up. Neither is a reason to claim tax-ready product or merge into frozen f0da handoff.

V3 final independent outcome: LIMITED_REVIEWED for static WPF presentation and sort admission. No native test, PC/Runner, CI, repo write, or fee invoked.
