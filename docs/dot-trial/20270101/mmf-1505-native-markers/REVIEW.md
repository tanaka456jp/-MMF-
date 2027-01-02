# 2027-01-01 15:05 JST — Native ordinary source marker alignment

## Fixed inputs / scope
- Dedicated commit eeb717f48f1af56d09acfc398c3c3871fda1d49c; cumulative detached product 216a1a433a59ea78613fb2e7ab206047e415ae1f. PR4 remains draft, main715435d; no branch write.
- NativeCalculation base dedicated `12b5eac7a00cddc250a37e2947070867a59f5c65` / formal `2a7a71c3f2a9555c555ac40042eaa9bff4f67b07`. Their upstream Reconcile and InventoryChain are quantity/source-coverage checks; they do not interpret OriginalAmount/Note.
- Selected ordinary native trade with positive settled consideration and exact stock quantity chain may nonetheless identify a nonordinary movement in the original remark/amount field. NativeCalculation accepted markers only present in OriginalAmount except existing formal correction subset, ignored explicit お預り/お引出し in Note, and removed 利金・分配金等からの振替 even on ordinary buy/sale. TransferBalanceEvidence already verifies both fields, removes that specific phrase only for 再投資/累投, then calls NativeCalculation. The native direct preparation thus had a weaker admission boundary than the existing transfer review for the identical source.
- This is a classification-eligibility defect, not an inference of transaction nature or tax disposition. A source marked 買付 or 売付 and the transfer phrase receives HOLD/manual confirmation; a legitimate reinvestment explicitly marked 再投資/累投 retains the existing exact phrase exception. A legacy non-native `買付` fixture with that phrase is unchanged; the legacy reader is not altered.

## Candidate
Only two product paths per lane:
| Path | Dedicated blob | Detached formal blob |
|---|---|---|
| desktop/Mmf.Core/NativeCalculation.cs | 14dbbb78d760d388dce04be7615a90f974e74528 | 4ba0e71500a2574b888b15db2ad7fd8a7a88b4b7 |
| desktop/Mmf.Core/TransferBalanceEvidence.cs | 45e3f7f65ac2b466eb54ce2c8186e5885cc2f21c | daa04d00a0722c00e7929d84398c9558001cf7a9 |
| desktop/Mmf.Tests/NativeOrdinaryMarkerFixture.cs | f9fcb2878ecbe3337a81fc6a8bf4e7591f07faec | f9fcb2878ecbe3337a81fc6a8bf4e7591f07faec |
| desktop/Mmf.Tests/ManualFxReferenceReplayTests.cs (one-line test call) | e26d715d43fb78a5794b9769676fb0ae019dccc0 | 05f2c6ce315f66d32e27c6919fd034304aa68b6a |

TransferBalanceEvidence.SpecialMarker body is exactly unchanged; private becomes internal. NativeCalculation now invokes the existing policy on both source fields, keyed by normalized Kind.Reinvest. Existing formal correction aliases remain enforced through the same helper. Dedicated uses its existing narrower correction word list; no claim that unreconciled dedicated/formal differences are eliminated. No numerical, quantity, source discovery, foreign-product eligibility, unsupported account, FX, cost, authority, persistence, or transfer engine changes. Existing transfer workflow already rejects these markers, so its policy remains unchanged.

## Actual local execution
`lexical_matrix.py` (blob ba6b654ff67985e83d62d8c5ff5139018c8e7ca2) built and reopened two real synthetic XLSX workbooks (4 native worksheets each, inline string text verified, no formulas), 1,320 source rows, 2,640 holdings, 1,320 matching check records. It checks physical cell text, exact Fraction quantity/consideration bookkeeping for ordinary examples, independently preassigned expected lexical eligibility, and extracted old/new predicates from the exact source files. Primary 528 and alternate ordinary kind alias 792; currencies JPY/USD, both accounts, both marker fields, purchase/sale/reinvest, known forbidden words, combined conflicting text, benign text and exact known reinvestment phrase.

| Lane | Prior erroneous eligible now HOLD | Genuine model controls kept | Existing HOLD kept | New false admits/valid loss |
|---|---:|---:|---:|---:|
| Dedicated | 704 | 136 | 480 | 0/0 |
| Formal | 624 | 136 | 560 | 0/0 |

`LEXICAL_RESULT.json` blob ecf6219260406f08fea862dd477002d1550aa91b. These are actual physical XLSX and Python independent lexical/Fraction model checks, **not execution of C# / ClosedXML / native reader**. No inference from this result of real source correctness.

The prospective C# fixture builds 528 cases, executes actual NativeLedger.Read in memory and reopened saved XLSX, checks full quantity reconciliation; each candidate's Assess and Prepare outcomes; preserves transaction kind/account/quantity/confirmed source amounts for accepted controls; checks grouped selection cannot omit the bad security and NativeCalculation.Verify rejects a stored source whose marker was changed. Attached to an existing test entry only. C# compile/runtime, ClosedXML actual, Windows, Excel, all application/UI and real customer data: NOT_RUN. Independent review separate.

## Residuals / handoff
- Marker list is the existing explicitly recognized source token vocabulary, not general language understanding. New/invisible/ambiguous aliases and unstructured numeric source amount semantics are not certified. Do not infer unknown amounts, fees, authoritative acquisition cost or actual transfer from this lexical HOLD.
- Other ordinary history/legacy ingestion entrypoints may have independent rules; unchanged. No blanket claim that all paths are now consistent.
- Native non-null original text is established by normal NativeLedger.Read; malformed arbitrarily constructed/restored null fields remain outside this narrow model. No C# runtime validation and no actual customer sources.
- Foreign stock/bond product-specific independently documented routes remain separately scoped, unchanged. Filing authority and formal completion remain HOLD.
- No GitHub write, PC/Runner/Actions/Workflow, main, external delegation, fee operation, or private source accessed. Actual model/credit backend unsurfaced.
