# Report row arithmetic and customer-code round-trip boundary
2026-12-28 JST, dedicated parent b99290e9089a2462716a25781ebbf323ebac08a0. Official latest61ece1c1f547b08d4a92c67860d1cf63d7eea380 separate project chat fixed old B7→D7; new approval/run not yet observed, prior Run52219053687 3/4 FAIL. No new trial, no prior approval reuse. Earlier candidate8602780 includes stronger row assertions. Product improvements below only dedicated branch; formal renderer/store sources may differ, no mass transplant.

## Rounded report arithmetic
BuildComparison prior account/row/date/quantity/closing guard did not ensure each row's monetary values, missing sale gain/cost fields silently aggregated zero, or explicit original yen. V2 checks existing VbaBasis numeric domain, known explicit Trade.Yen else JPY ForeignAmount, marked converted pre-round exactly, sale unit and gain, cost and post-sale repriced remaining quantity, buy/reinvestment no sale fields, row closing values. Preserves existing VBA calculation and rounded residual (100/3 ->34, remaining68 rather than66), actual carry and valid later settlement. No attempt to infer absent FX source, no tax law or evidence authenticity claim; arithmetic only. Native fixtures existing Program call, A actual Python Fraction 34 rule/profile combinations 2,448 normal retained, 8,976 altered legacy accepted -> rejected (11,424 total model). C# Windows/Excel native NOT_RUN.

## Customer code conversion
Before JSON capture, WorkSnapshot.Customer validates well-formed UTF16 code units, preserves existing trim and all valid Unicode spelling including Japanese, emoji, combining and explicit replacement char. Each ordinary/External/Internal Save verifies source canonical customer before serialization so an invalid surrogate cannot silently be replaced by JSON/provider and reclassified as another code. Existing post-capture replay remains. Existing special annual APIs call Customer before persistence, no change. 21 native synthetic malformed-Save cases added across three stores; no actual CLR/SQLite fixture execution. Root CPython strict-decoder oracle4,680 code-unit combinations: 584 well-formed unchanged,4,096 invalid; source invocation ordering3/3. No real customer records or cross-scope access. No claims about whole DTO source authenticity or all string fields.

## Pins
desktop/Mmf.Core/WorkStore.cs 371bc49974cb2df1e7948dc33dffaab86f6489be
desktop/Mmf.Core/ExternalStore.cs 521a51f442739037a19a884f53d6e7446553a051
desktop/Mmf.Core/InternalStore.cs 73afcde37a82fa23b5a96769666735179ab769b4
desktop/Mmf.Tests/WorkStoreCaptureFixture.cs 4d4fc3025fc6a7d955c879ac85b4b0251466f698
desktop/Mmf.Core/ReferenceReports.cs f3f254cf461a3219cd7a0217c80ca108f7f1aac8
desktop/Mmf.Tests/ComparisonReportBindingFixture.cs 842ad8ba7364c3066592f049bae0f7e0698911f7
Internal A/D review requested 6.2 Astra Ultra, actual backend/shared usage unverified. No external delegation, extra charges or Runner. No pass claims for actual WPF/Windows/Excel/real records/filing. Next: exact formal latest separate candidate and Run only, no duplicate, continue product improvements independent.

Independent D actual CPython Decimal ceiling vs rational oracle13,200 sale/repriced remainder conditions (all partial/full sales across qty1–10,yen1–40,quote1/100/10000,scale1/100), exact. D UTF16 adjacency vs strict decoder/re-encode30,940 combinations,4,339 preserved,26,601 malformed rejected, source three Saves pre-capture exact. Both LIMITED_REVIEWED. Different marked raw equal-rounded values or omitted markup cannot establish actual rate; no FX authenticity. A fixture and source pins verified. Native CLR/SQLite/ClosedXML/WPF/Windows NOT_RUN.
