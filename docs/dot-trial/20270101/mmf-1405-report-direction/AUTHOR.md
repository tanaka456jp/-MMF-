# A4 report visible text direction boundary (2027-01-01 14:05 JST)

Pinned dedicated 5a2c3ce5c5519709dff9107be60c97af4741fb2a and detached cumulative 7c170745036effba8775a02face4db7fa7c3327a. Fixed ReferenceReports.cs 4b6d649cb1a29d8a440fe8d4e5c83908738b58b2 / dd59eb03fe598ac03547df55473eec69548dab50. Fixed WPF ReportPrint.cs 0c9a3324ad8e8aabe3bddbfc92d7d3a4a4949ae1 / 4ae765f6071a43dca7a81c9e9501bd07b1f35ccc. Exact source hashes verified from connector.

## Concrete issue
The ordinary report pipeline checks shape/amount metadata on the cumulative branch but neither branch rejects explicit Unicode bidi formatting characters in source-supplied identity/evidence text. Native reader Required/Text use GetString().Trim(), so embedded format characters such as U+202E aren't removed by trimming and aren't C0/char.IsControl. A synthetic source cell's logical text SYN [RLO]12345[PDF] REF can render as SYN 54321 REF without any numerical/text integrity mismatch in the stored cell. This can reverse displayed identifiers or source numeric references, including page banners. Distinct from previously completed rich-amount formatting, visibility-mask, no-clobber or date-chain checks.

Actual generated XLSX, exact readback literal text and no formulas, A4/4-column/merged banners. Actual Pillow RAQM/Noto Sans CJK JP rendering of the read-back cell has the same SHA-256 pixels as reversed plain text a9e67078a0a0f4c993e09bfe72b12492e586d0ff3096c3af1da5b792afbf505a, differs from plain intended text e96a293238f4a829b7858f8379dc7e1614aa6f39caaa59ae661b415b54a30c12. Synthetic local raster/PDF comparison is not proof of exact Excel or WPF renderer. Actual offline LibreOffice XLSX→PDF attempt timed out after 30 seconds; no completed LibreOffice PDF accepted. No C#/Windows execution.

## Narrow final V1 boundary
Before either Excel export or WPF document creation check all visible report fields: customer, period, mode; heading, security, currency, scope, headers and rows. Exact 12 Unicode Bidi_Control codepoints only: U+061C, U+200E/U+200F, U+202A–U+202E, U+2066–U+2069. Refuse with fixed Japanese message; never strip, reorder, truncate, normalize, guess or overwrite original. Natural Arabic/Hebrew, ordinary Japanese/Latin, combining marks, non-bidi joiners, LF/CRLF and exact numeric strings unchanged. Existing shape, currency rich amount, source, number, A4 layout, page count, authority, staging and no-overwrite gates remain unchanged. No claim about all visible bidi/natural RTL layout, other Unicode formats, source identity authenticity or actual print legibility.

Dedicated: PopulateExcel and ReportPrint.Create use same shared ValidateDirectionalText. Cumulative: existing ValidateRenderLayout calls same before all page processing, existing renderer invocations unchanged. No new dependency, workflow, runner or external service.

## Exact candidate paths
Dedicated:
- dedicated-v1/desktop/Mmf.Core/ReferenceReports.cs 2bb6918500b6af34548ae0ff31477859c66f1469
- dedicated-v1/desktop/Mmf.App/ReportPrint.cs 6370e38faa317782eb14587fbd343b5a5385fc7e
- dedicated-v1/desktop/Mmf.Tests/CustomerUnitReportFixture.cs 779b47f2a8661b19874ce19c0640f577482da869

Cumulative:
- formal-v1/desktop/Mmf.Core/ReferenceReports.cs 88b1cd8d62e30dda56c5312241ef4d2147f33bf4
- formal-v1/desktop/Mmf.Tests/CustomerUnitReportFixture.cs 779b47f2a8661b19874ce19c0640f577482da869
- WPF existing fixed 4ae765f6071a43dca7a81c9e9501bd07b1f35ccc unchanged.

Only intentional paths above. Existing Program hook CustomerUnitReportFixture.Run at fixed dedicated 77e8fb6526ebd0acdd371edc818fd45e54eea0bb and cumulative ae95354a7f2d8e3c7023e1b46cb206cc6b5d9466 verified; no Program changes.

## Executed vs prospective
Actual physical XLSX 227 sheets, 2,724 exact cell checks, no formula cells. Independent narrow text-gate reference model: 12 explicit controls ×9 visible field positions plus two paired/unclosed controls =110 old shape-only admits →0; normal13×9=117 preserved. Actual RAQM raster pixels above. Local direction_matrix.py 15c13e82f2cbf0143c1fdb0844dbd2f418145528; direction-matrix.json ad13be373451a2dc4cbd326ac751eab591efbe4a; physical render/direction-matrix.xlsx 90e63ad93736fe7b3cba5eea6b9c130e18700882; local raster comparison PNG 9318669bd8f3432a65c4962064403f0281f9a66e and raster PDF 87a11c39c8ec1ef0fe3f2bbf0d8f752c1a627602. All synthetic.

Prospective existing C# fixture adds 108 invalid field conditions with shared-gate and exact WriteExcel empty-stream checks, 11 normal text readback/amount preservation controls; CLR/ClosedXML, WPF, actual Windows/Excel PDF and user data acceptance NOT_RUN. Backend/usage effect unverified, no additional-fee or external operation, Github/PC/Runner/Actions not invoked. Next independent review and fixed-SHA Windows acceptance required.
