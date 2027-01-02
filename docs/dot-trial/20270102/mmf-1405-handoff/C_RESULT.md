# Excel and print report structure parity — 2027-01-02 14:05 slot

Fixed bases: dedicated 880c600e4d76847d590009f83959e10f19375fb6 and cumulative formal detached c6f01f9cd15f0b9975fda9258014c0214f41a61d. GitHub reader verified exact ReferenceReports.cs / ReportPrint.cs blobs 4b6d649c / 0c9a3324 (dedicated), 8ea64936 / 4ae765f6 (formal). The copied inputs match.

## Defect and exact scope

In ReportPrint.Create, header and each data row independently called ColumnWidths(values.Length); supported width 2/3/4 therefore did not ensure matching columns. A malformed two-column body under a three-column header could be presented shifted. It consulted Amounts only by traversed row/column keys; out-of-range/negative metadata was ignored rather than rejected. A zero or over-500 page book also bypassed the Excel structural count contract. Excel's PopulateExcel already rejected these malformed structures. This is a malformed ReportBook entry-point defect, not evidence that normal report builders currently produce them.

ValidateStructure now runs before workbook allocation and FixedDocument allocation at both renderer entry points. Count, supported header widths, equal row widths and all existing rich metadata's exact coordinate/text correspondence are enforced. Existing Excel defensive checks, A4 height limits, currency display and value formatting, tax arithmetic, UI interaction, staged file/custody rules, report headers and widths remain unchanged. The gate neither requires nonexistent metadata for ordinary cells nor adds a financial value.

## Verification

Synthetic source predicate model matching old C# branches: each lane 370 books over header and row widths, metadata coordinates including negative/unused/mismatch, and 0/1/500/501 pages with late ambiguous page. 276 prior print-only structural admissions now rejected, 26 old valid in both retained, 68 prior both rejected retained. This is a bounded model, not actual WPF or CLR execution, and does not claim all 276 can be produced by current builders or would survive native layout/device constraints. Exact source assertions check that both renderer calls reach the gate before allocation. No native dotnet/compiler available.

Actual independent model OOXML files written and reopened using openpyxl: 3 synthetic worksheets per lane, headers/row widths 2/3/4, rich literal upper parenthetical foreign 8pt and lower bold yen 11pt, exact decimal text retained and no formula. These files are NOT ClosedXML or WPF product outputs.

Added ReportStructureFixture tests for invalid page count, out-of-range metadata, mismatch, wrong row widths, late malformed page; invalid Excel destination remains empty; normal real product ClosedXML three-page check and maximum 500-page structural check. C# fixture not run here. Native .NET/WPF/Excel/PDF/XPS/Windows and formal acceptance NOT_RUN/HOLD; no new Runner, costs, customer data, official release, or remote updates. Gate checks structure, not underlying source authenticity, semantic validity, mutable concurrent ReportBook modifications, printer/preview actual display, or absence of metadata that was never supplied.

Files in lane paths:
- desktop/Mmf.Core/ReferenceReports.cs f826c466a294375abd0f0eb0a01d121db09a41bb / 6611b589660ffa68c7909d096c1d80670d750441
- desktop/Mmf.App/ReportPrint.cs 0492c3dab8238f65f208306b41885032773f83cf / 7585af0d4f35acf05eafd062e108e83abcdba85f
- desktop/Mmf.Tests/Program.cs 54fb0a6d43451a4a07aaa444f177333609fdb226 / 32fb9b7af27205334dc31a7b29457a232bee035e (one hook)
- desktop/Mmf.Tests/ReportStructureFixture.cs 9981262e9a6569c69d44b886fa6f90e15f0b6bbc (common)

