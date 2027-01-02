# Fixed MMF synthetic C# regression on PC② (2026-12-22)

## Test candidate and scope

Product/test fixed SHA `1b5f95c769be00a6c73b174f65115866a85cb4f0`, parent report candidate `b5fa894440f73466857096b51514a1ec754653e8`, exact tree `8b2faea52c2b6deb7b968dc68e26f9971331294f`. The prior restore and source review is [recorded here](https://github.com/tanaka456jp/-MMF-/blob/1b5f95c769be00a6c73b174f65115866a85cb4f0/docs/dot-trial/20261222/MMF_TRANSFER_GRID_RECOVERY_20261222.md).

The owner specifically approved the isolated synthetic C# trial on PC② and official NuGet restoration for missing fixed dependencies. Existing x64 SDK 10.0.401, existing machine settings and Runner left unchanged. A new single-use D-drive work folder; source, temporary files and package/HTTP caches confined to this run. No actual customer files, no product application EXE launch, no WPF/Excel acceptance, no Actions dispatch, no additional paid service or external AI delegation.

53/53 source file Git blob hashes matched the exact fixed tree before running and after completion. Source package SHA256 `b92728d4ec763987284b367085e8fe37301e8e548e276ed98bad700c0c102623`; independently assembled source manifest SHA256 `0cd5f612df0ff42d8eeed3d5691f0b140cb5f8ecaa2cad8732e8d7681ae49a05`.

## Verified execution

| Step | Status | Measured elapsed |
| --- | --- | ---: |
| Fixed version / official-only NuGet restore | PASS, exit 0 | 11.628 sec |
| .NET Release build, existing console test project | PASS, exit 0; errors 0 | 12.513 sec |
| Synthetic C# regression (one execution, no build or restore repeated) | PASS, exit 0 | 18.885 sec |
| Native SQLite runtime | PASS, 3.53.3 | Included |
| Synthetic end-to-end marker | MMF_SYNTHETIC_END_TO_END=PASS | Included |

PC② log UTC: restore 10:41:55.841726→10:42:07.469970, build 10:42:43.617920→10:42:56.131294, test 10:42:56.136751→10:43:15.021397. These are the execution machine's recorded clock values that correspond to the 19:41–19:43 Japan-time window. Elapsed durations above use monotonic measurement. One known successful run; no automatic retry.

Total **813 PASS judgment lines**, not 813 independent scenarios:
- **37/37** previously unexecuted account balance/transfer reconstruction and explicit transfer consistency judgment lines (log ordinal 190–226, 37 distinct assertion names).
- 98 additional manual-source provisional registration PASS lines (ordinal 227–324, 60 distinct names including repeated parameter cases).
- 678 other existing PASS lines. The four existing report digit grouping judgments all passed.
- Total new-area judgment lines 135, 97 distinct names. No test weakened or removed. Final SQLite startup guard PASS.

Compiler warnings 3, all previously existing in the fixed basis:
- NativeLedger.cs:103 CS8629 (original blob unchanged).
- Mmf.Tests/Program.cs:829 and :833 CS8602 (identical source lines from b5fa894:660 and :664).
No build errors. Do not call the build warning-free.

Execution log SHA256:
- tests: `65dfcaf4b1882819678c53a5f45b21efc619e0d4fb915c8610d0229afc8f90d5`
- build: `e0a91e8a66991f95a6eac36ed33693e42ecbf5fe58a0c213f78e3ce444146211`
- restore: `405322ebddd4a7a81d6a2b90a5eee6b63ad18277604c01aee140a0b433fffbce`
- normalized 813 PASS lines (UTF-8 LF including terminal LF): `4395cd06fad73bc4e81ed481cf3fd6ddf5efa31972afd72c1a6cad1816ddf08c`
- non-sensitive local receipt: `6063394e4c98208b9f9c3a0eec0a8df18ecf7e2714cc3c6b9bae3671e00f28f5`

Official NuGet-only resolved graph, 15 packages; six validated cached copies in the isolated cache, nine missing dependencies restored. System.Memory was pruned by the existing .NET 10 SDK, not silently substituted. Four direct fixed package versions unchanged:
ClosedXML 0.105.1; ClosedXML.Parser 2.0.0; DocumentFormat.OpenXml 3.1.1; DocumentFormat.OpenXml.Framework 3.1.1; ExcelDataReader 3.7.0; ExcelNumberFormat 1.1.0; Microsoft.Data.Sqlite 10.0.0; Microsoft.Data.Sqlite.Core 10.0.0; RBush.Signed 4.0.0; SixLabors.Fonts 1.0.0; SQLitePCLRaw.bundle_e_sqlite3 2.1.11; SQLitePCLRaw.core 2.1.11; SQLitePCLRaw.provider.e_sqlite3 2.1.11; SQLitePCLRaw.lib.e_sqlite3 3.53.3; System.IO.Packaging 8.0.1. Restore and warning/security checks not bypassed.

## Independent Windows handoff

Draft PR #4; tested source SHA above, not a later evidence-only commit or any previous run. The existing `.github/workflows/mmf-desktop.yml` workflow includes the existing WPF navigation `--smoke` entry, which invokes the new production grid factory in normal and tabbed compact layouts, verifies scrollbars, headers, preserved decimal text and column resize capability. Existing WPF fixed document/XPS and published smoke must still be assessed through the independently approved isolated route. Actual 1366x768 at 150% display, user interaction, all screen/column readability, Excel comparison, actual source data and formal acceptance remain NOT_RUN/HOLD. The provisional transfer draft remains reference-only and nonpersistent; missing source evidence cannot establish tax filing basis. No workflow change, no runner launch, no main or formal branch integration, no release/distribution. Approval and existing pass criteria remain unchanged.

Authorization was for this completed isolated C# run only; do not rerun it or treat it as Windows desktop/Excel acceptance. Internal GPT-6.2 Astra/Ultra requested, actual backend and quota usage unconfirmed.
