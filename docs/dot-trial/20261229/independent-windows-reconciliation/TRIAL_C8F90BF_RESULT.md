# Owner-approved isolated retest c8f90bfb — actual result (2026-12-29 JST)

Fixed product c8f90bfb7174fa8610828ab2692fceca1e83697a, tree 404ea7446d9108d1de8bdeda02aaf74d1326f111. Test wrapper 23afc0eff384876db0fd26102c9abfd0d54b4761, test/mmf-native-c8f90bf-20261229. Single added workflow blob 4f759a2a6682620923a141f243bcde8551acdf50; no existing workflows or product paths changed. Run 52452412237 / attempt 1, completed failure, owner approval consumed, no retry. Before launch existing MMF-Excel runner Idle, label self-hosted Windows X64 mmf-excel and variable MMF_EXCEL_RUNNER_ENABLED=true; repository queued and in-progress zero. Public standard hosted runners and existing self-hosted runner; no new paid services. GitHub usage accounting not independently read.

- core-and-build job 162261482410 **FAIL**: exact MMF_FIXED_CANDIDATE marker. CS0117 from previous trial absent; C# reached actual tests. First failure: Unhandled exception. System.Exception: legacy numeric percentage/fraction style HOLD at 5 built-in 9. Column 3 style tests preceding this passed. Root cause not yet established; required investigation into legacy reader, ClosedXML format ID preservation and fixture construction.
- fixture 162261482827 **PASS** exact checkout; generated synthetic-print-workbook and synthetic-parity-values artifacts.
- excel 162261842339 **PASS** actual MMF-Excel; log MMF_VBA_CSHARP_PARITY=PASS and MMF_EXCEL_PDF_EXPORT=PASS, parity rows reported through 20.
- pdf-structure 162263080111 **PASS** PDF_PAGE_1 through PDF_PAGE_6; MMF_EXCEL_PDF_STRUCTURE=PASS.

Overall 3/4 jobs; product regression FAIL; later cases after exception NOT_RUN. No main merge, release, official PR change, customer data, external coding delegation or rerun. Separate newer cumulative candidate not authorized by this approval. Next: fix candidate based on actual log, independent review, local regression and obtain individual approval for next Windows run. Preserve all existing expected results.

Run https://github.com/tanaka456jp/-MMF-/actions/runs/52452412237
