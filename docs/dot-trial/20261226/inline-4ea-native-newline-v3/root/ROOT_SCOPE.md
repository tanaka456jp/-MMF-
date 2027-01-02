# 4ea8022 failure investigation and exact review handoff
Latest official separate renderer 4ea80229ab5136f14d34aee5ba626fd4586f285a,
last approved Run51862946203 3/4, core failed at Program L1871. No first
failed cell or exception logged; no retry. Dedicated parent604d3009 remains
different product line. Official owner has not been asked to approve anything
new; this is review-only isolated patch handoff, not a branch merge.

A traced pinned ClosedXML package 0.105.1 exact source tag b4ebe47b:
rich shared string reload uses FixNewLines -> Environment.NewLine, unlike this
exporter's plain shared string path. Fixed InlineReportAmount uses LF.
That is a deterministic representation mismatch on Windows for nonempty
foreign section, likely synthetic summary B7 "(0)\n0" vs CRLF, not proof of
first failure in actual old Run. V3 only expects host separator in
known rich monetary metadata cells, requires exact logical model text,
one/two ordered rich runs, 8pt normal upper parenthesized foreign and 11pt
bold lower yen, wrap/right/center/no-shrink. No trimming/general normalization,
all plain rows/headers/A4/no formula and full comparison preserved. Fixed
synthetic native fixture checks XML line boundaries, stored/restored text and
font, zero/missing and ordinary literal string. C#/.NET not available in cloud,
Windows/Excel/PDF/WPF native NOT_RUN. PublicFxIntegration duplicate Workbook
had same raw compare, V3 routes all three reports through guarded OfflineAudit
without changing the existing independent amount/date/calculation assertions.

Root found two later checks in Program L2103–4 after the failed step: summary
C12 is now gain, both account units belong B10/C10; D7 (not B7) now includes
source row and override. Fix exact cell+label/values, no-formula and exact
source/rate lines, keep A4/count and original evidence. No weakening.

Root actual openpyxl3.1.5 synthetic XLSX roundtrip: original parity checker
accepted six wrong styles (9/11, 8/12, foreign bold, yen not bold, yen-only wrong
size or bold). Candidate strict exact points/style prevents six errors, all four
valid controls preserved; new10/10 subcases, existing11/11 separately ran
against new helper; 2 unittest methods PASS. D independent actual 78 synthetic
cells 3 valid/75 invalid. Not actual ClosedXML generated output or Excel display.

B optional signed display candidate 72a8539c on the new 4-column renderer
changes only >0 to !=0 for zero-rounded nonzero basis; model15/15 with
3 previously false zero corrected, 12 normal/edge controls unchanged. No change
to numeric calculation, balances, tax, FX rules, lower/upper styling.
Synthetic negative residue from decimal arithmetic is NOT correct tax basis.
C# tests new not executed; retain independent numeric validation.

## Final exact handoff choices
Fixed source 4ea..., official tree06d3aa18, 493 blobs. Use one candidate
only, after latest SHA and new approval for actual Windows testing:
- preferred narrow V3 six paths direct patch FOCUSED_V3_6.patch (aade67fa),
  tree d1a272ede2f194fe5e40aefce6f5123893ff7b93, 495 blobs.
- optional V3 + signed display seven paths direct OPTIONAL_SIGNED_V3_7.patch
  (6543336b), tree db959a67a87b84125e9dc5dd9c7a7522b4b656df, 495 blobs.
CANDIDATE_PINS_V3.json gives every previous/new blob; cold direct apply
each exact. Older V2 5/6 path records are superseded by V3 for handoff,
not an additional candidate to test; preserved for review lineage.
No product branch ref or actual candidate commit, no Workflow/PC/Runner,
main/official merge, real data, formal delivery, external delegation or
new charges. Actual new compiled/native acceptance remains HOLD.
