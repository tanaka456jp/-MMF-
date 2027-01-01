# MMF 2027-01-01 14:05 JST – Guided stock/bond transfer correction route

Scope: independent UI behavior only, exact GitHub source read at dedicated
`5a2c3ce5c5519709dff9107be60c97af4741fb2a` and detached product
`7c170745036effba8775a02face4db7fa7c3327a`. Both trees' GuidedFxSingleDialog
and GuidedFxSingleSmoke blobs match 0f41d58ef75a5a2973564d72fc00e2ef0944d0c7
and a8f048f8787e4261c76a39c0fbd78aa0aafea5c5.

## Actual code deficiency and candidate
The existing verify handler can be pressed on any of five pages. A missing
transfer-specific original or unchecked attestation yields the same HOLD
message but never changes page. A malformed field in the distinct source
grids (up to 4096 ordinary rows) mentions the exact header and row label,
but the operator must search that field across pages, rows and horizontally
scrolling columns. Source-linked gate matrix: 124 wrong-page HOLD states
from 640 synthetic combinations. This is static/model reproduction, not
an actual Windows interaction.

V2 only adds local correction navigation:
- Missing original -> page ① existing pick button; original present but
  confirmation missing -> page ⑤ first unchecked existing checkbox.
- Existing T/N/D/ID/Unit local parser fault attaches exact Entry and
  column; scalar parser fault attaches exact existing TextBox. Source
  code/name mismatch routes to the corresponding existing identity cell.
  No input text copied into HOLD or logs.
- Before/after tab navigation and focus/layout, require unique page and
  exact visible+enabled target; before/after scroll require exact unique
  data-grid/row/reference/column, visible column, writable input and no live
  edit; current cell is checked. Selection only, no new edit or inferred
  value. Inactive window keyboard focus is not claimed. If navigation
  fails, the original HOLD and no result remain. Only a UI reveal is tried.
- Existing parser bodies, commit order, prerequisite gates, source replacement
  and source undo handling, result formatting, version/closed safety check,
  Core inputs, missing/conflicting evidence validation, DB read and
  no-filing/no-persistence authority all preserved. No changes outside
  two existing Mmf.App files.

Product final `candidate/desktop/Mmf.App/GuidedFxSingleDialog.cs`
0b5df8f3e44ed98ee1abcaa69153dd0905783c05.
Prospective native fixture `candidate/desktop/Mmf.App/GuidedFxSingleSmoke.cs`
c6a75a7ce2ace6a70fb1766b68bc7fd3713d4c8e.
Patch hashes 70c9ff6a0e0270ea4858ec67f4f73f0e3ad90446 /
e691b1185376ccee7cc31b392d85f0affc6e21c1.

## Executed locally
`evidence/check_navigation.py` 51152353e529a1c24c8c5687a85181ba2b70a22a,
`evidence/static.log` 596dbfce9c6e5179784008f0799d2e5cb2053a75.
Run python3 on the script; exact Git blob checks, unchanged old source
sections and parser sequence assertions, prior native smoke assertions
preserved. Synthetic state/coordinate models:
640 admission/gate combinations (admission unchanged; 80 missing source,
75 missing flags, 124 wrong-page), 69,748 potential grid coordinates,
7200 stale/duplicate/hidden/readonly/active-edit/column-boundary combinations
(25 admitted), 65,536 post-navigation/callback state combinations (8 allowed
by the model, 65,528 rejected). Counts are models, not executed WPF tests.

Prospective WPF --smoke adds existing missing-original action from wrong
tab, 12 exact grid routes in actually loaded synthetic UI, a quote input
fault, unknown fault, duplicate/lookalike row, hidden/disabled grid and
hidden column, synthetic tab callback drift, state nonmutation. Existing
fixture still tests compact layout, source replacement and result formatting.
No native CLR compiler/runtime in this environment; C#/WPF compile,
layout or keyboard focus, Windows/150% actual, actual source/DB, customer
acceptance are NOT_RUN. No GitHub write, PC/Runner/Actions, external
delegation, new fees or private customer material. Parent independent
review required before adoption.
