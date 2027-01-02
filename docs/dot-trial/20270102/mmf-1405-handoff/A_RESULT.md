# Product-specific reference: actual selected ordinary source-page binding
Fixed dedicated 880c600e4d76847d590009f83959e10f19375fb6, cumulative formal c6f01f9cd15f0b9975fda9258014c0214f41a61d. All edited source/test bytes obtained from these GitHub refs and hashed locally before modification.

Input-only SingleEntryFillMatches previously inserted the proposed settlement citation into a protected text set and called ReadFill. Physical same-page spellings (e.g. 'Trades/10' or 'Trades / 010' when the selected original is Trades, 10) could pass the input check. Full formal Replay already had a stricter named-document/folio gate, and mixed replay already had broader same-source checks, so input-page validation was not aligned with replay. Dedicated sequential replay also lacked the exact formal ordinary full-page check.

Patch: transfer only the formal existing general CheckSequentialConfirmationPages/Folio helper and the ordinary-replay page-check call into dedicated. Both branch input-only SingleEntryFillMatches now invokes the same helper for its own row before attempting ReadFill. Actual ordinary source and physical folio are used; same named doc requires an identifiable different positive numeric folio. Existing scope/owner/currency/quantity/amount checks, all basis computations and filing restrictions unchanged. Formal existing full-replay guard unchanged. No other formal changes transferred. Input-only preflight now rejects the current row's self-confirmation alias; across-other-row collisions in preflight are still caught by full replay rather than certified at input-only. This is not independently authenticated source custody or document identity.

Exact candidates:
- dedicated desktop/Mmf.Core/FxProductPeriodReplay.cs old5e2de9caf1bfefc8fc53260a4f0a4f7486018bf0 ->3953df9732531ffdb7e7b1401104c292d2289d97
- dedicated desktop/Mmf.Tests/FxProductPeriodTests.cs old5507904dce3a2894181353e657761da822fb9c52 ->43c68da1b7534c05a4ee69a9d5de43bfbd57f74e
- dedicated desktop/Mmf.Core/FxSingleTransferIntake.cs oldf8ae6169f3f54dab29826f5bf09c58f24498a9ac ->0b741a4d4fdf7c60f5491718d06a23f1baf913a9
- dedicated desktop/Mmf.Tests/FxMultipleTransferIntakeTests.cs old76cb85aa636cf4e5cc6e633414257628dccc2ca6 ->61dda1206042ea9311cbce7c419fbcefd7cb943c
- formal desktop/Mmf.Core/FxSingleTransferIntake.cs old0e4f02e6679fcf05d64d0928164ea55169336d5c ->ace56d41af475656aa71ad207f8309c19ecbc6de
- formal desktop/Mmf.Tests/FxMultipleTransferIntakeTests.cs oldc0b52b0696edfeeb8e84023fe63f943fb0933f3c ->91c05ef5a1120d2cbc8fdbcb0031c0f78ce5d363

Python source-contract model probe.py (MODEL.json): preflight 294, prior195 false admission ->0;54 normal and45 prior rejected remain. Dedicated sequential 384, prior320->0;64 positive retained. Models explicit visible ASCII/CJK width/space and canonical numeric folios; not actual CLR execution, corpus authenticity or arbitrary aliases. Added tests run via existing FxProductPeriodTests / FxMultipleTransferIntakeTests (no additional central hook). Both share/bond loops use fictional inputs. CLR/.NET/csc/mcs not present; the C# regression source is NOT_RUN. No PC/Runner/Actions/remote writes/customer data or paid service.
