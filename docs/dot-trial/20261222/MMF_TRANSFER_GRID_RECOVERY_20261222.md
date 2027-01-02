# MMF transfer reconstruction and details grid candidate, restored 2026-12-22
## Fixed basis and recovery

The complete, previously independently reviewed, retained patch was recovered byte-for-byte. Basis `b5fa894440f73466857096b51514a1ec754653e8` is two commits ahead of `e6e661609f5064b7276156ea2826e6d7a32030c4` (behind 0). The report change is preserved exactly: `desktop/Mmf.Core/ReferenceReports.cs` blob `870e3a3f3e19beab49e5606bf3ce90897a63de0a`. The b5fa894 test source blob is the input for the recovered C# test additions, not replaced with e6e6616.

Cumulative reviewed patch 90,583 bytes SHA256 `c1a4ff65b21a4c82316005a81fb08b41489922877ff153724e493bcafd09c7ba`. Recovered candidate and independent reconstruction all eleven source/test blobs byte-identical. Prior zero-fuzz replay, whitespace check and independent review recorded. Rechecked 10/10 Linux structural tests during recovery. No new unreviewed product development. Earlier uncertain GitHub write was not blindly repeated; final tree is distinct with reviewed final 11-file scope and this evidence.

## Meaning and boundaries

Account-level balance difference after proven ordinary trades provides a **candidate date interval**, not a confirmed transfer date, quantity allocation or filing basis. Independent three-source JPY-only provisional entry requires actual dated evidence and conserves units and basis; neutral movements and foreign-currency entries hold before opening input, and source proof remains required. The draft is reference-only and not persistent or adopted for tax filing. Input changes cannot masquerade as current proof. Ordinary trades, stock split and external custody movements must not be silently interpreted as account transfer.

Common table layout handles 44 existing uses; sized columns, horizontal scrolling, number formatting preserving decimal precision, bounded tab viewport, review list all intervals and fixed exit action. This is source/structural review only, not real WPF/Windows layout, actual resizing/drag or 1366x768/150% acceptance.

## Full fixed product/test blobs

- desktop/Mmf.App/DetailGridLayout.cs: 89a2cc2715ff4f4a0b0bca7d155918506479678e
- desktop/Mmf.App/DetailGridSmoke.cs: 526c5b5072caeb3fe6005048520aa74b54dd4082
- desktop/Mmf.App/ManualTransferDraftDialog.cs: 5957bae0cd0f9bf80575ceffb16ce77ba4bde57b
- desktop/Mmf.App/Program.cs: 11b6e3c033b997d91bc419997b31708d3924090f
- desktop/Mmf.App/TransferBalanceDialog.cs: b87c947f48e6ad290cf3722b93043aa1af3c8d81
- desktop/Mmf.Core/ManualTransferDraft.cs: e753b23b0f0e45eb0a52daa41668659bbf4029c9
- desktop/Mmf.Core/TransferBalanceEvidence.cs: dfc2f1f7094577c5c9eb2e13cd8998706db211a7
- desktop/Mmf.Core/TransferReview.cs: dec2febefad6ca2fb5c2c481109564d67860ec66
- desktop/Mmf.Tests/Program.cs: 1aa22c7173b4352bd23abc8ca080fdb406f3645b
- desktop/parity/test_detail_grid_layout_contract.py: 39df8cdfbffd1249275c986cb81566aab0a3b91f
- desktop/parity/test_manual_draft_dialog_contract.py: 4e846369603bffbae27754d41de16d07159b9832

## Test and handoff
- Linux structural 10/10 PASS, independent D REVIEWED for scoped implementation and source safety only.
- New C# regression scenarios (previously reported 37) and full existing executable suite remain NOT_RUN at this checkpoint, not covered by structural Python checks. Existing net10.0 core/test console command: `dotnet run --project desktop/Mmf.Tests -c Release`; existing pinned NuGet package references; synthetic fixtures only. No claim from older Windows run 50975606449 for new source.
- Existing workflow tree `1d6aa32d265ac1e1fe999cf569366c679e0f86d9` unchanged. Windows WPF display/drag, Excel comparison, independent exam, actual customer-specific basis and filing approval NOT_RUN/HOLD. Next: fresh fixed SHA, approved existing synthetic C# path and separate Windows/Excel handoff; no duplicate or result-unknown run. No product EXE distribution or start on a user machine, main integration or formal delivery.
- No actual customer data, no Work/Codex external delegation, no credentials or additional charges. Internal GPT-6.2 Astra/Ultra requested for preceding independent review; actual backend and quota impact unconfirmed.
