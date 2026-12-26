# 次期固定候補の独立実機試験依頼（起動許可ではない）
対象リポジトリ tanaka456jp/-MMF-、固定製品 b752869910dee69a2116cd07750fb626fc1dcaef。専用枝 dots/mmf-safe-integration-20261219、正式開発 feature/csharp-desktop-20261211 = 80073e50a824b42fc3c0c836fd3191666bce3f4a、main715435d13a22a0fb8dd4b8c2ab7e359e4a2b6697、既存PR4 Draft保持。
先行合格は固定2c099a90542f3dbd2b29c272ae6f928b2796c4f6、[Run 51512367326 attempt1](https://github.com/tanaka456jp/-MMF-/actions/runs/51512367326) 全4job成功。先行固定の再起動禁止。対象後続との差分は製品CustomerGeneralUnits.cs、RequestReference.cs、Tests/Program.cs、RequestReferenceChecks.csの4fileのみ（他はreview docs、Workflow変更なし、GitHub compare ahead3 behind0）。単一DB複数移管・型付きmanifestの未適用パッチをテストに混入しない。
新規固定実機の個別承認・既存Runner isolation/排他/費用条件と他担当起動済みテストがないことを確認し、承認された既存経路のみで実行する。作業者側が別試験枝/Workflow追加を必要と判断する場合は既存条件による個別承認が先。ドッツはWorkflow変更・起動・main/正式納品をしない。既存試験の合格基準を変更しない。
必須確認:
- 旧成功Workflowの4job構造（fixture/core and build Windows hosted、実Excel self-hosted mmf-excel、PDF structural Linux）と固定checkout検証を維持。run ID/attempt、全jobステップ、固定SHA、隔離枝の差分・ログ/成果物digestが揃わなければHOLD。
- RequestReferenceChecks.Run: actual .NET ZipArchive/JSON/FrozenSet、普通/UTF8 BOM、重複key/ZIP大小alias、空または空白GUID、source改行、bounded manifestの構造・原本SHAと不変性。元依頼ZIPの真正性ではない。
- WorkStore.AuditCustomerUnitInventory: ordinary/Internal/External/initial no-trade/sparse coverage、実際のnative raw/index名の区別、未照合・不足・自己一致だけのaccount check・重複・別code・選択名不一致は範囲確認扱いしない。通常帳票及び既存各回帰、円貨・外貨・数量・口座別の既存数値は維持。 
- WPF navigation smoke、原本保護/SQLite/合成 request roundtrip、XPS・Excel/VBA丸め・PDF構造/publish smoke一式。先行の実GUI画面問題は固定2c099a9で合格済みだが、この固定ではまだNOT_RUN。必要に応じ1366×768/150%画面の実機目視は別途承認/受入基準で確認。
- 不合格なら固定ログの原因・該当job/stepを返す。合格は固定候補と合成範囲のみ。実顧客原本、実金額、税務採用、正式配布、ユーザー操作性受入は別HOLD。実顧客情報をGitHub/CIへ送信しない。

返却形式: fixed_product_sha, isolated_workflow_sha, run_id, attempt, jobs[{id, name, conclusion, checkout_verified}], native/regression/log/artifact IDs, fail/NOT_RUN/HOLD, independent reviewer result. No blanket authority. Do not send to another chat automatically.
