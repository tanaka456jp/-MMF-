# MMF C# 独立Windows引き渡し候補（設計のみ、2026-12-25）
## 何が合格済みか
- 対象: tanaka456jp/-MMF-。製品候補 e7ed37a7ef12ee033c66efdd7b8029cb077ff755。独立試験用コミットは未作成。製品・試験・ワークフロー版の区別を維持。
- 比較元製品 b4fec5f1b3a36d526deb017625457585132aad07。隔離側 06a29ca8d31c2390d99a87d1a26336daa51dda56。証跡 https://github.com/tanaka456jp/-MMF-/actions/runs/51579765046 attempt 1。該当旧製品でのみ4ジョブ合格（core-and-build 159418627051 / fixture 159418627527 / excel 159419228126 / pdf-structure 159420730214）。新候補は NOT_RUN。旧試験を改めて起動しない。
## 不活性のWorkflow候補（今回の実行・設定変更・ブランチ作成なし）
既存ファイル .github/workflows/mmf-isolated-integration.yml の旧Git blob a46cc5fd1f127cfe7d5e1efbacd0305d33c6349d は固定refから再取得し独立にgit hash-object照合済み。隣の PROPOSED_NATIVE_4JOBS.yml.txt はBlob a90052ccc3f7f97bac632a9254ca305fb59d4f64 / SHA256 222d75017d3892fbd3c83faa7c7abdef18e94a170437fd6b10eff05657986edb。二つの置換だけ：
1. 旧製品の完全SHA → 新製品の完全SHA（4ジョブのcheckout/HEAD検査、ログ、ビルドマニフェスト）。
2. 旧隔離ブランチ test/mmf-guided-caption-20261224 → test/mmf-native-e7ed37a7-20261225（push対象とjobのifを一括更新）。
旧ワークフローのnameはそのままなので表示名だけで判定しない。旧来のVBA基準 be4764c1673823c28abbee95ff6a2eb6b1a22d35、限定push path、contents:read、persist-credentials:false、Excelの変数MMF_EXCEL_RUNNER_ENABLED==true、ラベル[self-hosted,Windows,mmf-excel]、group mmf-excel-smoke/cancel-in-progress:false、4ジョブのneeds、タイムアウト、依存・成果物・保存期間は変更なし。pdf-structureはexcel成功に依存。dispatch/PR/scheduleトリガーなし。既存のアップロードは合成試験・プレビューの既定リストのみ。顧客資料、実額、実SQLite、Excel原本を持ち込まない。既存製品/main/正式開発ブランチは不変。Windows-latest×2とubuntu-latest×1はGitHub hostedであり、Self-hostedのみ、無料確定、実行許可済みとはしない。
## 新製品の15変更（旧製品からの製品/fixture変更のみ）
- desktop/Mmf.App: CurrencyDetailSmoke.cs 1df47005; DetailGridLayout.cs 00996de0; DetailGridSmoke.cs 99ecc06a; GuidedFxSingleDialog.cs 0f41d58e; GuidedFxSingleSmoke.cs a8f048f8; Program.cs 29609704。
- desktop/Mmf.Core: FxMixedProductPeriod.cs 363ce7f2; FxMultipleTransferIntake.cs cf5f6df5; FxProductPeriodReplay.cs 439b49b7; FxSingleTransferIntake.cs f8ae6169; NativeLedger.cs 9ff7722e; ReferenceReports.cs ff60e203。
- desktop/Mmf.Tests: FxMixedProductPeriodTests.cs e199cfcf; FxMultipleTransferIntakeTests.cs 76cb85aa; Program.cs 66724be0。短縮値は新製品コミットのblob参照（SHA固定元との併読用）。
## 実行前に確認した試験入口（本調査で新候補は未実行）
- core-and-build: dotnet run --project desktop/Mmf.Tests -c Release。新テスト Program→ManualFxReferenceReplayTests(379990e5)→FxProductPeriodTests(cc668c79)→FxMixedProductPeriodTests(e199cfcf)→FxMultipleTransferIntakeTests(76cb85aa)。日付区間外移管、DBアクセス前検査、複数移管・取消後の古い状態などを含む。Windows実SQLiteの合成監査、原本不変、税務受入 NOT_RUN を別に確認。
- WPF: Releaseビルド MmfDesktop.exe --smoke とself-contained公開物 --smoke は、いずれも固定したProgram.RunSmokeへ。GuidedFxSingleSmoke.Check、DetailGridSmoke.Checkの2モード、CheckYenPriority、CurrencyDetailSmoke.Ordinary/Transferを呼ぶ。円貨主表示・外貨副表示の変更対象4表を含む。--xps-smoke の構造検査は実プリンタ・人による視認合格ではない。
- fixture: 合成20行のC# VBA比較期待値と合成印刷用xlsxを生成。excel: 既存専用Runner上でreadiness→既存基準Excel/VBAの丸め比較→Excel PDF出力。pdf-structure: その生成PDFだけを検査。既存parity用20行を新規安全性fixture全件の実Excel検証とは扱わない。
## 一回限りの受け渡し条件
1. 実行主体1つをプロジェクトチャットと確認。対象固定SHA、候補blob、対象ブランチ、4ジョブ、費用・成果物既定、PC側安全条件を含む個別承認を照合。承認前は実行不可。古い試験/別SHAの承認は使用しない。
2. 承認直前とpush直前にGitHub正本で既存ref/PR/Actionsのqueued,in_progress,completed、Run attempt、審査票・他担当の予約を照合。Actionsのhead_shaは製品SHAでなく隔離側SHAにもなるので、同種branch/他branchのcheckout refと実ログも照合。過去または処理中の同一候補・同等範囲なら再送しない。不明・他担当作業中・Runner占有時はHOLD。既存Runner停止・設定変更は禁止。専用ブランチが既にあれば上書きせず再照合。一般push等によって他workflowも発火しないことを**新候補側全workflow**と実際のref作成/pushイベントで確認。対象以外の起動可能性、追加費用、PC条件不明はHOLD。空ブランチ作成でも動き得るので、別の無条件pushを行わない。
3. ここまで充足後にのみ製品SHAを親に隔離ref1つ、旧来パスの上記blobだけを変更したcommit1つ、重複しないpush1回を個別実行権者が実施。手動dispatch・再実行・Runキャンセル・main統合・配布は対象外。同じconcurrency群のpendingが他にある場合は押し込まない（cancel-in-progress:falseだけで他pending保護は保証されない）。
4. 実行時はイベントref・head_sha/親・変更一覧・workflow blob・各job checkout・4結論・run/attempt/job ID・専用Runner実名・native/VBA比較結果・生成PDF/XPS検査・artifactの出所を保存。SKIPPED/CANCELLED/対象違い/一部欠落は合格不可。不明な結果は再送せず原ログ回収。税務実務、申告用実データ、全画面の実視認、納品・配布承認は別。
