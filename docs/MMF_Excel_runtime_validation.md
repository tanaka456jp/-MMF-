# Windows Excel 検証手順（開発候補のみ）

本リポジトリは公開設定。業務データ・認証情報を持つ常用PCのRunnerを公開リポジトリへ接続しない。専用ラベルだけではセキュリティ境界にならない。隔離したテスト環境を準備できない場合は、Runnerを有効化せず、確認済みコミットを専用テストアカウントで手動検証する。

## ローカル代替

1. Draft PR #1 の検証対象SHAを確認し、専用テスト環境へチェックアウトする。
2. デスクトップ版Excelの起動、ライセンス、VBProjectへのアクセス許可を確認する。組織の設定・セキュリティ製品を回避しない。
3. リポジトリのルートから PowerShell で `& .\scripts\Test-MmfExcelReadiness.ps1` を実行する。MMF_EXCEL_PREFLIGHT=PASS の場合のみ `& .\scripts\Test-MmfExcel.ps1` を実行する。顧客ファイルは指定しない。
4. 結果に VBA_COMPILE=PASS、TRANSFER_CHRONOLOGY=PASS、GENERAL_SUMMARY=PASS、SAVE_REOPEN=PASS、MMF_EXCEL_SMOKE=PASS が揃い、終了コードが0のときだけ対象SHAのスモーク合格とする。検証SHA、Excelバージョン、日時、結果を記録する（顧客情報不要）。

専用CI 47746193285 は、保存と再読込を伴う翌年の混在銘柄追加まで合格した後、最後の同年追加中に15分の実行上限に達した。専用Excelジョブの上限を20分とし、同年・翌年の各シナリオは開始と合格を個別にログへ出す。合格条件は上記のとおり。

## Actions

隔離環境を準備済みの場合のみ、リポジトリの Settings > Actions > Runners で対象Runnerの状態と Windows / mmf-excel ラベルを確認する。Settings > Secrets and variables > Actions > Variables で MMF_EXCEL_RUNNER_ENABLED を true に設定する前に管理者が安全性を確認する。設定を変更しただけでは実機検証済みにならない。

指定ブランチへのpushを契機とした実行結果は Actions の MMF Windows Excel Smoke で確認する。workflow_dispatch はワークフローが既定ブランチに存在する必要があるため、開発ブランチだけにある間は手動起動に依存しない。既定ブランチへの無断マージはしない。

未起動・待機・失敗・タイムアウト・キャンセルは全て未合格。静的テストとは分離する。ダイアログで停止した場合も合格にせず、隔離環境で手動確認する。

## 未検証範囲

このスモークはコンパイル・移管時系列自己試験・一般口座まとめ・保存再読込・合成原本差分出力／再取込・翌年／同一年追加・混在銘柄追加を対象とする。起動イベントは無効化されているため、通常起動・取込操作・印刷・正式な台帳反映・VBAUpdaterそのものを検証したことにはならない。

一般口座単価の実行時自己試験は、合成データで期首・特定口座買付・一般口座買付・全売却・年末、年次／月次／明細のF/G/H値を確認する。実シート描画・印刷は別途検証する。

## 事前診断の判定

- Windows interactive session: Session 0 のサービス実行や対話デスクトップを利用できない状態を拒否。
- Excel COM startup / Excel blank workbook: デスクトップExcelの起動と空ブック作成。
- VBProject access / VBComponents access: VBAプロジェクトへの読み取りアクセス。
- VBE compile command access: コンパイルコマンドの存在確認。コンパイル実行は別工程。

事前診断は空ブックのみ使用し、保存しない。設定変更・Runner登録・組織セキュリティの回避を行わない。BLOCKED の場合は表示された段階と HRESULT を確認する。PASS は準備完了のみを意味し、実機スモーク合格ではない。

Runnerの有効化には隔離環境の準備と管理者による明示的な設定が必要。GitHub Actionsの gate が BLOCKED を返す場合、Excelは実行されていない。赤表示を消す目的で安全条件を解除しない。


## 2026-12-01 ローカル実機復旧
ユーザー提供の隔離環境を前提とするローカル復旧実行画面（対象6ed8a61c）で、Excel 16.0、事前診断、VBA_COMPILE、TRANSFER_CHRONOLOGY、GENERAL_SUMMARY、SAVE_REOPEN はPASS。synthetic native import and delta export は終了1で失敗。全スモークは未合格、Actions専用Runnerの許可は未変更。次の診断では既存試験の入口を包み、固定の処理段階とVBAエラー番号・固定の理由分類のみMMF_DELTA_FAILUREとして表示する。COMの生メッセージ・ファイルパス・顧客情報は出力しない。診断失敗は引き続き終了非ゼロとし、実機合格条件は変更しない。

## 2026-12-01 専用Runnerへの移行
管理者から隔離検証環境であること、および専用Runner起動・明示的な opt-in 設定を実施した旨の連絡あり。実行環境の合格は Actions の gate、Runner 割当て、readiness、compile、smoke の証跡により別途確認する。今回の検証対象は専用Excelインスタンスで差分複製を処理する修正版（42eee830）と同一コード。以降は指定ブランチの push による実機検証を優先し、結果が取得できるまで重複起動を避ける。顧客データは使用せず、main 統合・配布は保留。公開リポジトリのため専用環境の隔離条件と管理者の opt-in は維持する。

## 2026-12-01 全合成スモーク合格の証跡

- 対象SHA: 242c38db334c8269384f330127c769b6469c9a0f
- 静的CI: [46577434056](https://github.com/tanaka456jp/-MMF-/actions/runs/46577434056)、244件全合格。
- Windows Excel: [46577426237](https://github.com/tanaka456jp/-MMF-/actions/runs/46577426237)、job 142403341406、終了成功。
- DELTA_EXPORT、DELTA_REIMPORT、DELTA_YEAR_NEXT、DELTA_YEAR_CURRENT、DELTA_MIXED_NEXT、DELTA_MIXED_CURRENT、MMF_EXCEL_SMOKE は全てPASS。
- 混在複製にも専用Excelインスタンスを適用した修正版で合格。原因の厳密な単独再現は未実施。

次工程は移管履歴候補の正式統合。現行の移管候補存在時の通常処理停止は、統合・重複防止・再計算・保存再読込の検証が揃うまで維持する。合成スモーク合格は正式配布承認ではない。顧客原本、通常起動、印刷、税務丸め、VBAUpdaterは別途検証する。

## 2026-12-05 追加原本の実機CI

[47497226854](https://github.com/tanaka456jp/-MMF-/actions/runs/47497226854) は `0cc9f7f4c52d515dc7e3f51c8431b1ea82232acb` の VBA コンパイルまで成功し、最初の移管自己試験中に15分でタイムアウトした。ログだけでは自己試験内の停止操作を特定できなかった。従来の xlsx 自己試験を独立させ、VBAを含む xlsm の生成を PowerShell 側に移した。生成と読取・転記を別々に記録する。合成スモークはファイル選択後の共通処理を検証する。

`94237bdde98b458b7109d62764a95da73c06bf4f` の[静的CI](https://github.com/tanaka456jp/-MMF-/actions/runs/47499789507)と[専用RunnerのExcel総合スモーク](https://github.com/tanaka456jp/-MMF-/actions/runs/47499786366)は合格。合成 xlsx・xlsm、移管の複製、既存取引の保全、続きの取込・複製、既存期間を含む再取込の拒否、国内株式の公表設例を確認した。同じコミットの開発用 xlsm をローカルの VBAUpdater 4.18.8 で更新し、更新前バックアップの SHA256 と全17コンポーネントの更新後差分0件を確認した。

## 空行のある台帳と取込元の保護ビュー

Windows Excel の合成データ試験で、先頭・途中に空行のある台帳、日付の逆転、前行の残高式欠落、行削除、保存後の通常起動を確認した。備考や数式のある行を空行扱いしないことをVBAの拒否結果で検証し、空行を残したまま翌年分を複製、再読込した。新しい売却の取得費6,000円、譲渡益4,000円、残存取得費42,000円を照合し、同じ原本の再取込で明細が増えないことを確認した。

取引台帳の取込元は保護ビューで開く。通常の xlsx と VBA を含む xlsm を使い、元ファイルのSHA256を照合した。命令の入っていないExcel 4.0マクロシートを含む合成原本を使用し、転記前に専用の拒否エラーが返り、保護ビューが閉じることを確認した。従来の為替取得に使用する .xls はこの取引台帳取込の対象外。[Microsoft Excelの保護ビュー](https://learn.microsoft.com/ja-jp/office/vba/api/excel.protectedviewwindow) [ExcelのAutomationSecurity](https://learn.microsoft.com/ja-jp/office/vba/api/excel.application.automationsecurity)

## 2026-12-06 統合口座台帳の実機CI

`9af09d435db4d66a22fa0e080fbf6c0c51297a77` の静的CIは286件すべて合格。専用の Windows Excel で VBA のコンパイル、移管・口座別台帳の保存、再読込、欄内外の改変拒否、証跡・約定 ID を保った追記と既存回帰試験が合格した。専用実機CIの検証データはすべて合成。 [静的CI](https://github.com/tanaka456jp/-MMF-/actions/runs/47613070399) [Windows Excel総合実機CI](https://github.com/tanaka456jp/-MMF-/actions/runs/47613067484)

## 2026-12-07 書込み用Excelの終了と再読込

合成原本の差分保存直後に書込み用Excelが終了処理で異常終了した。Windowsのアプリケーション障害記録で EXCEL.EXE のアクセス違反 0xc0000005 を確認した。COM呼出し側は 0x800706BE を返した。再読込に新しいExcelを使う構成にそろえた。保存後、終了呼出しが正常に戻るか、切断時に書込み用プロセスが実際に終了したことを確認する。新しいExcelで読取専用の再照合が通った場合に限り、検証済みファイル名へ変更する。切断時のプロセス待機の上限は30秒。診断では書込ブックを閉じる段階、Excelを終了する段階、切断後のプロセス待機を記録する。書込み用と再読込用のどちらも元台帳のExcelと別に起動する。同期COM呼出し自体が応答しない場合は、既存の実機試験タイムアウトと障害記録で扱う。
