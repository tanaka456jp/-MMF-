# 既存C#開発枝への統合審査（Draftのみ）

照合した安全統合枝の基準 `d1134244ab3019162a2f94c38e8ac69fece4f2de`、既存開発枝 `80073e50a824b42fc3c0c836fd3191666bce3f4a`。比較は45コミット先・遅れ0、66ファイル（desktop 10／docs 56）、Workflowのツリー `1a4a634f970856c2c812f72136f9a214b04775f6` は同一。基準product blobs 46/46は `18f8acabb3bace13da824adf948b49e67178fad6`、試験関連16/16は `986f1a4065b705b46417d06920578e59e6f949f8` と一致。今回の追加は外貨検証の日本語ラベルとそのC#回帰定義のみ。旧候補と混同しない。

## 独立審査と今回の対処
- 独立内部2体（GPT-6.2 Astra / Ultra指定）が全差分・既存Workflowを別々に静的審査。受入表示の正規2項目が未分類だったため、日本語ラベルを追加。既存テストが生成する実績のPASS、未実施、失敗を分けるC#テストを追加した。Linuxでは対応表と生成元のリテラルを静的照合。C# SDKがないためC#試験は未実行。取得費・為替・丸め・口座判定や原本処理を変えていない。
- 基準候補の正確なPython/印刷用9ファイルのblobを照合し、台帳合成60件、PDF/XPS合成17件を実行し合格。今回のC#表示のみの追加はこれら9ファイルを変更しない。テストをWindowsやExcel合否に読み替えない。
- 帳票：別位置・別行の負号や数値の対応、A4の実印字、WPF/Excel項目位置は未実施。識別子が二つの描画要素に割れた場合も、構造検査だけで合格にしない。

## Draftと実機／マージの境界
既存のPRトリガーは特定のVBA/target/root tests/PowerShell/YAMLのみに適用。この差分に含まれるdesktop/・docs/には一致せず、Draft作成だけでは現行定義のActionsは起動対象外。ただしfeatureへのマージはpushとなり、Hosted Windowsのビルド・EXE起動・成果物、実Excel、監査が起動対象。Docker、Runner変更、変数変更やマージで試験を迂回しない。

`mmf-desktop.yml` はHosted Windows。既存 #215 は公式候補の試験。実Excelの `mmf-desktop-parity.yml` はhosted fixture＋refが既存featureかつ変数trueの専用Runner＋PDF構造で、独立候補Refを許さない。旧 #137 は別SHA。mainに比較Workflowがないため、手動dispatchが利用できると仮定しない。新候補を既存承認済み環境で固定checkoutし、重複なし、合成のみ、隔離と実Excel条件が揃うまで、Windows/WPF/Excel/VBA/実印刷・マージはHOLD（本番・正式納品・顧客資料の外部送信禁止）。次回の受入では同一SHAでC#→依頼ZIP→Python生成→C#再取込、1366×768/150%、A4の余白・列位置・文字欠け・項目と金額/符号を検証する。
