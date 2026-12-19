# 有価証券取得費 C#版：固定候補の試験証跡
対象：Draft PR #3 `73ef3d058c5a591f88a7a62d8d2fa0fdf9d41ed8`。
[既存Windows合成C#プレビュー](https://github.com/tanaka456jp/-MMF-/actions/runs/50262821016/job/155025434219)は成功。[実Excel／VBA比較](https://github.com/tanaka456jp/-MMF-/actions/runs/50262820941/job/155025966903)はfixture生成済み・Excelジョブ待機中。前者や下記の入力ファイルだけでは実Excel比較を合格としません。

- [mmf-offline-audit-win-x64](https://github.com/tanaka456jp/-MMF-/actions/runs/50262821016/artifacts/17212025372)：2026-12-25T09:07:06Z UTC期限。
- [mmf-csharp-preview-not-for-tax](https://github.com/tanaka456jp/-MMF-/actions/runs/50262821016/artifacts/17211860664)：2026-12-25T09:07:27Z UTC期限。
- [synthetic-wpf-xps](https://github.com/tanaka456jp/-MMF-/actions/runs/50262821016/artifacts/17211357670)：2026-12-25T09:07:20Z UTC期限。
- [synthetic-print-workbook](https://github.com/tanaka456jp/-MMF-/actions/runs/50262820941/artifacts/17210518628)：2026-12-25T09:06:44Z UTC期限。
- [synthetic-parity-values](https://github.com/tanaka456jp/-MMF-/actions/runs/50262820941/artifacts/17210369033)：2026-12-25T09:06:45Z UTC期限。

ファイルはGitHubのメタ情報のみ照合。ダウンロード、起動、配布、実原本確認はしていません。次の確認は同一run・attempt・SHAのExcel比較とPDF必須ステップの完了です。
