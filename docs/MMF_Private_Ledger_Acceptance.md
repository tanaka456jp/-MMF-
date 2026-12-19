# Private original ledger acceptance (local only)

Run from the checked-out candidate on an isolated, interactive Windows Excel test machine, with the original xlsx stored outside the repository. Never run the private-input mode from a public Actions workflow, never upload the customer file or results containing customer information. CI uses only the mutually exclusive `-Synthetic` mode, which generates an independent fixture inside the temporary work directory and checks four public rate references. This is a separate local gate, not a replacement for the synthetic Windows CI.

```powershell
& .\scripts\Test-MmfExcelReadiness.ps1
& .\scripts\Test-MmfPrivateLedger.ps1 -LedgerPath (Read-Host 'Local xlsx path')
```

The script compiles the candidate in a temporary copy, calls the same native import, verifies source-row identity, transaction fields, account classification and all required rate lookups, then discards the copy and checks both original file hashes. It emits only fixed status markers. It does not calculate official acquisition costs, because actual account-specific opening costs and transfer history require confirmation. Do not interpret import acceptance as final tax calculation acceptance. No changes to Excel trust settings are required beyond the existing approved test environment.

## 全銘柄形式（10列残高照合）
同じコマンドが形式を自動判定する。全銘柄形式は保護ビューで全銘柄の残高・統合明細・対象範囲・取込可能明細の原本行を照合し、選択処理をメモリ内で検証する。部分取込を自動承認せず、取込確認表・取得費は生成しない。

成功時の固定マーカーは MMF_PRIVATE_ALL_SECURITY_SCHEMA=PASS、MMF_PRIVATE_IMPORT_FX=NOT_RUN、MMF_PRIVATE_COST_CALCULATION=NOT_RUN。これは原本形式の受入のみであり、画面操作・為替取得・全銘柄の計算完了を意味しない。旧形式の既存受入試験は維持する。CIは合成原本のみ。
