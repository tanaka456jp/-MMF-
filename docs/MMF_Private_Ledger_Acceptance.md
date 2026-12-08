# Private original ledger acceptance (local only)

Run from the checked-out candidate on an isolated, interactive Windows Excel test machine, with the original xlsx stored outside the repository. Never run the private-input mode from a public Actions workflow, never upload the customer file or results containing customer information. CI uses only the mutually exclusive `-Synthetic` mode, which generates an independent fixture inside the temporary work directory and checks four public rate references. This is a separate local gate, not a replacement for the synthetic Windows CI.

```powershell
& .\scripts\Test-MmfExcelReadiness.ps1
& .\scripts\Test-MmfPrivateLedger.ps1 -LedgerPath (Read-Host 'Local xlsx path')
```

The script compiles the candidate in a temporary copy, calls the same native import, verifies source-row identity, transaction fields, account classification and all required rate lookups, then discards the copy and checks both original file hashes. It emits only fixed status markers. It does not calculate official acquisition costs, because actual account-specific opening costs and transfer history require confirmation. Do not interpret import acceptance as final tax calculation acceptance. No changes to Excel trust settings are required beyond the existing approved test environment.
