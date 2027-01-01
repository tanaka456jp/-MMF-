# External transfer source-identity separation (2027-01-01 14:12 JST)
Fixed detached f441132d4b924c231aa02a5999fd1345f75e9ce6. Exact previous TransferReview.cs 2245a4033c9281b6d0a922fa9aec64ff14fc6097, ManualTransferDraft.cs 51edf01d84377999390fd51efcbc9e2ca65a5678, ExternalHistory.cs 21daf9a012d4bfdb61f35dc0af012d7f2a91491e. ExternalHistory.RunCore directly calls ConfirmExternal for each selected custody leg (both existing JPY and FX route).

Previously the three external source references only had ordinal string Distinct plus nonempty/trim checks, so confirmed same original location could masquerade as another by case/fullwidth/compatibility/space variations or hidden characters. Fixed by reusing the existing ManualTransferDraftBook.TryForeignIdentityKey rule for the generated source leg and both basis/counterparty references, collecting three unique normalized visible locator keys. Only comparison keys are normalized; original exact reference strings, confirmed amount, date, accounts and all current count/date/economic guards unchanged. Visible IDs require existing 500-character, trim, valid scalar/letter/digit and no control/hidden formatting contract. Unknown or aliased historical records now HOLD on replay pending source verification; no source records rewritten, no migration, no inferred basis. Same document's distinct locations remain acceptable when different visible keys. Does not prove actual original document independence, path/punctuation/identity equivalence not in the existing key rule or external authenticity, nor cross-event reuse.

Exact candidate only:
- candidate/desktop/Mmf.Core/TransferReview.cs 1833c5943f2255aea07f6ea4052960577017da29
- candidate/desktop/Mmf.Tests/TransferCorrectionFixture.cs 4b106d08e7b9085a5cd06e2b18a189b56af68f8f, existing hook Program unchanged.

Actual synthetic physical XLSX 134 cases/670 string cells (two currencies), readback unchanged; independent selected Unicode reference model, not actual CLR:
- 30 canonical aliases all old accepted, now rejected.
- 72 hidden/format variants, 64 old accepted, now all rejected.
- 16 invalid locator variants old accepted, now all rejected.
- 4 exact duplicate/blank old rejects remain.
- 10 legitimate distinct references remain exact and admitted.
- 2 noncanonical path separator differences remain distinct; explicit scope limitation; not source authenticity proof.
- locator_probe.py 6a92e4505be066b539cd195cb2249fdef7a37ed7, locator-result.json 25e71431d7c9c503eb53d2f021aba65d17d5ef0f, external-locator-matrix.xlsx cfe869a8affe781ce5a0b695d1a16f6e6ffd4fd3. Python selected NFKC/upper/visibility model not a claim of full .NET Unicode parity. Prospective direct C# fixture covers confirmed JPY/USD valid original ref retention, generated leg alias against both fields, normalized basis-v-counter alias, hidden basis/counter/native source and invalid lengths/punctuation, valid distinct fullwidth references.

No GitHub writes, PC, Runner, Actions, actual customer material, fees or external services. C#/.NET/Excel/Windows and actual source acceptance NOT_RUN. Independently review exact candidate before any adoption.
