# A / Prepared native-vs-generic provenance gate — review only

Fixed dedicated parent fb2bb75ae9cdcf33ba34d85af841d525f24fe965; stated root tree d009914bb0d7eb5f1bea8c4c0af3840d9cc613b3. Direct GitHub recursive listing and all 83 desktop .cs files fetched, returned object IDs matched the entries. INVENTORY.json records all file pins and exact related source hits. Prior inert bond V3 (543cecdb/569521eb/d48231c1) is not integrated at this baseline; this proposal is independent and does not change either constructor or receipt logic.

## Actual current source shapes

- Ledger.cs 8659be8e73ea2197b94ec32e79cc089bb2764d55 L170, ordinary ledger and demo/product fixture Preview constructors: Native=null; IsNativeSubset=false; NativeEvidence=null; Bond=null. LedgerExchange.cs 9814df4a98f3670984ba1c73c4c06a1f477ef2d9 additionally attaches RequestId/RequestVerified. Keep explicit ledger verification separate from native provenance; request flag does not authenticate every manually supplied Preview.
- Raw NativeLedger.cs 0be550c470c5736cc07b641bea7a52f2063889a5 L159: Native=NativePreview, no prepared proof or subset flag. Raw import is not a ReferenceCalculation input. NativeCalculation.cs 12b5eac7a00cddc250a37e2947070867a59f5c65 L40/L105 creates IsNativeSubset=true with NativeEvidence, including explicit holding-only and annual/no-trade paths. BondPreparation.cs 6c1793374c4f11681223ceded28808f3f89c0c3a L52 creates true with Bond. Mutually exclusive prepared paths.
- Current NativeCalculation.Verify returns early if no NativeEvidence; BondPreparation.Verify returns early if no Bond. A flagged native or bond losing proof can pass ReferenceCalculation.Run L35–36 as generic normalized rows, losing original-fact checks. Not evidence of actual tampered customer history.
- WorkStore.cs 29316edfd17ee95fab0124f326e89a3e9eebe746: WorkSnapshot.Capture L55 invokes Run; Replay L74 invokes same; Save L189ff serializes/captures actual bytes and verifies Replay before SQLite publication, Load/LoadChain L215ff reads selected and prior rows, recomputes digest and Replay. List reports headers/metadata but grants no calculation. ExternalStore/InternalStore/SpecialAnnualStore use own typed snapshots and replay paths; not altered.
- GUI Run at Program L1600/L1727; ReferenceResults then report L2011 via ReferenceReports.Build of result; WorkStore reopen L1816→Replay→result. StoredBasis, GeneralUnits and ordinary annual bridge call Replay. OpeningEvidenceSheet.Context separately calls NativeCalculation.Verify before field/range derivation and local export. AnnualContinuation.Prepare chooses native route from previous/next markers before checking; malformed false marker plus proof could evade next native branch before new calculation. Gate these stages too.
- ReferenceReports.Build accepts result-only DTO and cannot independently authenticate origin; sheets state 検証用・申告不可. LocalAcceptance.VerifyOriginal requires actual native/raw agreement for native-proof snapshots, generic branch requires actual.Native==null and matching imported rows/reference/request fields. It explicitly says old native snapshots without saved raw facts cannot be verified. VerifySaved/CompareExpected always leave TAX_ACCEPTANCE NOT_RUN; no reference report grants filing permission.

## Known historical compatibility counterexample

Direct historical source:
* cac9512ecb06bae418cd6261bb1c58819e5e31c1 (2026-12-11), NativeCalculation blob af43602621efd41e782ed09b893a2e125edf68f6, Ledger64c5ded5c049ab8627ce983eb016368b35452866, WorkStore ba961ef99167d699e51b113cb06f35ffc8160c0c.
* 30347488146ceaa8b61aa2b44d3f82d4fbb2f4d6 (2026-12-11), NativeCalculation b9871c1c19474c736880128dfa5a42c5f4113f79, Ledger469d324e0e0a818e3b4d0346ea31a23e77fc13b0, WorkStore b20b60995fdbd4352189b28d3577a92dd7a3c7b4.
Both native producers explicitly returned IsNativeSubset=true without NativeEvidence (field not then present). Both WorkStore versions supported CurrentVersion=1 and Save. NativeProvenance introduced in 0fb4197ce1a6d99992cd3affcc54720f2f8a4005 (Dec12; blob1548fa900e66cae22ec19ccb5685efa0237659e2). No historical actual database inspected; affected user count unconfirmed.

Not safe to claim backward-compatible adoption merely because current constructors populate proof. Genuine old snapshots and modern records with missing proof cannot reliably be distinguished by V1 version/digest, nor by name/date/path guesses. Older reference-only records may stop restoring entirely under proposed strict gate. Keep existing rows/digests unchanged, identify as original-proof-required—not silently generic, not normalize historical data. Future approved local viewing mode should display stored reference evidence only, no calculated annual carry/product/filing/report authority; prior detached archive readback is incomplete and cannot reconstruct raw fields absent from old payload. If original retained, explicitly re-import, independently confirm identity/units/period/amounts and obtain new separate saved record under new proof. No generic conversion or automatic repair. Adoption and practical legacy migration require separate review/approval/test.

## Candidate (detached only)

RequirePreparedProvenance recognizes three admissible prepared shapes: generic (flag false, neither proof, no raw); native (flag true and native proof only); bond (flag true and bond proof only). Raw NativePreview only separate import view, never helper. Rejects contradiction before computation. Normal BondPreparation.Verify and NativeCalculation.Verify still validate contents. Hook at ReferenceCalculation.Run, OpeningEvidenceSheet.Context, both previews before AnnualContinuation.Prepare route. No WorkStore Open/Load/List/schema or Save implementation changed. Generic cannot certify authenticity: removing both proof and flag produces consistent generic DTO; external original verification or independently bound immutable source kind needed. Do not infer type from trade Source labels.

Clean review-tree patch application generated identical candidate blobs. Proposed fixture insertion after current Program bondStoreDir fixture L1370 (baseline Program583db464f47605aad5cf31b5f1d58180ea9dc500). Positive native/bond/generic capture/replay/SQLite roundtrip, structural negatives, synthetic same-metadata/digest legacy row and no-new-save/load refusal, opening form refusal and inconsistent annual planning. C# not executed. Source patch/fixture only, not registered in tests.

Actual SQLite experiment recreates eight-column V1 work table in memory using reduced toy discriminator JSON, not actual WorkSnapshot or CLR. Five targeted observations: prepared native shape allowed; genuine-style missing native proof held; coherent proof-only removal held; coherent proof+flag rewrite matches generic shape and valid digest, remains indistinguishable. Evidence documents scope and limitation, not product test or acceptance. No cost/customer data/GitHub write/PC/Runner/Actions/Windows/CLR.

Pins (Git blobs, not commits):
- ReferenceCalculation.cs 99604ce91a300889fad85e1ec930f9df979f970c (base56a0d99dffe106a9843019f835d5b70809bcb21d)
- OpeningEvidenceSheet.cs 6e0158ef36f44399843e37d84d5d687aae6337dc (base378a0fad65f176f12b7d090b1f76df9bb7bf4068)
- AnnualContinuation.cs 2480a9593b9f5134fbe3d98e7c5db7aa2c5adfb7 (baseeb86eaf03bbc31e7106e9c71411b7ea9a21b43a6)
- PROVENANCE_GATE.patch 77961636533732da3c16efa3d5b66ad3547a8235
- Program.provenance.insert.txt f2e604a502000632e1651f0b914913423b3580d3
- INVENTORY.json 2a0154109cfbcd702470892c054c0720d3c275e1
- provenance_boundary.py 47cda5cea54d44d2a6a45f3dff9b68332c5b73e7
- EVIDENCE.json 4acf0ab5e2b9fcb7272796d8dc0e063c640edff7
