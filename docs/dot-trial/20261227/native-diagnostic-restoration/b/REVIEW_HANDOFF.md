# MMF strict work-DB admission and synthetic batch rollback (candidate, not integrated)
Pinned dedicated snapshot: `c4204dfaefb6bf251b92a8ee1523c5f7000ee450`. No workflow, branch, Runner or PC changed. No customer data.

## Failure and scope
The old synthetic batch probe installs a **persistent** trigger on a second, nonpooled connection. The strict V2 admission intentionally rejects persistent extra schema objects on subsequent product reads, before an insert can be attempted. Moving that trigger to the other connection's TEMP database does not fix the test: the writer cannot see it and both inserts commit. An unrelated trigger used by ManualFxReviewStoreFixture is an intentional negative-control and is retained.

Strict V2 is reused byte-for-byte. The public batch operation still validates confirmation, customer, pair identities and plans before calling its checked Open method. Only its existing transaction body is moved to a private static routine; there is no new public API, writable delegate, test switch or connection-injection setting. The fixture supplies two validated plans and a private synthetic writer connection to that exact routine by reflection. Other existing tests continue to exercise the public wrapper directly (negative inputs and successful round trip). The failing second insert is **not** claimed as an independent end-to-end failure through that wrapper.

The private writer sees a connection-local TEMP trigger on main.special_annual. A local scalar callback captures row counts before both insert attempts. Only SQL error 19/1811 carrying the fixture marker is accepted; failure on the first insert cannot pass. The test checks a complete ordered snapshot of all existing annual-link columns (including payload bytes) during and after rollback; a separate connection verifies persistence. Existing successful public-path batch checks still follow this fixture.

## How to review
* PINS.json: independently retrievable parent blobs, full candidate blob IDs, combined patch SHA256.
* STORE_SCHEMA_V2_BATCH_FAULT.patch: exact delta; verify by applying only to a clean pinned parent.
* verify_transaction.py + schema_guard_matrix_v2.py + PROOF.json: CPython native SQLite, 2 journal modes, 4 starting cardinalities, 5 deliberately distinct paths; exact second-fault rollback, wrong-connection TEMP false pass, early-fault false pass, missing transaction and foreign persistent trigger.
* SCHEMA.json: existing guard oracle replay on exact product/FX DDL, 17 expected admissions and 329 expected rejections; 346/346, not 346 newly added C# tests.

## Residual gates
Synthetic SQLite 3.55.0 and patch apply are evidenced, not Microsoft.Data.Sqlite 10.0 / native 3.53.3, CLR, NTFS, Excel or Windows acceptance. Require independent review and an independently authorized fixed-candidate run of full Mmf.Tests including detailed batch failure and FX unknown-schema refusal. Do not reuse approval for an old SHA. Upper confidence boundary: an exact known-DDL match is a schema compatibility convention, not proof of database provenance; no product rollout or acceptance claim.

Additional native compatibility check (COMPATIBILITY.json): a canonical synthetic one-row database remained accepted after VACUUM. ANALYZE created sqlite_stat1 and V2 conservatively refused it without changing its schema/data. This is a known compatibility HOLD for legitimately optimized copies; establish the supported legacy inventory before formal rollout rather than indiscriminately allowing unknown objects.
