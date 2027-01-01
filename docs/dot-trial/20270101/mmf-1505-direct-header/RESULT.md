# Direct source history canonical header consistency (separate follow-up)

Fixed previous product 216a1a433a59ea78613fb2e7ab206047e415ae1f, direct source
blobs WorkStore a9a54a24ed8574107a6f2699d68579b4b9d65b0e,
InternalStore 4a5ddff9e63c75ac6bea59999f5a2317a5f0ea52,
ExternalStore 26ee70a465e95f95ed2bcf0b55344703256323b4, verified in prior
mmf-01-1505-annual-c/PINS.json. This lane is separate from the annual
link reader itself and earlier annual writer experiments.

Product-only candidate files in candidate: WorkStore.cs
3ac89012e87f4df18090eb2cdf739234edf923aa, InternalStore.cs
bcb3ed6601558fadf431658cda9ec400a885ff82, ExternalStore.cs
168161f5a7ac93b0ab28374488f170a1e858b989. Existing native prospective
fixture candidate/tests/StoredTradeCountFixture.cs
2ed4ef99a8a1f1685bee20795f861d35d8b4ddb4, exact GitHub original
0d8ff82ef8171fb84381349e3d655cbc61862137; Program existing 3 hooks unchanged.

Just as the separately corrected annual row header gate, these ordinary,
internal and external direct readers previously omitted physical saved_at
and canonical row-ID validation even though list() enforced them. An
unchanged valid payload with malformed creation header could enter direct
replay or annual predecessor verification. This is a metadata integrity
issue, not a demonstrated incorrect financial computation.

Each direct read now projects exact existing ListPrefix and invokes existing
strict HeaderEncoding/ReadListPrefix with requested exact GUID/normalized
customer. Ordinary/internal compare payload customer against validated
header, external keeps existing payload customer/strict stored security.
Only shifted SQL ordinals; previous date, count storage, payload bounds,
digest, deserialization and replay comparisons and original error
messages remain for valid headers. No new writer, schema, transaction,
approval, list semantics or annual calculation. Existing header checks
prevent malformed canonical timestamps but cannot authenticate a fabricated
canonical value or verify chronology/custody.

Actual local SQLite3.55 direct_header_probe.py
749652c8f239fbe2126efcfbf39dd1eebbe70133, direct-result.json
68858b2d58d917c37bec5a19ef10309eedb1a41e. Exact schema/projections for 3
source tables, 3 DB encodings, 29 rows each (261 pairs). 171 old
header/payload-gate passes with malformed timestamp/Guid.Empty become
HOLD; 36 valid canonical controls retain equal payload digest, 45 existing
malformed payload/count/date/digest cases remain HOLD, 9 wrong-owner
queries remain missing. Separate actual read-only reopen and raw rows
unchanged. Independent Python canonical model, not Microsoft.Data.Sqlite
runtime or financial replay; all numeric source payloads are simplified
synthetic fixtures to demonstrate identical selected old columns.

Prospective native existing StoredTradeCountFixture extends its three
standalone synthetic histories with invalid and alternate valid canonical
saved_at and physically present empty GUID, verifying both listing and
direct load using exact existing validators, restore original in finally.
Original count cases retained; C# build/native Windows NOT_RUN. Entry
hook unchanged. Independent exact review requested; if unfinished at
15:15 deadline keep separate EXPERIMENTAL HOLD rather than adoption.
Previous transactional writer/whole-chain freshness experiments remain HOLD.
No PC/Runner/Actions, real data, additional fees, external API, Work/Codex
or GitHub write.
