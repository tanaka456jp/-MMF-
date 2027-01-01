# MMF 15:05 JST — annual direct/chain saved-header consistency

Direct GitHub fixed dedicated observation eeb717f48f1af56d09acfc398c3c3871fda1d49c
and cumulative product 216a1a433a59ea78613fb2e7ab206047e415ae1f. Verified
source blobs in PINS.json dc5f2c9d8986d5e8dc22d959f6135a19f25d1b9b including
WorkStore a9a54a24, SpecialAnnualStore 8a41690f9c100f858e0170692004ade46cdb8ff9,
SpecialGeneralContinuation, all direct store readers and annual bridge.
Only cumulative product candidate (older dedicated tree remains separate).

Product candidate **34f2cede10562fed411527ba6259b0d10b4199ff**
product/candidate/SpecialAnnualStore.cs. Existing prospective fixture
**31185ba4ec1bd459e9fe97c9cd243a6ad613d3b8**
product/candidate/tests/SpecialAnnualStoredCellFixture.cs from exact base
abb8732a01e1b49296279818138f0763e5c83142, existing Program hook unchanged.
No calculation, writer, schema, report API, snapshot chain or annual source
approval changes.

## Concrete gap
Existing ListSpecialAnnual uses canonical ListPrefix/ReadListPrefix,
checking strict physical UTF encoding, bounded TEXT/BLOB projection,
nonempty canonical GUID, customer normalization, canonical UTC creation time.
But ReadSpecialAnnualOne directly selected end_day, payload, digest only;
it never inspected physical saved_at and could load a physically present
all-zero GUID row. Thus for any already valid unchanged annual payload,
a malformed saved creation header can be ignored in direct restore and
the annual predecessor/report path even though existing list validation
would stop. This is an audit/header consistency issue, not proof of an
incorrect numeric acquisition cost or a real customer's corrupted data.

Candidate reuses the exact existing ListPrefix/HeaderEncoding/ReadListPrefix
checks on the same selected row and exact requested ID/normalized customer.
The old bounded end_day, payload BLOB length, digest cell, SHA and
deserialization/replay/end-date equality are untouched apart from ordinal
offsets. Bad existing payload/date cases retain their original error
boundary when the physical header is valid. The metadata check is not
evidence of true timestamp or record custody and does not prove monotonic
parent creation dates. A canonical UTC timestamp may still be forged; no
new authorization or tax inference.

## Actual isolated evidence
annual_header_probe.py b2fa3b5770deae38926045808a455a61f3d2bfed,
header-result.json 6ce132eca12098abee47733bf354cb842078fa23. SQLite 3.55.0.
Actual exact DDL/projection, on-disk UTF-8, UTF-16le and UTF-16be DBs,
27 row pairs/encoding, independent canonical datetime/GUID/user header
model; actual separate read-only reopen and raw rows unchanged.
Across 81 cases, 60 old header/payload-gate passes with corrupted metadata
(including BLOB/numeric, NUL, arbitrary/oversized/noncanonical timestamp,
invalid calendar/encoding and physical Guid.Empty) become HOLD.
12 canonical valid UTC controls including boundary and leap years remain
equal payload digest; 6 existing damaged payload/date HOLD and 3 wrong
owner missing remain unchanged. This is physical SQL and a canonical
header model, not C# tax/annual replay.

Prospective native fixture adds 12 timestamp expressions (including two
normal controls), malformed UTF-8 text conditional on actual DB encoding,
and physical zero GUID clone. Existing Program's synthetic valid linked
history is cloned; normal original retained, malformed header direct restore
and BuildSpecialAnnualReport checked, each clone cleaned in finally. No
new hook or live DB. C# compilation, actual Microsoft.Data.Sqlite/Windows,
and acquisition-cost replay NOT_RUN. Independent exact review requested.
Earlier whole-chain synchronization and writer epoch experiments remain
HOLD, no new transaction, CAS, migration or evidence of native approval.
No PC/Runner/Actions, customer data, Work/Codex, external services, GitHub
writes or fees.
