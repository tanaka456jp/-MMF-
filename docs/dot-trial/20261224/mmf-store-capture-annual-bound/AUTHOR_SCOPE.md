# WorkStore single-capture save candidate (B)

Fixed base: 6ab3a954bfd96aeaab406061f85958a28fd12ca1 (product ancestor 7afd19c).
Scope: ordinary, external and internal history save; no actual source ledger, customer, PC, Runner, GitHub write or external delegation.

## Defect and change

A record can hold mutable arrays and IReadOnlyList implementations. Previously Replay (and ordinary parent validation) checked the caller-owned graph, then a second traversal serialized a potentially different graph. A digest could therefore authenticate the wrong bytes while the indexed metadata described the earlier replay or subsequent caller read. Load's strict replay and metadata tests could reject a row that Save had just inserted.

The three Save functions now call a shared CapturePayload<T> once, retain the exact returned byte array, enforce the existing capacity/message, deserialize with the same no-custom-options contract as Load, and thereafter use only the detached graph for Replay, parent validation and metadata. The SQL value and SHA-256 still use that same captured byte array. SQL/schema/version, Load, replay, domain rules, customer filter, separation by history category, old stored rows and public surface remain unchanged. This deliberately does not add locks to caller mutation, make the serialization traversal an atomic snapshot, attest source identity, preserve original user intent if an alternative valid graph was captured, or prevent external concurrent DB edits. A hybrid capture only passes where existing detached Replay / parent / metadata rules validate it. The existing >100 ordinary lineage issue is independent; root is handling it separately.

## Test definitions

New WorkStoreCaptureFixture uses a synthetic fault-injection IReadOnlyList view (identified by actual serializer call stack). It intentionally differs between live Replay and serializer. Each ordinary/external/internal test validates the fault path with a probe; it must reject inconsistent capture before creating a DB. The inverse distinguishes the correct capture-only boundary: a valid captured graph is accepted without live reads, exact bytes/digest checked using SQLite, and loaded metadata/replay validated. The additional annual fixture uses a parent-valid live child; while serializing trades it mutates a *copy* of opening rows and supplies equally recomputed result rows from an altered child. The resulting captured graph passes standalone Replay but fails parent validation; original history must remain, and a normal child still roundtrips. Fault-injection uses synthetic copies only; no proof of arbitrary user-controlled code, concurrency or source authority.

A source-order + actual Python SQLite **toy model** verifies fixed files and the new dataflow and reproduces 456 old unreadable inserts in 870 cases versus zero in new; stable 138 SQL bytes/metadata/digest equal, capacity boundary model 9. This is author evidence, not independent review or CLR replay. CLR/C#/Windows, actual source authenticity, tax adoption and actual customer records NOT_RUN/HOLD as before.

## Fixed evidence

WorkStore.cs 66c3b9dcc096c9bc6c28d2e1486bb879beefa063 → e7d19788e88e837077a3c91ea0845c047db4ccc9
ExternalStore.cs e766e56af86a666ce6250291254c6bd8facf49af → f0f11657168a65b75584cbd95dbb1a81186b6122
InternalStore.cs 9dd529e72736bc3b3bb62a9fd009ad261ebe1ba8 → 07e9bd3384d3d0621c717ef44004a0e6eb1f5385
Program.cs b19d03e71ef6c2d4dbf721b6feb551b801f44331 → 64823c38941333c8dffc9e9267e77abcf421368c (B-only, root adds separate lineage test)
WorkStoreCaptureFixture.cs 99afa6cc9b46c4873e56340a34816b36d8970d37
CAPTURE.patch SHA256 22d82730e15d2b8191a5693e4f41439dc4a83d6067cfdb43a789f1c658b5d34f
AUTHOR_RESULT.json SHA256 3319cc8787a96d7910e14901c9757be8f98f7efc629f96b74917abed2198c643

Root's integrated candidate needs its own pin/independent D; it must not be represented by these B-only pins.
