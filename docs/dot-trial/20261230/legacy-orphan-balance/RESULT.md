# Orphan balance row must not silently disappear

Fixed parent 1c078e3c. A Ledger49cb357f single 7-line membership guard and LegacyLedgerCellFixture b2ef4fd4 (+12 prospective). In optional legacy balance table, if supplied, every balance row's loaded security title and exact currency pair must be in catalog. Previously Reconcile iterated catalog and omitted rows with mismatched title/currency without issue; now explicit original-row HOLD. True absence of optional table is unchanged; no forced balance/quantity/cost estimate.

A actual generated+XML-read synthetic XLSX292: 220 previous silent rows/workbooks → HOLD, 24 ordinary &48 existing HOLD unchanged. D independent184:96/96 prior silent orphan conditions held,48 expected compatibility (including optional absent/partial, currencies and supplements) unchanged,36 prior malformed/HOLD preserved,4 scope limits unchanged. This is source-derived projected checking using actual synthetic workbook fields, not C#/ClosedXML runtime. Coincident valid-key swap, authenticity and surplus A2 metadata not addressed.

D independent LIMITED_REVIEWED, exact wrapper composition aee79d7da3df5a79199694c7d251d0b68e4b4f65 reverse candidate bytes verified. C#/Windows/Excel/real source/tax/release NOT_RUN/HOLD. Pending fixed1497586b and other-owner 6331 untouched.
