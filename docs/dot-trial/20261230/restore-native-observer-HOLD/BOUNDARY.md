# MMF fixed-ID restore: prospective Windows handle observation, not admission

**HOLD — inactive research attachment, no product change.** Builds on V3 at
`a2d26d81f527842d9b597176acfd9688165b2223`, not on the separately submitted
`1497586b` candidate. Scope is synthetic fixed-ID Load, LoadInternal,
LoadExternal and LoadSpecialAnnual. No real DB, native Windows build/test,
PC/Runner, credential, package install, dispatch, funding or customer use.
Original V3 hardlink/rollback-journal reproduction was **not** rerun.

## What is new

`NATIVE_OBSERVER.cpp.txt` (blob `a09acdf4bf91f0206887a7557a563f706eb60fac`)
is an inert C++ fixture fragment for a future harness: no main, no SQLite,
no product integration, no write or recovery and **no PASS return**. It
distinguishes HOLD from an *instantaneous observation only*. Its synthetic
target is `<fixture-volume-GUID>\MMF_SYNTH_ONLY\...\fixture.mmf`. It never
accepts a production path. The caller, not the observer, owns a full set of open
noninheritable handles and an independent per-object identity manifest; path
strings or a manifest regenerated from the measured handles are insufficient.

1. Before any proposed native run, an independent custodian must bind the exact
   local disposable volume and synthetic fixture generation, immutable identity
   manifest, committed contents/provenance, limits, expected sidecar state and
   audit destination. A fixture name is not proof of isolation. Do not change
   permissions or install anything to make the probe pass.
2. For a fixed local NTFS volume, pin the **volume root and each ancestor** from
   the root down. Open existing objects only, reparse point itself (directories
   additionally require backup semantics, not backup privilege); reject any
   reparse point, aliased/case-mismatched path, indeterminate name/identity,
   Remote/ReFS/removable/unknown filesystem or share conflict. Keep directory
   handles open without delete sharing to pin the named directories. This by
   itself neither freezes directory children nor rules out metadata changes.
   Record exact normalized GUID path, volume serial and 128-bit FileId per
   handle against the manifest. Do not log actual paths/object IDs publicly.
3. Pin DB with GENERIC_READ, FILE_SHARE_READ only, OPEN_EXISTING and no-reparse
   open. Reject non-file, inaccessible/wrong file, any link count other than
   exactly 1, unexpected volume/path/identity, unreadable/incomplete header or
   inconsistency with prior observed state. Require both existing-handle and
   proposed-open sharing compatibility. An already-open idle writable
   connection may be incompatible: HOLD, do not close it, change access or
   retry. Keeping the main handle open is necessary **but not sufficient**.
4. Query the three conventional sibling names (-journal/-wal/-shm) without
   following reparses. An existing entry of any type, denied/inconclusive query,
   missing parent or sharing violation is HOLD; only ERROR_FILE_NOT_FOUND is an
   acceptable negative observation for that instant. It is **not** provenance,
   exclusion of transient sidecars, hot journals under other names, pending
   commits or an endorsement to discard any journal. Never recover, unlink,
   rename or open real sidecars for writing.
5. Repeat per-handle/path/link and named sidecar checks while all guards are
   retained; unknown/mismatch means HOLD, no returned data. Even two successful
   samples do not prove uninterrupted binding of a path-based SQLite read
   between them. File IDs are scope-limited object observations, not content
   hashes or authenticity proofs; they need not remain globally unique over
   time. The observer doesn't assert a later SQLite handle or an absence lease.
6. For any later **product** candidate supply a separate design with evidence
   either for (a) the *actual native SQLite reader's* continuous object binding,
   read-only flags, immutable committed logical contents and whole-interval
   controlled namespace, or (b) independently committed, clean standalone
   snapshot bytes copied exactly once through the same retained guard under
   verified exclusive custody. In (b), enforce size/time bounds and use only
   the same private memory image, retaining V3 digest/owner/snapshot-ID/type and
   annual-chain checks; no reopen of the source path. Reject journal/WAL
   dependencies, incomplete backup provenance, unknown state, or concurrent
   writers, even if a page header or hash matches. Do not set immutable=1 to
   replace the evidence. Existing product snapshots, schema differences,
   transaction chains, SQLite/.NET binding, private memory bounds/wiping,
   cleanup on faults and actual read-only provider behavior remain untested.

## Linux analogues (not a native test or product certification)

Reproduce `python3 qualification_model.py` with Python sqlite3
serialize/deserialize; no SQL connection to persistent user files. Model
`1ae8aaa945e0e833afd52ff7be8d602ec1b066a0`; JSON
`d85f5d4ca729963838ac40765a84a39d0912fb27`.

- **12 actual synthetic Linux trials**, four distinct marker pairs each
  exercised in stable, changed binding and restored-binding sequences.
  Retained descriptors delivered the original logical SQLite marker/bytes
  12/12. Reads reopening by path delivered a different marker in 8/12; in 4 of
  those the file identity was identical at both endpoint samples. The 4 stable
  controls stayed identical. These are benign synthetic fixtures, not real
  NTFS rename behavior or four calls to MMF's product APIs.
- **64 abstract sharing combinations** (three access/share categories R/W/D).
  8 compatible, 56 HOLD. No Win32 share engine, writable mappings, ACL,
  raw-volume writes or SQLite locking behavior exercised.
- **81 sidecar time traces**, three conventional names, each independently
  varied across pre/use/post as absent/present/unknown. Of nine cases with
  clean endpoints, six had present or indeterminate interior state. Traces
  are a state model, not actual journal writes/Windows qualification.

## Native handoff gates, all NOT_RUN

| Future controlled case | Required observation and fail-closed boundary |
|---|---|
|At canonical path, independently witnessed committed standalone DB|Only OBSERVED_ONLY; verify exact root/parents/leaf, successful full reads on a separate bounded capture, identical approved hash/length; no native pass inferred.|
|Two compatible retained read handles; existing or new write/delete sharing; idle read-write SQLite handle|Verify both opening orders with disposable fixtures, keep other processes intact, exact native error/status; dependent job not automatically retried.|
|Link count 0/2/unknown, ancestor/leaf reparse, same filename on a different volume/path, missing ancestor, denied metadata|Any unobserved or changed identity HOLD. Never accept normalized name alone. Test supported filesystem/API calls and positive on-host exactly once before claiming any compatibility.|
|One or more sidecars or ambiguous query before, during or after reading|HOLD, even with matching endpoint hashes. Existing journals and originals preserved; do not rely on NTFS directory share flags as an exclusion lease.|
|Path-based provider vs continuously retained same object/committed memory snapshot|Compare proof to independently expected provenance; external witness of whole interval required. A second probe handle, checksum after rollback, empty WAL directory or same FileId afterward is insufficient.|
|Read/verify error, native API denied/unsupported, crash, guard closes early, annual chain changes|HOLD with no disclosed customer data/snapshot and no non-temporary product side effects. Preserve source/sidecars before/after independently including listings, bytes, sizes and write metadata.|
|All four fixed restore variants|Verify identity/type/owner/digest plus reference chain from the exact same committed snapshot; retain existing admission/rollback tests and root/positive controls.|

No unique-SHA Windows authorization or evidence for this candidate. A future
one-time synthetic-only isolated qualification (exact executable+tests SHA,
approved scope/host, no duplicate run, independently confirmed zero extra
cost) must be separately approved. No existing unrelated approval transfers.
No Windows/CLR/ClosedXML/SQLite-native pass, independent source provenance,
acceptance, merge or release. This document creates no task or permission.

## Primary references checked

- [Microsoft: CreateFileW — access, share, OPEN_EXISTING and reparse semantics](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-createfilew)
- [Microsoft: BY_HANDLE_FILE_INFORMATION — link count and file ID limitations](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/ns-fileapi-by_handle_file_information)
- [Microsoft: FILE_ID_INFO — volume plus 128-bit file identifier](https://learn.microsoft.com/en-us/windows/win32/api/winbase/ns-winbase-file_id_info)
- [Microsoft: GetFileInformationByHandleEx](https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-getfileinformationbyhandleex)
- [Microsoft: GetFinalPathNameByHandleW](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getfinalpathnamebyhandlew), [GetVolumeInformationByHandleW](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getvolumeinformationbyhandlew), [GetDriveTypeW](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getdrivetypew)
- [SQLite: URI filenames — immutable is an assumption, not a consistency check](https://www.sqlite.org/uri.html), [SQLite: Opening a new database connection](https://www.sqlite.org/c3ref/open.html)
