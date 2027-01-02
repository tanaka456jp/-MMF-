# Independent D — retained-handle observer qualification (not a restore approval)

**LIMITED_REVIEWED: static attachment and Linux models only.** The two return values are HOLD and OBSERVED_ONLY. No admission, independent physical provenance, or Windows execution was demonstrated. Product restore remains **HOLD**.

## Fixed material

| Reviewed source, not built | Git blob |
|---|---|
| NATIVE_OBSERVER.cpp.txt | a09acdf4bf91f0206887a7557a563f706eb60fac |
| qualification_model.py | 1ae8aaa945e0e833afd52ff7be8d602ec1b066a0 |
| A's recorded result.json, not re-run by D | d85f5d4ca729963838ac40765a84a39d0912fb27 |
| BOUNDARY.md | 377c34404d98b44008870e4010c534568b16d963 |

D read A's source, specification and reported results. D did **not** import or invoke A's test. Run D's attached script beside the original named A directory, using Python with standard SQLite. The script verifies the expected observer blob before inspecting its source. Data are fictitious and temporary. The linked public specifications below identify the documented API contract used in the review, not an assertion that D fetched the current web pages (external access was excluded).

## What the observer establishes and does not establish

- The sole explicit open by the observer requests FILE_READ_ATTRIBUTES and OPEN_EXISTING for the three conventional sidecar names. No explicit file creation/write/deletion, SQLite recovery, dispatch, or native executable entry point exists. It does change the caller's file position when reading 16 bytes. The initial seek, read or header comparison may short-circuit before the final seek; even successful calls reset to zero rather than restoring an arbitrary entry position. Require a dedicated, non-shared cursor; do not pass a live provider handle. No claim about last-access metadata or filesystem-level side effects follows from this code.
- The reported ID has a volume serial and the full file ID; the observer compares expected IDs, exact normalized volume-GUID names, volume type/filesystem, directory type, reparse flags and single link for the leaf. These are observations of supplied handles. It cannot verify the creation-time options or share contract of caller-opened guards, non-inheritability, independent custody of the manifest, fixed-volume exclusivity or absence of customer data. The synthetic name is a scoping convention, not proof of a disposable environment. Reject non-qualifying/unknown environments without modifying them.
- The reviewed guard contract is bidirectional: requested access of each opener must be allowed by the other's sharing mask. A read-only candidate is not an unconditional compatibility proof. Checking a returned object does not verify that another consumer subsequently opened it. Identical IDs are not a file-content or SQLite transaction-version indicator. A header matching 16 bytes does not authenticate or validate the complete database.
- Existing reparse handles and unknown metadata fail the sampled predicate. Directory handles that cannot be deleted are not a lease preventing all changes to their children. The three sidecars are queried one by one; even one function call does not establish *simultaneous* absence of all three, let alone absence over the read interval. Only FILE_NOT_FOUND is treated as absence for that named query; other failures are not absence. A valid verified standalone committed snapshot or an equivalent independently attested binding is still required.
- No positive evidence for a Windows/Microsoft.Data.Sqlite fixed-ID restore, any of its four product entry points, ACL ownership, byte-stable source provenance, Win32 share behavior on the target host, Windows cost, or acceptance. Do not relax V3 admission or convert observed_only to PASS. No native build or Windows execution is authorized by this result.

## Independent D measurements (synthetic Linux; exit code 0)

- Ordinary stable read-only SQL: 16/16 repeated observations preserve the compound identity, link count, size, mtime, data hash, table rows and sibling listing. This does not assert preserving atime. Eight pairs have identical bytes/rows but distinct inodes. In eight ordinary committed updates performed *after* readers closed, the original ID and header remain unchanged while logical rows and bytes change. No live or customer DB, injected journal, namespace replacement or Windows experiment.
- Abstract binding: of eight triples (before/who supplied data/after), four show equal endpoint IDs; two of these have a different middle ID. No claim about how frequently such states occur.
- Abstract three-sidecar history: 19,683 cases across three sample times. Of 27 with both endpoints all absent, 26 had a non-absent/unknown interior. The program actually samples individual names sequentially, so it does not even establish the vector assumption used in this intentionally generous model.
- Both-party abstract share matrix: 4,096 combinations, 729 compatible; restricting the proposed guard to read/read permits 8/64 previous-handle combinations. This excludes generic rights expansion, mapping, driver behavior and NTFS implementation.
- 27 abstract root/ancestor/leaf tag-state combinations, only one all-plain; no reparse point was created or followed. These are specification checks, not execution of Windows code.

## Primary references linked in the source

[CreateFileW](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-createfilew) · [FILE_ID_INFO](https://learn.microsoft.com/en-us/windows/win32/api/winbase/ns-winbase-file_id_info) · [GetFinalPathNameByHandleW](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getfinalpathnamebyhandlew) · [GetVolumeInformationByHandleW](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getvolumeinformationbyhandlew) · [SQLite URI filenames](https://www.sqlite.org/uri.html).

Disposition: preserve inactive status; clarify the sequential sidecar and dedicated-cursor/short-read qualifications in any integration note. No GitHub operations, host/Runner access, Actions, external services, native compile or external delegation by D. No conclusion about actual backend/quota.
