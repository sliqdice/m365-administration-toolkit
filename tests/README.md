# Offline acceptance

Run from the repository root in Windows PowerShell 5.1:

```powershell
powershell.exe -NoProfile -NonInteractive -File .\tests\Invoke-OfflineTests.ps1
```

The runner also works with `pwsh`; that does not establish Windows PowerShell 5.1 compatibility. Use `-Package A` through `-Package E` or `-Service Exchange`, `Teams` or `SharePoint` to narrow a run. Some IDs have fixtures in more than one service; the runner reports both unique IDs and fixture groups.

The runner parses the three production scripts without executing their entry points. It loads functions in isolated service scopes, injects synthetic service responses and uses temporary output, a fake sleep/clock, and separate module-decline child processes. It does not install or load a Microsoft service module or sign in. The CI workflow also retains its separate Windows missing-module startup smoke tests.

| IDs | Main evidence checked |
| --- | --- |
| A01–A09 | Trace windows, retries and coverage; forwarding and empty reads; group/site read counters; Primary number and stable target verification, including after an ambiguous write error; stopped rows; accepted and unverified writes. |
| B01–B05 | Nested paths, DDG sources and group links; selected trace/recipient; hidden-rule permissions; localized resource calendar reads. |
| C01–C03 | Assignment evidence and shared definition read; normalization of identical input; number/category set comparison and unavailable reads. |
| D01–D06 | Seven imports through ledger, audit and recheck; wrong-owner phone reports remain `IdentityMismatch` even when line fields match; rejection before target query; interrupted capture and retry; snapshot coverage and custom-script history. |
| E01–E04 | Deferred startup, exact misses and lazy loads; profiles, refresh/fresh and service isolation; navigation; BOM, CSV and timestamp round-trips. |

Development validation on PowerShell 7.4.6: **27 IDs and 36 fixture groups passed**. Selected counters: one membership read for 100 ordinary preflight rows; 100 exact reads and one directory index rebuild per full sharing report; 13 ledger steps across seven import fixtures with no preview, cancellation or recheck writes; an interrupted five-site capture resumed with only three unread sites. The Teams identity regression submitted exactly one mocked write in each wrong-target read-back case, blocked two inconsistent targets before writing, and produced four separate recheck reports without changing the original ledger, results or audit. Windows PowerShell 5.1, installed-module projections and live service validation remain separate gates in [Release validation](../RELEASE-VALIDATION.md).
