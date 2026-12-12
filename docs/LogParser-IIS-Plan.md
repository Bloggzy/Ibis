# Plan: Log Parser 2.2 and IIS logs in Ibis

Status: implemented in `v0.8.0`. Sections 2 to 9 are the original plan; the test results and the chosen approach in section 4 record what changed during the build.

## 1. Summary

Add one tool and two modules:

| Item | Kind | What it does |
|---|---|---|
| `logparser` | Tool definition | Microsoft Log Parser 2.2.10, unpacked from the MSI into `C:\DFIR\Tools\LogParser`. |
| `iis-config` | Module (no tool) | Copies IIS config files and config history into `IIS\Config`. Writes a site table that maps `W3SVC1` to the site name, bindings, web root and log folder. |
| `iis-logparser` | Module | Finds every IIS log service folder (`W3SVC*`, `FTPSVC*`, `SMTPSVC*`, ...) and runs Log Parser once per folder into `HOSTNAME-IIS-<Service>.csv`. |

Both modules sit under a new Run tab group, `IIS logs`.

## 2. Acquiring the tool

### Facts found

- Microsoft download page: <https://www.microsoft.com/en-us/download/details.aspx?id=24659>. File `LogParser.msi`, version 2.2.10, about 1.4 MB.
- The winget manifest for `Microsoft.LogParser` 2.2.10 gives a stable direct URL and hash:
  - `InstallerUrl`: `https://download.microsoft.com/download/f/f/1/ff1819f9-f702-48a5-bbc7-c9656bc74de8/LogParser.msi`
  - `InstallerSha256`: `7BBFDFB52A8D92A105ED2FCCDF0E44D8FB2ED49F0358390DD921886C14E9E32C`
  - Architecture: x86 only.
- Chocolatey has only an old 2.2.0.1 package from 2012. Do not use it.
- `LogParser.exe` is standalone for command-line use. `LogParser.dll` is only for COM scripting and needs `regsvr32`. Ibis does not need the DLL registered.

### Options

| Option | Result | Use? |
|---|---|---|
| A. Download the MSI, run `msiexec /a` (administrative install) into the staging folder | Unpacks files only. No COM registration, no Programs and Features entry, no Program Files folder. `msiexec` ships with Windows. | **Yes, default.** |
| B. Unpack the MSI with 7-Zip | 7-Zip shows MSI internal file table names, not real names. Fragile. | No. |
| C. `winget install Microsoft.LogParser` | Real install to Program Files, needs admin, registers COM. | No. Offer only as manual guidance. |
| D. Copy an existing install from `C:\Program Files (x86)\Log Parser 2.2` | Works offline on VMs that already have it. | Yes, as a fallback in Guidance, and optionally as an "import existing install" step later. |

### Install flow (option A)

1. Download `LogParser.msi` into `_s\logparser\d`.
2. Check the SHA-256 against the definition. Ibis has no hash check today; add an optional `sha256` field to tool definitions. A fixed Microsoft URL with a known hash is the right place to start using it. On a mismatch, stop and report `Failed`, with the expected and actual hash.
3. Run:

   ```text
   msiexec.exe /a "<stage>\d\LogParser.msi" /qn TARGETDIR="<stage>\x" /L*v "<stage>\d\msiexec.log"
   ```

   Tested 2026-12-12: works without admin rights, and registers nothing. Quote the value after the equals sign (`TARGETDIR="C:\a b"`). The usual `"TARGETDIR=C:\a b"` form makes msiexec open a help window that waits for a click, even with `/qn`. Ibis passes this command line as-is (`Invoke-IbisProcessCapture -ArgumentString`) and gives msiexec a 600-second limit.

4. The admin image puts the files under `<stage>\x\program files\Log Parser 2.2\` (tested), and it also copies the MSI into `<stage>\x`. The current `Get-IbisToolPublishSource` takes the single child folder only when there are no loose files, so the MSI copy would break that. Add a definition field, `publishFromExecutableParent: true`, that publishes the folder that holds `LogParser.exe`, found recursively.
5. Publish to `C:\DFIR\Tools\LogParser` through the existing staged publish and backup path.
6. On a non-zero `msiexec` exit, keep `msiexec.log` and report it with `Format-IbisProcessExitCode`. Exit code `1603` and `1618` are common, so the message names them.

### Tool definition (`tools/logparser.json`)

```json
{
  "id": "logparser",
  "name": "Microsoft Log Parser 2.2",
  "executablePath": "LogParser\\LogParser.exe",
  "installDirectory": "LogParser",
  "packageType": "msi",
  "downloadUrl": "https://download.microsoft.com/download/f/f/1/ff1819f9-f702-48a5-bbc7-c9656bc74de8/LogParser.msi",
  "sha256": "7BBFDFB52A8D92A105ED2FCCDF0E44D8FB2ED49F0358390DD921886C14E9E32C",
  "publishFromExecutableParent": true,
  "manualUrl": "https://www.microsoft.com/en-us/download/details.aspx?id=24659",
  "notes": "Unpacked with msiexec /a (administrative install). Nothing is registered and nothing goes to Program Files. LogParser.exe is a 32-bit command-line tool and does not need LogParser.dll registered."
}
```

No Defender exclusion. No VC++ or .NET dependency.

### Code changes for acquisition

- `Resolve-IbisToolPackageType`: accept `msi`, and infer it from a `.msi` URL.
- `Install-IbisTool`: add an `msi` branch that calls a new `Expand-IbisMsiPackage` (uses `Invoke-IbisProcessCapture`, drains both streams, keeps the log).
- New `Test-IbisFileHash` used when a definition has `sha256`.
- `Get-IbisToolPublishSource`: honour `publishFromExecutableParent`.

## 3. Finding IIS evidence

All paths are offline paths relative to the resolved source root. Use `[System.IO.Path]::Combine()` and `-Force` (hidden-aware). Velociraptor `uploads\auto\C%3A` and `uploads\ntfs\%5C%5C.%5CC%3A` roots go through the same resolver the other modules use.

### Log folders, in priority order

1. **Folders named in `applicationHost.config`.** Read `Windows\System32\inetsrv\config\applicationHost.config`:
   - `system.applicationHost/sites/siteDefaults/logFile/@directory` (default for all sites).
   - `system.applicationHost/sites/site/logFile/@directory` (per-site override).
   - `system.ftpServer/log/centralLogFile` and per-site `ftpServer/logFile/@directory` for FTP.
   - Expand `%SystemDrive%` to the source root. A path on another drive letter (for example `D:\Logs`) is not in this evidence: record a warning that names it, so the analyst knows to collect that volume.
2. **Default IIS 7+ folder:** `inetpub\logs\LogFiles`.
3. **Legacy IIS 6 folder:** `Windows\System32\LogFiles` (only `W3SVC*`, `MSFTPSVC*`, `SMTPSVC*`, `NNTPSVC*` children).

Each service folder is one direct child whose name matches `^(W3SVC|FTPSVC|MSFTPSVC|SMTPSVC|NNTPSVC)\d+$`. Deduplicate by full path, because the config often points at the default folder.

### Files inside a service folder

| Pattern | Meaning |
|---|---|
| `u_exYYMMDD.log`, `exYYMMDD.log` | W3C extended, daily. `u_` means UTF-8. |
| `u_exYYMMDDHH.log` | W3C, hourly rollover. |
| `u_extend<N>.log` | W3C, size-based rollover. |
| `u_inYYMMDD.log`, `ncYYMMDD.log` | IIS native format and NCSA. Not W3C. |

Decide the format from file content, not only the name: a W3C file starts with a `#Software` or `#Fields` directive. Rules:

- Zero-byte files: leave out and count them.
- Non-W3C files: do not feed them to `-i:W3C`. Record them as skipped with the count and format, so nothing is silent. (Later: run them with `-i:IIS` or `-i:NCSA`.)
- A folder with no usable `.log` files: that service is `Skipped`.

### Extra log sources worth a mention

- `Windows\System32\LogFiles\HTTPERR\httperr*.log`: HTTP.sys errors, often useful for scanning and exploit attempts. Log Parser has an `HTTPERR` input format. Include as `HOSTNAME-IIS-HTTPERR.csv`.
- `inetpub\logs\FailedReqLogFiles\W3SVC*\fr*.xml`: Failed Request Tracing. Copy only (see section 5).

## 4. Parsing logs to CSV

One Log Parser run per service folder, so one bad service does not stop the others.

```text
LogParser.exe "SELECT * INTO '<out>\HOSTNAME-IIS-W3SVC1.csv' FROM '<svc>\*.log'" -i:W3C -o:CSV -iCodepage:65001 -e:-1 -stats:OFF
```

Notes:

- Quote both paths inside the SQL with single quotes. Velociraptor and mounted image paths can have spaces and `%`.
- With a mix of W3C and non-W3C files in one folder, a wildcard would feed the wrong files to the parser. In that case, list the W3C files explicitly in `FROM`, comma-separated. If that makes the command line too long, stage the W3C files under `IIS\LogParser\_Working\stage\<Service>` and use the wildcard there.
- `-iCodepage:65001` for `u_` files (UTF-8). Without it, non-ASCII URLs and user names get mangled.
- `-e:-1` so that malformed lines do not stop the run. Log Parser writes the parse warnings to stdout; save stdout and stderr with `Save-IbisToolOutputForFailure` on failure, and always keep a short `_Working\<Service>.stdout.txt`.
- The W3C input adds a `LogFilename` and row-number column, so each CSV row can be traced back to its source file and line.
- IIS W3C `date` and `time` are in UTC by default. Put that in the module hint and the summary JSON.
- Output: `IIS\LogParser\HOSTNAME-IIS-<Service>.csv`. With a blank hostname: `IIS-<Service>.csv`.
- An empty CSV with only a header: `Completed With Warnings`.

### Test results: Log Parser 2.2.10 and damaged logs (2026-12-12)

Tested with small hand-made logs. These change the design.

| Case | `-i:W3C` | `-i:IISW3C` |
|---|---|---|
| Clean file, spaces and `%3A` in the path, explicit file list | OK | OK |
| Last line cut short (log copied while IIS was writing) | **Stops. No CSV at all.** `Error: Log row too long`, exit `-2147221020` (`0x800401E4`). `-e:-1` does not help. | Parse error, exit 1, good rows kept |
| Short broken line in the middle | **No error.** The broken line is joined to the next good line, so that good row is lost. | Parse error, exit 1, row dropped |
| Extra fields on a line | No error. Extras are joined into the last column. | Parse error, row dropped |
| `#Fields` changes part way through | **No error.** Keeps the first column set. Later values are joined into the last column (`sc-status` = `200 5`). | OK, fixed IIS column set |
| FTP log fields (`x-session`, `x-fullpath`) | OK | **0 rows, exit 1.** Whole file lost. |
| Custom field (`X-Forwarded-For`) | OK | **0 rows, exit 1.** Whole file lost. |
| `-separator:space` | Same results as the default | n/a |

Conclusions:

- `IISW3C` is not safe: it silently drops every row of a log with a field it does not know, which includes all FTP logs and any site that logs `X-Forwarded-For`.
- `W3C` is the right input format, but Log Parser alone can lose or corrupt rows without an error. Ibis must check the logs first.
- Log Parser exit codes are HRESULTs. A negative code such as `0x800401E4` is an error report, not a crash, so `Format-IbisProcessExitCode` must not call it a crash for this tool.
- An existing CSV is overwritten on a re-run (tested).

### Chosen approach: check, then fix copies (implemented)

The analyst chose this on 2026-12-12.

1. A small C# scanner (`IbisIis.W3CLog`, compiled once per session with `Add-Type`) reads each log as bytes, so nothing is re-encoded. It records every row whose field count does not match the active `#Fields` line, rows before any `#Fields`, rows with NUL bytes, and lines over 1 MB.
2. Clean files are read where they are.
3. A file with bad rows, more than one `#Fields` set, a path over 240 characters, or a `'` in its path gets a fixed copy under `_Working\stage\<Service>\part<N>`. Each removed line becomes `#Remark: line removed by Ibis`, so Log Parser's `RowNumber` still matches the line number in the source file.
4. One CSV per `#Fields` set: `HOSTNAME-IIS-W3SVC1.csv`, then `HOSTNAME-IIS-W3SVC1-part2.csv`.
5. Bad rows go to `HOSTNAME-IIS-<Service>-RejectedRows.csv` (source file, line number, reason, text; first 1000 per file).
6. Ibis compares Log Parser's `Elements output` with its own count of good rows, and warns on a mismatch.
7. `-oCodepage:65001` is always passed, because without it non-ASCII text such as `é` is damaged in the CSV.

### Edge cases to handle

- **32-bit file system redirection.** `LogParser.exe` is 32-bit. If the source root is the live `C:\`, a 32-bit process that reads `C:\Windows\System32\LogFiles\HTTPERR` is redirected to `SysWOW64`. Mounted images on other letters are not affected. When the source is the live system drive, read through `C:\Windows\Sysnative\...` or stage a copy first.
- **Long paths.** Log Parser is not long-path aware. When a source path is longer than about 240 characters, stage the files under a short `_Working` path.
- **Changed `#Fields` mid-folder.** An admin can add log fields, so later files have more columns. Log Parser W3C handles new `#Fields` directives, but test that the CSV keeps all columns. If it does not, fall back to one CSV per distinct field set: `HOSTNAME-IIS-W3SVC1-part2.csv`.
- **Very large folders.** Years of logs can produce multi-GB CSVs. That is fine for CSV, but log the file count and total size before the run so the analyst knows what to expect. Cancel must kill `LogParser.exe` (existing runner behaviour).
- **Exit codes.** A non-zero exit fails that service only.

## 5. IIS config copy-out (`iis-config`)

No external tool. Copy (never move) into `IIS\Config`, keeping the relative path:

| Source | Why |
|---|---|
| `Windows\System32\inetsrv\config\applicationHost.config` | Sites, bindings, log folders, global native modules (IIS backdoor modules are registered here), handlers. |
| `Windows\System32\inetsrv\config\administration.config`, `redirection.config` | Shared config and redirection to a remote config. |
| `inetpub\history\CFGHISTORY_*\*.config` | Automatic config history. Shows when a module, handler or site was added. |
| `web.config` in each site `physicalPath` (from applicationHost.config) and `inetpub\wwwroot\web.config` | Per-site handlers and modules. A common persistence place. |
| `Windows\Microsoft.NET\Framework*\v*\Config\web.config` and `machine.config` | Machine-wide .NET settings. Optional; small files. |
| `inetpub\logs\FailedReqLogFiles` | Failed Request Tracing XML. |

Also write `HOSTNAME-IIS-Sites.csv` with one row per site: `Service` (for example `W3SVC1`), `SiteId`, `SiteName`, `Bindings`, `PhysicalPath`, `LogDirectory`, `LogFormat`, `PhysicalPathInEvidence` (true or false). The XML parsing is pure PowerShell and goes in `Ibis.Core.psm1`, so it can be tested.

Warn in the summary: `applicationHost.config` can hold encrypted app pool credentials. It stays in the case output only.

A missing `inetsrv\config` folder returns `Skipped` and creates no output folder.

## 6. GUI and config

Add to `config.json`, after the `Windows Event Logs` group:

```json
{ "id": "iis-config", "name": "IIS config copy-out", "group": "IIS logs",
  "hint": "Copies IIS config files, config history and web.config files, and writes a site table (W3SVC number to site name).",
  "enabledByDefault": true, "status": "implemented" },
{ "id": "iis-logparser", "name": "Log Parser (IIS logs to CSV)", "group": "IIS logs",
  "hint": "Runs Log Parser 2.2 once per IIS service folder (W3SVC, FTPSVC, ...) to write one CSV per service. Log times are UTC by default.",
  "enabledByDefault": true, "status": "implemented" }
```

- `iis-logparser` does not depend on `iis-config`. Both call the same `Get-IbisIisLogLocation` helper, so either can run alone.
- Add two `switch` cases in the single processing dispatch in `Ibis.Gui.psm1`. The existing test that every implemented module has a dispatch case will catch a miss.
- The Setup tab picks up the new tool from `tools/logparser.json`. No new control is needed. Guidance text: "Download Missing Tools unpacks the MSI. Nothing is installed."
- Add `Get-IbisIisToolOutputDirectory` (pattern of `Get-IbisWebHistoryToolOutputDirectory`) for `IIS\<Tool>`.

## 7. Output layout

```text
<Output>\HOSTNAME\IIS\
  Config\
    HOSTNAME-IIS-Sites.csv
    Windows\System32\inetsrv\config\applicationHost.config
    inetpub\history\CFGHISTORY_0000000012\applicationHost.config
    ...
    _Working\HOSTNAME-IIS-Config.json
  LogParser\
    HOSTNAME-IIS-W3SVC1.csv
    HOSTNAME-IIS-W3SVC2.csv
    HOSTNAME-IIS-FTPSVC1.csv
    HOSTNAME-IIS-HTTPERR.csv
    _Working\
      HOSTNAME-IIS-LogParser.json
      HOSTNAME-IIS-W3SVC1.stdout.txt
```

The summary JSON lists, per service: source folder, file count, total bytes, skipped files with reasons, command line, exit code, output CSV and row count.

## 8. Tests (Pester, no real tool or evidence)

- Tool definition parses. Expected path is `LogParser\LogParser.exe`.
- `Resolve-IbisToolPackageType` returns `msi` for the definition and for a `.msi` URL.
- `Get-IbisToolPublishSource` with `publishFromExecutableParent` picks the nested folder when a loose MSI sits beside it.
- `Test-IbisFileHash` passes and fails correctly.
- `Get-IbisIisLogLocation`: default folder, IIS 6 folder, Velociraptor roots, custom folder from a fixture `applicationHost.config`, off-evidence drive warning, deduplication, hidden folders.
- W3C detection by first line. Zero-byte and non-W3C files skipped with reasons.
- Log Parser argument builder: quoting with spaces, codepage, hostname and blank-hostname file names.
- Site table parser on a fixture config with two web sites and one FTP site.
- Modules return `Skipped` with no output folder when there is no IIS evidence.
- `iis-logparser` returns `Failed` and writes summary JSON when the tool is missing.
- Version test moves to `0.8.0`.

Add `tests\fixtures\iis\` with a small `applicationHost.config` and a few short fake `u_ex*.log` files.

## 9. Delivery order

1. Tool acquisition: `msi` package type, hash check, publish source change, `tools/logparser.json`, tests. Then check by hand on the VM that `msiexec /a` gives the expected folder layout. This is the one step that needs network access.
2. `iis-config` module and site table, with tests.
3. `iis-logparser` module, with tests.
4. `config.json`, dispatch cases, README, CHANGELOG, AGENTS module notes, version `0.8.0`.
5. Manual run against a real IIS triage collection.

## 10. Open decisions

1. **Input format: `-i:W3C` or `-i:IISW3C`.** `W3C` matches the analyst's current command and is generic. `IISW3C` knows IIS field types (for example `sc-status` as a number), which helps later SQL summaries. Recommendation: keep `W3C` for the CSV, because the CSV is the raw export.
2. **Old IIS and NCSA format logs.** Skip with a warning now, or parse them now with `-i:IIS` / `-i:NCSA`. Recommendation: skip with a warning for `v0.8.0`; they are rare on current servers.
