# Ibis

Ibis is a Windows PowerShell DFIR helper for analyst workstations: a bin chicken for Windows forensic artefacts. It can download and prepare a set of common forensic tools, then run selected first-pass parsing modules against a Windows evidence source such as a mounted disk image, Velociraptor collection, KAPE collection, or similar triage export.

Ibis is intended to speed up the early stages of analysis by producing a consistent, organised output folder. It does not replace analyst review, validation, or deeper case-specific examination.

Licensed under the Apache License, Version 2.0. Provided AS IS, without warranties or conditions of any kind. Use at your own risk.

## Status

Current version: `v0.8.7`

Ibis is pre-1.0 beta software. The current version and default settings are stored in `config.json`, and notable changes are recorded in `CHANGELOG.md`.

## Requirements

- Windows analyst VM or workstation.
- Windows PowerShell 5.1 or PowerShell 7.
- Microsoft Visual C++ Redistributable 2015+ x64 for several native DFIR tools.
- .NET 10 Desktop Runtime (x64) for the Eric Zimmerman tools. They ship as framework-dependent .NET 10 builds and will not start without it. Ibis checks for it under `Runtime prerequisites` on the `Setup tools` tab.
- Internet access for tool downloads and GitHub latest-release checks, unless tools are installed manually.
- Administrator rights if you want Ibis to add or remove Microsoft Defender exclusions.
- A read-only mounted image or a working copy of a triage collection is strongly recommended.

Ibis treats the evidence source as read-only and performs hive transaction replay against cached working copies. However, Ibis cannot control every behaviour of every external forensic tool. For best forensic hygiene, mount images read-only or process a copy of a triage pack.

## Getting the Files

Download the release ZIP, then extract it before you run anything.

Windows marks files that came from the internet with a "mark of the web" flag. If you extract the ZIP with the built-in Windows extractor (`Extract All` in File Explorer), that mark is copied onto every extracted file. PowerShell then treats the scripts as untrusted and shows security warnings, or refuses to run them, depending on your execution policy.

Pick one of the two options below.

### Option 1: Extract with 7-Zip (recommended)

7-Zip does not copy the mark of the web onto the extracted files, so there is nothing to clean up afterwards.

The simplest way is from File Explorer: right-click the ZIP, then choose `7-Zip` and `Extract to "Ibis\"`. On Windows 11 the `7-Zip` entry may sit under `Show more options`.

To do the same from a command line, note that the 7-Zip installer does not add `7z.exe` to `PATH`, so call it by its full path:

```powershell
& "$env:ProgramFiles\7-Zip\7z.exe" x Ibis.zip -oC:\Tools\Ibis
```

If 7-Zip was installed as 32-bit on a 64-bit host, it is under `${env:ProgramFiles(x86)}\7-Zip\7z.exe` instead.

Any archive tool that preserves this behaviour works. Only the built-in Windows extractor is a problem.

### Option 2: Unblock the Ibis files

If you already extracted with the Windows extractor, unblock the four Ibis files. From the project folder:

```powershell
Get-ChildItem -Path .\Ibis.cmd, .\Run-Ibis.ps1, .\modules\Ibis.Core.psm1, .\modules\Ibis.Gui.psm1 | Unblock-File
```

The four files are:

- `Ibis.cmd`
- `Run-Ibis.ps1`
- `modules\Ibis.Core.psm1`
- `modules\Ibis.Gui.psm1`

`Ibis.cmd` is in the list because a marked launcher raises a SmartScreen warning the moment you double-click it.

You can also right-click each file, choose `Properties`, tick `Unblock`, and click `OK`.

Unblocking the ZIP before extracting has the same effect:

```powershell
Unblock-File -Path .\Ibis.zip
```

If the GUI does start, the `Setup tools` tab reports any remaining internet-origin marks on Ibis files and offers to remove them after confirmation. Ibis does not change execution policy and does not bypass Group Policy, AppLocker, or WDAC.

## Quick Start

Extract the release as described in `Getting the Files` first, then double-click `Ibis.cmd` in the project folder.

`Ibis.cmd` saves you from opening a terminal and changing the execution policy by hand. It asks for Administrator rights first, because Defender exclusions and Windows long path support both need them. If you decline the prompt, Ibis still starts; only those two abilities are unavailable. Pass `/noadmin` to skip the prompt altogether.

The launcher runs `powershell.exe -NoProfile -ExecutionPolicy Bypass -File Run-Ibis.ps1`. The `Bypass` applies to that one process. It does not change the machine or user execution policy.

To start Ibis yourself instead, from the project folder:

```powershell
.\Run-Ibis.ps1
```

Typical workflow:

1. Open the `Setup tools` tab and confirm the tools folder, normally `C:\DFIR\Tools`.
2. Let Ibis check installed tools automatically, then use `Download Missing Tools` or `Guidance` as needed.
3. If running as Administrator, check/add Defender exclusions for tools that commonly trigger false positives.
4. Open the `Run tools` tab.
5. Select the evidence source root, for example a mounted Windows volume root or a triage folder containing `Windows` and `Users`. You can also select the collection folder above it. Ibis then finds the root inside, as described under Evidence Sources.
6. Select an output folder.
7. Extract the hostname from the offline SYSTEM hive or enter a hostname manually.
8. Select processing modules, or use Select All/Deselect All.
9. Click `Run selected modules`.
10. Review the output folder, session log, and per-module JSON summaries.

## GUI Tabs

- `Info`: overview, disclaimer, licence note, and Ibis logo.
- `Setup tools`: tools folder, then a numbered left column of machine preparation steps (PowerShell readiness, Defender exclusions, Windows long paths, runtime prerequisites) and a right column for tool management (tool checks, downloads, install assessments, selected-tool reinstall, guidance, Hayabusa rule updates).

Each setup step carries a status symbol in its title: a green tick when it is ready, an amber warning when it needs attention, and a red mark when it blocks work. The symbols are built from Unicode code points rather than written into the source, because Windows PowerShell reads a script without a byte order mark as ANSI.
- `Run tools`: source selection, output selection, hostname, module selection, progress, pause/resume, and cancel. Modules are listed under the artefact they read, in three columns: system and registry; Windows Event Logs and IIS logs; then browser history and USB artefacts. The tools that parse the same artefact sit together.
- `Settings`: completion notification settings, including the optional audible beep.
- `Logs`: current session log location with buttons to open the log file or logs folder.
- `About`: current version, changelog, and the support link.

The GUI keeps tool downloads, Hayabusa rule updates, and processing runs in background runspaces so the form remains responsive. Processing progress is reported through status text, progress bar updates, and a scrolling run log.

Cancelling a run stops the external tool that is running at the time, then ends the run. Partial output from a stopped tool may remain in the output folder, and the stop is recorded in the log and in the tool stderr capture. Closing the Ibis window while a run, download, or rule update is still going asks for confirmation first, because closing ends the background work immediately.

## Evidence Sources

Ibis expects the source root to resemble the root of a Windows volume or a preserved triage tree. Common paths include:

- `Windows\System32\config`
- `Windows\System32\winevt\Logs`
- `Windows\Prefetch`
- `Windows\appcompat\Programs`
- `Windows\System32\sru`
- `Windows\System32\LogFiles\Sum`
- `Windows\System32\inetsrv\config` and `inetpub` (IIS)
- `Users`

Velociraptor collections are also supported where artefacts are stored below uploaded paths such as `uploads\auto\C%3A` and NTFS special files below `uploads\ntfs\%5C%5C.%5CC%3A`.

You do not have to select the exact system root. When you run modules, check the evidence or extract the hostname, Ibis checks the selected folder first. If it is not a system root, Ibis looks up to six folders below it for a folder that holds `Windows` with `System32`, `Prefetch` or `appcompat`. It includes hidden folders and does not follow junctions or symbolic links. The Run log says which folder Ibis uses. Your selected path is not changed.

- A Velociraptor collection: Ibis uses `uploads\auto\C%3A` and still finds `$MFT` and `$J` in `uploads\ntfs\%5C%5C.%5CC%3A`. When both upload folders hold Windows files, they count as one collection, and Ibis uses the fuller one.
- A KAPE export: Ibis uses the drive folder, for example `KAPE\C`.
- More than one collection, for example a folder of several hosts: Ibis does not guess. It lists the roots it found and does not start. Select one of them.
- No root found: modules look in the selected folder only, as before, and the Run log says so.

The Juntei modules read the selected folder, because Juntei does its own search and also reads the `uploads\ntfs` files.

Missing artefacts are normal. Ibis usually records those modules as `Skipped` rather than treating the whole run as failed.

Ibis uses hidden-aware file and directory discovery where it enumerates artefacts, because hidden files and folders can be relevant to forensic analysis.

## Output Layout

Start with **HOSTNAME-Ibis-Results.html** in the host folder. It lists every module in the run, not only Juntei. Search for a filename, tool or computer, or choose a topic and status. The **IIS web activity** topic brings together site configuration, Log Parser output, Juntei requests and alerts when selected. **HOSTNAME-Ibis-Results.csv** contains the same entries with paths relative to the host folder. Move the whole folder to preserve links.

The index uses this run's module results, file audit and Juntei tasks. For tools without a file list, the module link may open a directory containing older files. Consult the module log to check coverage. Skipped, failed and unselected modules do not link to previous results. A run without output leaves any earlier index untouched. Check the timestamp and Run log. Ibis uses a different filename if the usual names contain unrelated files.

Outputs are grouped by hostname when a hostname is supplied:

```text
C:\Export\HOSTNAME\<Module>\...
```

Windows Event Log processors keep their final results in separate folders:

```text
C:\Export\HOSTNAME\EventLogs\EvtxECmd\
C:\Export\HOSTNAME\EventLogs\DuckDB\
C:\Export\HOSTNAME\EventLogs\Hayabusa\
C:\Export\HOSTNAME\EventLogs\Takajo\
C:\Export\HOSTNAME\EventLogs\Chainsaw\
```

Browser-history processors likewise retain separate results beneath one parent folder:

```text
C:\Export\HOSTNAME\WebHistory\BrowsingHistoryView\
C:\Export\HOSTNAME\WebHistory\ForensicWebHistory\
```

USB processors do the same, because more than one tool now reads the same USB artefacts:

```text
C:\Export\HOSTNAME\USB\ParseUSBs\
C:\Export\HOSTNAME\USB\Boobook\
```

IIS results sit beneath one parent folder too:

```text
C:\Export\HOSTNAME\IIS\Config\
C:\Export\HOSTNAME\IIS\LogParser\
C:\Export\HOSTNAME\IIS\Juntei\Sites\
```

If the selected output path is already the host folder, Ibis avoids creating duplicate paths such as `HOSTNAME\HOSTNAME`. If the hostname field is blank, Ibis writes directly under the selected output folder and omits the hostname prefix from output filenames.

Most analyst-facing output files use:

```text
HOSTNAME-Tool-Or-Module-Description.ext
```

Examples:

- `HOSTNAME-RR-System-Summary.txt`
- `HOSTNAME-RR-System-Summary.json`
- `HOSTNAME-EZ-Amcache.csv`
- `HOSTNAME-SrumECmd-AppResourceUseInfo_Output.csv`
- `EventLogs\Hayabusa\HOSTNAME-Hayabusa-EventLogs-SuperVerbose.jsonl`
- `EventLogs\Takajo\HOSTNAME-Takajo-stack-logons.csv`
- `WebHistory\BrowsingHistoryView\HOSTNAME-BrowsingHistoryView-All-Users.csv`
- `WebHistory\ForensicWebHistory\HOSTNAME-ForensicWebHistory-results.csv`
- `HOSTNAME-MFTECmd-MFT-Output.csv`
- `USB\ParseUSBs\HOSTNAME-ParseUSBs-usb-info.csv`
- `USB\ParseUSBs\_Working\HOSTNAME-ParseUSBs-Log.txt`
- `USB\Boobook\report.html`
- `IIS\Config\HOSTNAME-IIS-Sites.csv`
- `IIS\LogParser\HOSTNAME-IIS-W3SVC1.csv`
- `IIS\LogParser\HOSTNAME-IIS-W3SVC1-RejectedRows.csv`
- `IIS\LogParser\HOSTNAME-IIS-W3SVC1-Parts-Explained.txt`

Intermediate files, rendered SQL, stderr captures, copied hives, and helper outputs are stored under `_Working` folders where practical. Empty Takajo workspaces are removed after processing.

A module that fails outright writes no summary of its own, so Ibis records one for it in `_Ibis-Failures\HOSTNAME-<module>-Failure.json` under the output root. It holds the module id and name, the error message, the exception type, the script stack trace, and the source, tools, and output paths used. The run log names the file. Every selected module therefore accounts for itself in the output folder, whether it succeeded or not.

## Processing Modules

All processing modules are enabled by default in `config.json`. They can be selected or deselected in the `Run tools` tab.

### System Summary

Uses RegRipper against offline registry hives to extract core host details such as hostname, Windows version/build, install date, last shutdown, timezone, and IP/domain information.

### Velociraptor Results Copy-Out

Looks for a nearby Velociraptor `Results` folder and copies it into the case output when present.

### Windows Registry Hives

Copies Windows system hives and transaction logs into a working cache, checks whether hives are dirty, attempts transaction replay with Eric Zimmerman's `rla.exe`, then processes cached copies with RegRipper. Source evidence is not modified.

### Amcache

Prepares `Windows\appcompat\Programs\Amcache.hve`, then runs AmcacheParser and RegRipper outputs.

### AppCompatCache / ShimCache

Prepares the offline `SYSTEM` hive and runs AppCompatCacheParser.

### Prefetch

Runs PECmd against `Windows\Prefetch`. Timestamp-prefixed PECmd outputs are renamed into the hostname-based format.

### NTFS Metadata

Uses MFTECmd to process `$MFT` and, where found, USN Journal `$J`. Ibis searches mounted image roots and Velociraptor NTFS upload locations, including common extracted names such as `$UsnJrnl%3A$J`, `$UsnJrnl_$J`, `$UsnJrnl-$J`, and standalone `$J` files within `$Extend`.

When both are present, Ibis runs MFTECmd once: `-f $J -m $MFT`. MFTECmd 2026.10 and later uses `-m` to fill in `$J` parent paths and also writes the full `$MFT` CSV, which Ibis renames to `HOSTNAME-MFTECmd-MFT-Output.csv`. If that pass writes no `$MFT` CSV (an older MFTECmd, a failed pass, or no USN records), Ibis runs a separate `$MFT` pass. An empty `$J` is skipped with a message, and `$MFT` is still processed.

### SRUM

Runs SrumECmd against `Windows\System32\sru\SRUDB.dat` with a prepared `SOFTWARE` hive. Timestamp-prefixed SrumECmd outputs are renamed into the hostname-based format.

### User Artefacts

Processes all discovered user profile folders, including default/system profiles. Modules include RegRipper user hive output, Jump Lists, Recent LNKs, ShellBags, PSReadLine history, Run keys, and UserAssist. User artefact processing isolates failures per user and artefact so a failure in one parser does not stop later artefacts or later user profiles. Progress/log entries are emitted as each user artefact step runs, keeping each profile's entries together before the next profile starts.

### Windows Event Logs

Runs EvtxECmd against `Windows\System32\winevt\Logs`.

### DuckDB Event Log Summaries

Optional sub-module of Windows Event Logs. It consumes EvtxECmd CSV output and runs editable SQL templates from `queries\eventlogs` to produce summary CSVs such as user-session activity and outbound RDP pivots. The user-session timeline includes logon/logoff, lock/unlock, screen saver, Window Station/RDP session, privilege, authentication, and system-boundary evidence while retaining source provenance and correlation identifiers.

### Hayabusa

Runs Hayabusa against Windows event logs and produces a super-verbose JSONL timeline, plus a CSV timeline. The `Setup tools` tab can also run Hayabusa's rule update workflow.

Hayabusa 4.0.0 replaced the `csv-timeline` and `json-timeline` commands with a single `dfir-timeline` command selected by `-t csv|json|jsonl`, and renamed `--ISO-8601` to `--iso-8601`. Ibis supports both eras. It asks the installed executable which commands it has, then builds the matching arguments, so Hayabusa 3.x and 4.x both work with no configuration. The detected version, the command used, and how it was detected are recorded in the Hayabusa summary JSON.

Ibis always passes `-C`. Without it Hayabusa refuses to overwrite an existing timeline but still exits with code 0 and writes nothing, so re-running a host into the same output folder would silently keep the previous timeline.

### Takajo

Consumes Hayabusa JSONL output. Takajo is disabled unless Hayabusa is selected. Ibis runs `automagic` plus explicit stack commands and backs up any existing Takajo output folder first because Takajo will not write into an existing output directory. Its summary is kept with the Takajo results; an empty temporary workspace is removed after processing.

Ibis passes `--skipProgressBar` by its long option name. Takajo maps the short `-s` to `skipProgressBar` for most commands but to `sourceUsers` for `stack-users`, and a progress bar crashes Takajo when Ibis redirects the console.

A stack command that finds nothing writes no CSV. Ibis records that as a warning, not a failure. When Takajo writes anything to stderr, Ibis saves it to `EventLogs\Takajo\_Working\HOSTNAME-Takajo-<mode>.stderr.txt` and puts a short excerpt in the summary JSON.

### Chainsaw

Runs Chainsaw against Windows event logs using bundled rule content. Outputs are staged and normalised to hostname-based event log files.

### User Access Logs / SUM

Runs SumECmd against `Windows\System32\LogFiles\Sum`. Timestamp-prefixed SumECmd outputs are renamed into the hostname-based format. These artefacts are normally found on Windows Server systems.

### IIS Config Copy-Out

Copies IIS configuration into `IIS\Config`, keeping each file's original folder path below the source root:

- `applicationHost.config` and the other `.config` files in `Windows\System32\inetsrv\config`. Sites, bindings, log folders, and the global native modules list live here; a malicious IIS module is registered in this file.
- The IIS config history, `inetpub\history\CFGHISTORY_*`. IIS keeps these copies itself, so they can show when a module, handler, or site was added.
- Every `web.config` under each site's web root (from `applicationHost.config`) and under `inetpub\wwwroot`, including hidden files.
- The .NET Framework `web.config` and `machine.config`.
- Failed Request Tracing files, from `inetpub\logs\FailedReqLogFiles` and any trace folder named in the config.

It also writes `HOSTNAME-IIS-Sites.csv`, with one row per log service: the service folder name (`W3SVC1`, `FTPSVC3`), site id and name, bindings, web root, log format and log folder, and whether the web root and log folder are in this evidence. A site that logs to another drive (for example `D:\IISLogs`) or a share is named in a warning, so you know to collect that volume. Ibis also warns when `applicationHost.config` holds stored credentials. The summary JSON records a SHA-256 for every copied file. Ibis reads the XML with DTD processing turned off. No external tool is used.

### Juntei (full collection)

Under **Cross-artefact analysis**, select **Juntei (full collection)** to run `auto-parse` against the selected source. Its name has a warning symbol: hover over it to read why. Juntei reports nothing until it ends, so every 30 seconds Ibis writes a line in the Run log with the elapsed time, the files and data Juntei has written so far, and the newest file. Juntei parses everything below the selected folder. If you select a whole Velociraptor collection, that includes `$MFT` and the USN journal from `uploads\ntfs`, so the run takes longer, the output is larger, and the sorted timeline needs more free space. All Juntei modules start unchecked. Full parsing can take time and produce sensitive account, mail, browser and screen records. Protect the output directory. The **Juntei Sigma** switch applies to IIS requests in both parsing modules.

Choose a mounted Windows volume or an exported collection such as KAPE or Velociraptor. Juntei looks for a Windows folder containing System32, Prefetch or AppCompat within ten levels. Use the separate IIS module for web-only exports. The full pass reads the original collection independently of Ibis's hive preparation. It does not need the other Ibis parsers.

Open the HTML file in `Juntei\Parsed` for tables and parser logs grouped by computer and category. The filename includes a run identifier. Native CSVs, UTC timestamps, `manifest.json` and `manifest.csv` stay together. Compare the reported host and evidence path before relating the results to another tool. Keep the computer subdirectories intact even when a name matches the outer Ibis hostname.

If both modules are selected, Ibis compares the current collection's IIS request paths, original line numbers and counts with the W3C logs. It links to the collection index for covered services. A missing rotation, repeated or out-of-order source line, unknown CSV layout or uncertain identity triggers separate site processing. Use the site results in that case and avoid adding counts from both passes.

When Juntei reports malformed rows, Ibis marks coverage as partial and keeps the usable tables. Check the parser log and original W3C lines. A zero match count covers only the parsed requests.

Failed or cancelled collection runs remain in `Juntei\_Working\<run id>`. If a failed run has a validated manifest with successful tasks and a reported task failure, open the partial report from the host results index or look for `Juntei-Partial.html` under that run's `Parsed` folder. Review the successful tables and check the failed tasks' parser logs. The collection stays **Failed**. Ibis excludes it from timeline sorting and IIS reuse. A missing artefact does not establish absence of activity.

If you keep an index open in another application during a rerun, check the run log for the current filenames. A lock can cause Ibis to publish a new, uniquely named HTML and CSV pair. Earlier index files under `_Working` are for troubleshooting and their relative links may no longer resolve.

### Juntei sorted timeline

Select **Juntei (full collection)** first, then **Juntei sorted timeline**. Ibis checks this run's collection identity, manifest and executable hash, invokes `super-timeline --sort` and verifies the compressed CSV before publishing `Juntei\Parsed\HOSTNAME-Juntei-SuperTimeline.csv.gz`. Extract the gzip file to read the UTC CSV. Filter on Comp when the collection contains several computers.

Only timed records from the full Juntei pass are eligible. IIS Sigma alerts are included when available. Routine requests, separate site passes and Hayabusa results are excluded. Zero events can be a valid result. The run log gives event and untimed counts when Juntei reports them.

Its name has a warning symbol too: the sort is slow and needs a lot of temporary disk space. In a test, 1.2 GB of tables needed 9 GB of temporary space and took about 2.5 minutes. A larger `--memory-limit` made no difference, so Ibis keeps Juntei's default. Allow temporary disk space for sorting. Ibis uses `Juntei\_Working` or the selected output root's `_Working` when Juntei 1.3.0 mistakes a matching host folder name for evidence. If the selected output folder itself has the same name as the source, select the parent output folder and retain the hostname. Failed and cancelled sorts leave diagnostics and any partial files in working storage.

Before sorting, Ibis estimates temporary space at ten times the size of the unique successful CSV tables, excluding routine IIS requests, plus 1 GiB. Actual use varies. If space is low or unavailable to check, the GUI offers to continue. The default and unattended behaviour is to skip just the timeline. The timeline JSON summary records the estimate, available space and decision under `SpaceCheck`.

### Juntei Persistence Hunter

Under **Startup and persistence**, select **Juntei Persistence Hunter** to hunt independently of full parsing. **Options** sets the minimum severity (default Medium), optional YAML allow/block profile, timestamp correlation and per-check coverage CSV. Settings apply to this module for the current session. They apply only to the report under `Persistence\Juntei`. The full collection runs its own hunt and keeps every severity in `Juntei\Parsed\<computer>\Persistence\PersistenceHunter.csv`, so low and info findings there are expected. A custom profile replaces Juntei's bundled profile. Leave the field blank to use the bundled profile.

Open **HOSTNAME-PersistenceHunter.html** under `Persistence\Juntei` or follow the link in the host results index. Search all fields, combine severity, ATT&CK and file status filters, and expand a path to inspect provenance, timestamps, hashes and signer details. The findings CSV retains all returned fields. An unavailable signature is not evidence of an unsigned file. A missing or unresolved path can reflect sparse collection.

Coverage and timestamp correlation default to on. Review **HOSTNAME-PersistenceHunter-Coverage.csv** for partial, uncollected or failed checks, even with zero candidates. The full collection lacks this CSV, so coverage requires a separate hunt. With coverage off, default profile and correlation on, Ibis can filter the current complete collection's all-severity tables instead. Reused source paths are relative to each collected host. Standalone results can contain absolute paths. Check the summary under `Persistence\_Working` for the command or reused tables.

### Juntei (IIS access logs)

Use **Setup tools** and **Download Missing Tools** for the Windows x64 build. To refresh its embedded web rules, select Juntei and click **Update Juntei and bundled rules**. This reinstalls the latest release, even if already current. The Hayabusa rules button is separate.

On **Run tools**, select **Juntei (IIS access logs)**. The **Juntei Sigma (IIS)** checkbox directly beneath it controls offline web scanning for both this parser and the full collection. Leave it checked for NemesIIS and IIS2Bleed scanning, or clear it for parsing alone. Requires Juntei 1.3.0 or later. Neither Log Parser nor IIS config copy-out needs to be selected.

Ibis reads the original web logs in each W3SVC service directory together, including rotated logs. Choose the evidence volume, a LogFiles folder containing W3SVC folders or a W3SVC folder itself. Keep different sites separate. Use Log Parser for FTP, SMTP, NNTP and HTTPERR.

Open `IIS\Juntei\Sites\HOSTNAME-Juntei-IIS.html` for links to the native CSVs. Check SourceFile and SourceLine against the original W3C request. A match can be an unsuccessful probe. Review the response and host evidence before drawing conclusions. Missing alerts output does not establish that no requests matched.

Each attempt with eligible logs archives the previous managed Sites folder beneath `IIS\Juntei\_Working\<run id>`. That folder also holds the JSON summary, binary hash, command lines, diagnostics and incomplete output. A skipped run leaves earlier files untouched. Check the current run log.

### Log Parser (IIS Logs to CSV)

Runs Microsoft Log Parser 2.2 over IIS logs and writes one CSV per service, for example `IIS\LogParser\HOSTNAME-IIS-W3SVC1.csv`. It looks for service folders (`W3SVC`, `FTPSVC`, `SMTPSVC`, and older names such as `MSFTPSVC`) in `inetpub\logs\LogFiles`, in the IIS 6 folder `Windows\System32\LogFiles`, and in any log folder named in `applicationHost.config`, plus `Windows\System32\LogFiles\HTTPERR`.

For a clean folder the command is the one analysts run by hand:

```text
LogParser.exe "SELECT * INTO 'HOSTNAME-IIS-W3SVC1.csv' FROM '<folder>\u_ex261129.log', ..." -i:W3C -o:CSV -oCodepage:65001 -e:-1 -iCodepage:65001
```

Log Parser's `-i:W3C` input loses data on damaged logs without an error. It joins a short row to the next row, pushes extra fields into the last column, keeps the first `#Fields` set for a whole file, and writes no CSV at all when the last line is cut off. (`-i:IISW3C` is worse: it returns no rows for FTP logs or any log with a custom field.) So Ibis checks every log first:

- Clean logs are read where they are.
- A log with bad rows, more than one `#Fields` set, a path over 240 characters, or a `'` in its path gets a fixed copy under `IIS\LogParser\_Working\stage`. Each removed line becomes a `#Remark` line, so the `RowNumber` column still matches the line in the original file. For these rows `LogFilename` points at the fixed copy; the summary JSON maps each copy back to its source.
- When the `#Fields` set changes, each set gets its own CSV: `HOSTNAME-IIS-W3SVC1.csv`, then `HOSTNAME-IIS-W3SVC1-part2.csv`. A note beside them, `HOSTNAME-IIS-W3SVC1-Parts-Explained.txt`, says why there is more than one CSV, and for each part gives the columns, the row count, and the file and line where that set of columns first appears. A change of logged fields means the IIS logging settings were changed, which can be worth following up.
- Every removed row is listed in `HOSTNAME-IIS-<Service>-RejectedRows.csv` with its file, line number, reason, and text. Broken rows can be worth reading: they are sometimes attack traffic.
- Zero-byte logs and logs that are not W3C text (IIS native, NCSA, binary) are skipped and listed in the summary JSON.
- Ibis compares Log Parser's row count with its own count of good rows and warns when they differ.

IIS W3C log dates and times are UTC unless the site was set to use local time for rollover.

### Browser History

Runs NirSoft BrowsingHistoryView against offline user browser history artefacts. Its results are written beneath `WebHistory\BrowsingHistoryView`.

### Forensic Webhistory

Runs `forensic-webhistory scan -d <source> -o <output> --date-format iso` to provide an additional browser history parser with ISO date output. Its results are written beneath `WebHistory\ForensicWebHistory`.

### ParseUSBs

Runs parseusbs to extract USB artefact information without writing to the evidence source. Ibis creates a selective, volume-shaped copy in `USB\ParseUSBs\_Working\ParseUSBs-Evidence-Staging`: system hives and transaction logs, each available `NTUSER.dat` and its logs, user LNK files, and the two USB-relevant event logs when present. Read-only attributes are cleared on the copies so the tool can replay transactions there instead of failing. parseusbs then runs once, in volume mode, against that staging directory. Any hive replay, permission change, or `.restored` file it produces stays in the staging area and the source evidence is unchanged.

Velociraptor percent-encodes the `%` in event log channel names, so `Microsoft-Windows-Partition%4Diagnostic.evtx` is collected as `Microsoft-Windows-Partition%254Diagnostic.evtx`. Ibis accepts either form and stages it under the canonical Windows name, because parseusbs looks for that exact name. The selected name and discovery method are recorded in the USB summary JSON.

Ibis does not use parseusbs explicit hive mode (`-s` / `-w` / `-u`). Version 1.8 crashes in that mode with `NameError: name 'userfolders' is not defined`, even when given the syntax from its own help text, so it can produce no output. Volume mode covers the same registry hives and adds the USB event logs and user LNK files.

When parseusbs finds no USB device connections it writes no CSV. Ibis reports that as a completed result with an explicit "no USB device connections were observed" message, not as a failure. The module is labelled `ParseUSBs` in the GUI.

### Boobook

Runs Boobook over the same evidence source to produce a self-contained analyst report of USB device activity, alongside CSV and JSONL of every device, event, and correlation. Boobook reads the evidence directly rather than through a staging copy, and it recovers hives into its own scratch area, which it removes at the end of the run.

Ibis runs Boobook with `-in-place`, so the results land in `USB\Boobook` rather than in a timestamped run directory Ibis did not name. Boobook refuses `-in-place` into a folder that already holds anything, which is what stops one run writing over another. Ibis therefore moves an earlier Boobook result into `USB\_Boobook-Output-Backups` before it starts, rather than deleting it. `report.html` is the file to open first; `manifest.json` records what was read, what was written, and every hash.

Boobook and ParseUSBs read overlapping artefacts and are both worth running: they disagree usefully, and a device reported by one and not the other is worth knowing about.

## Tool Management

Tool definitions live in `tools/*.json`. They define the tool ID, expected executable path, install directory, download source, manual URL, package type, and any known quirks.

Current tool set includes:

- Eric Zimmerman tools: AmcacheParser, AppCompatCacheParser, EvtxECmd, JLECmd, LECmd, MFTECmd, PECmd, rla, SBECmd, SrumECmd, SumECmd.
- RegRipper.
- Hayabusa.
- Takajo.
- [Juntei](https://github.com/Yamato-Security/juntei/releases/latest).
- Chainsaw.
- DuckDB CLI.
- NirSoft BrowsingHistoryView.
- forensic-webhistory.
- parseusbs.
- Boobook.
- Microsoft Log Parser 2.2.

Ibis supports direct downloads and GitHub latest-release downloads where configured. Installs are staged before publishing to avoid extracting over partial installs. Defender-sensitive tools are staged under their install directory rather than `%TEMP%` where possible, using short `_s\<id>\d` and `_s\<id>\x` staging paths to reduce path-length pressure.

ZIP extraction tries PowerShell `Expand-Archive`, then a .NET fallback, then 7-Zip if `7z.exe` or `7za.exe` is available. `.tar.gz` releases are extracted with the `tar.exe` that ships with Windows 10 1803 and later, falling back to 7-Zip.

MSI packages, such as Log Parser, are unpacked with `msiexec /a` (an administrative install): the files are extracted, nothing is registered, nothing is written to Program Files, and administrator rights are not needed. A tool definition can carry a `sha256`; a download that does not match installs nothing. If you already have Log Parser installed in `C:\Program Files (x86)\Log Parser 2.2`, you can instead copy that folder's contents into `LogParser` under the tools folder.

A tool that uses a GitHub latest-release download may list more than one asset name. Ibis tries them in order and takes the package type from the asset it matched, so an upstream rename or a change of archive format does not break the download. The `Setup tools` tab also includes admin-only controls for the Windows `LongPathsEnabled` registry setting, which may require a restart before every process observes the change.

Some tools require the Microsoft Visual C++ Redistributable 2015+ x64 runtime. Ibis checks for it on the `Setup tools` tab and links to Microsoft's supported download page. On a fresh analyst VM, it can often be installed with:

```powershell
winget install -e --id Microsoft.VCRedist.2015+.x64
```

The Eric Zimmerman tools need the .NET 10 Desktop Runtime (x64). Ibis checks for it in the same `Runtime prerequisites` step and links to Microsoft's download page. On a fresh analyst VM:

```powershell
winget install -e --id Microsoft.DotNet.DesktopRuntime.10
```

Before downloads, Ibis checks that a fresh background PowerShell runspace can import its core module. The Setup tools tab also identifies execution-policy warnings and internet-origin marks on Ibis files. When a trusted local checkout is marked as downloaded from the internet, Ibis can remove that mark after confirmation. Ibis will not change execution policy or attempt to bypass Group Policy or application-control policy.

## Defender Exclusions

Tools and rule sets such as Chainsaw, Hayabusa, and Takajo may trigger Defender false positives. The `Setup tools` tab can check, add, and remove recommended folder exclusions based on tool metadata.

Standard-user Defender checks may be incomplete. Administrator rights are required to add or remove exclusions.

## Logging

Each GUI session creates a timestamped log under `logs` using an ISO-style filename such as:

```text
2026-04-27T07-55-00Z.log
```

Logs include:

- GUI actions and status messages.
- Processing progress.
- End-of-run processing summaries showing worked, failed, and skipped module counts plus failed and skipped item names/reasons, including nested per-user artefact failures/skips.
- Command line hints for external tools.
- Concurrent stdout/stderr capture for external tools so noisy tools do not hang on full output pipes.
- Move/rename hints emitted during the relevant module rather than replayed at run completion.
- User artefact progress emitted in profile order so per-user artefact entries remain grouped in the log.
- File creation, move, rename, update, and removal audit events where Ibis performs them.
- Shutdown entry when the GUI closes.

The `Logs` tab can open the current log file or the logs directory.

## Configuration

`config.json` stores:

- Application name and version.
- Shared, generic default tools, source, and output paths.
- Default hostname placeholder.
- Completion beep setting.
- Processing module list, labels, hover hints, default enabled state, and implementation status.

Ibis keeps the shared `config.json` defaults generic. When changed in the GUI, tools/source/output paths and the completion-beep setting are saved to the local, Git-ignored `config.local.json` so the next launch resumes from the previous choices without placing case paths in the repository.

## Development and Tests

Pester tests cover the non-GUI core logic and should pass in both PowerShell 7 and Windows PowerShell 5.1.

PowerShell 7:

```powershell
Import-Module .\modules\Ibis.Core.psm1 -Force
Import-Module .\modules\Ibis.Gui.psm1 -Force
Invoke-Pester -Path .\tests -PassThru | Select-Object TotalCount, PassedCount, FailedCount
```

Windows PowerShell 5.1:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Set-Location 'C:\Tools\Ibis'; Import-Module .\modules\Ibis.Core.psm1 -Force; Import-Module .\modules\Ibis.Gui.psm1 -Force; Invoke-Pester -Path .\tests -PassThru | Select-Object TotalCount, PassedCount, FailedCount"
```

As of `v0.8.7`, both test runs pass with `402` tests.

The Juntei Pester tests use synthetic service folders and simulated tool responses. For an offline check with an installed Juntei, run `.\tests\manual\Verify-Juntei.ps1 -ToolsRoot C:\DFIR\Tools`. It creates synthetic files under TestResults, checks both Sigma settings, verifies result links and source hashes, and retains its output for inspection.

`tests\manual` holds slower whole-module checks that are run by hand rather than as part of the Pester suite. `Verify-ParseUsbContainment.ps1` proves the ParseUSBs module cannot alter source evidence: it builds a synthetic read-only evidence tree, substitutes a stand-in parser that records its command line, runs the module, and compares a SHA-256 and last-write snapshot of the source tree taken before and after. It needs Windows PowerShell 5.1 and no real tools, evidence, or network access.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\manual\Verify-ParseUsbContainment.ps1
```

## Support

If you find Ibis useful, feel free to [BuyMeACoffee](https://buymeacoffee.com/bloggz), but there is no obligation. There is also a Sponsor button at the top of the repository page.

Ibis is free and Apache-2.0 licensed, and it stays that way. Supporting it buys no priority, no support obligation, and no influence over what Ibis does.
