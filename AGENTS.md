# Agent Instructions

## Project Intent

Ibis is a Windows PowerShell DFIR orchestration tool. It prepares common forensic tooling and runs selected first-pass processing modules against Windows evidence from mounted disk images, Velociraptor/KAPE triage collections, or similar exports.

The project is a fresh build from scratch. It utilises proven analyst workflow knowledge, command lines, and edge cases while keeping the implementation maintainable, testable, and extendable.

Current version: `v0.8.7`.

## Build From Scratch Shape

If starting again, build toward this structure:

- `Ibis.cmd`: double-click launcher. Asks for elevation, then runs `Run-Ibis.ps1` with a process-only execution policy. Keep it CRLF, ASCII, and able to start Ibis when elevation is declined.
- `Run-Ibis.ps1`: thin launcher.
- `config.json`: app metadata, defaults, completion setting, and processing module metadata.
- `CHANGELOG.md`: release history.
- `LICENSE`: Apache 2.0 licence.
- `tools/*.json`: one tool definition per external dependency.
- `queries/eventlogs/*.sql`: editable DuckDB event log summary SQL templates.
- `modules/Ibis.Core.psm1`: testable non-GUI logic.
- `modules/Ibis.Gui.psm1`: Windows Forms GUI and runspace orchestration.
- `tests/Ibis.Core.Tests.ps1`: Pester tests for GUI-independent logic.
- `logs/`: runtime session logs, ignored by git if required.

Keep GUI/state handling separate from processing logic. If behaviour can be tested without opening the GUI, put it in `Ibis.Core.psm1`.

## Product Principles

- Keep the analyst in control.
- Prefer clear status, logs, warnings, command line hints, and manual rerun paths over silent failure.
- Treat missing artefacts as normal; return `Skipped` where possible.
- Treat missing tools or failed external commands as module `Failed`, but do not stop unrelated modules.
- For multi-profile/multi-artefact modules, isolate failures at the smallest practical unit so one failed artefact does not stop later artefacts or profiles.
- Use hidden-aware discovery (`-Force`) when enumerating evidence artefacts; hidden files and folders may be deliberate attacker tradecraft.
- Treat external DFIR tools as explicit dependencies with metadata.
- Make adding a tool or processing module straightforward.
- Do not modify source evidence directly.
- Optimise for Windows analyst VMs first.

## PowerShell Compatibility

Support Windows PowerShell 5.1 where practical. Also support PowerShell 7 during development.

Avoid PowerShell 7-only patterns unless there is a strong reason. Watch for:

- `Join-Path` against non-existent drives in tests; use `[System.IO.Path]::Combine()` for offline paths such as `E:\Evidence\Users`.
- Automatic variable names such as `$event` and `$matches`; use more specific names.
- GUI code that requires Windows-only APIs.
- Text encoding differences from external tools; normalise GUI display text at the edge.

## Evidence Handling

Assume the selected source root is read-only. Ibis can write to the output directory and working directories only.

Never modify source evidence directly. Registry hive transaction replay must operate against cached working copies. If cleaning fails or cannot be verified, record a warning and continue.

Expected source paths may include:

- `Windows\System32\config`
- `Windows\System32\winevt\Logs`
- `Windows\Prefetch`
- `Windows\appcompat\Programs`
- `Windows\System32\sru`
- `Windows\System32\LogFiles\Sum`
- `Windows\System32\inetsrv\config`
- `inetpub\logs\LogFiles`
- `Users`

Also support Velociraptor upload layouts, including:

- `uploads\auto\C%3A`
- `uploads\ntfs\%5C%5C.%5CC%3A`

The analyst may select a collection folder above the system root. Before a run, an evidence check or hostname extraction, the GUI calls `Resolve-IbisEvidenceRoot`, which searches below the selection (hidden-aware, no junctions) and passes the root it finds as `SourceRoot`. It never changes the analyst's path, logs which root it uses, and refuses to choose between roots from more than one collection. Roots under one `uploads` folder are one collection. The Juntei modules get the selected folder as `SelectedSourceRoot`, because Juntei does its own discovery and needs the `uploads\ntfs` files. NTFS metadata discovery walks up from `SourceRoot` to the `uploads\ntfs` folder, so it works from either.

The registry hive preparation cache should be reusable for system hives and user hives such as `NTUSER.dat` and `UsrClass.dat`.

## Output Conventions

Group outputs under a hostname folder when a hostname is supplied. Avoid duplicating the hostname if the user already selected the host folder.

If hostname is blank, do not create a placeholder `HOST` folder and do not prefix filenames.

Use hostname-based output names for analyst-facing files:

```text
HOSTNAME-Tool-Or-Module-Description.ext
```

Put final outputs in the module folder or host root. Put helper files, stderr, rendered SQL, copied hives, staging artefacts, and troubleshooting summaries under `_Working` where practical.

When an external tool fails, save stdout as well as stderr with `Save-IbisToolOutputForFailure`. The Eric Zimmerman tools report parse problems on stdout, so stderr alone can be empty. Report a negative exit code as a crash with `Format-IbisProcessExitCode`, never as a plain number: `-1073740791` is `0xC0000409`, and printing the number sends the analyst looking for an option they got wrong.

Output from a tool that died is incomplete. Do not leave it where the next module will read it as finished. Move it under `_Working` and have the consuming module say what happened, as Hayabusa and Takajo do with a crashed timeline.

Normalise timestamp-prefixed tool outputs after execution. Current examples include PECmd, SrumECmd, SumECmd, user artefact tools, Forensic webhistory, and Chainsaw staged outputs.

## Logging and Command Hints

Each GUI session creates a timestamped log file under `logs`.

Log:

- GUI actions and important status messages.
- Run start/finish/shutdown.
- Selected paths and module decisions.
- External command line hints with full paths and arguments.
- File operations performed by Ibis, including create, update, move/rename, remove, backup, and copy where practical.
- Move/rename hints from module results should be emitted through processing progress immediately after that module returns, not replayed in one end-of-run batch.
- Multi-user modules should emit progress as each user artefact step runs so entries remain grouped by profile in chronological logs.
- A tool that prints nothing until it ends must still show it is working. Pass `-Heartbeat` to `Invoke-IbisProcessCapture` and report `Get-IbisRunningToolMessage` (elapsed time, files and size written so far, newest file) every 30 seconds, as the Juntei modules do.
- End-of-run summaries with worked, failed, and skipped module counts plus failed/skipped module and tool names with reasons, including nested per-user artefact failures/skips.

Command line hints should also appear in the GUI run log so users can manually retry failed tools.

## External Tool Metadata

Tool definitions should cover:

- `id`
- display name
- expected executable path
- install directory
- package type
- download URL or GitHub latest-release metadata
- manual URL
- notes
- Defender exclusion need/reason
- post-install quirks such as executable rename, nested layout, or shared EZTools folder handling
- optional `sha256` for a fixed `downloadUrl`; a mismatch installs nothing

Current tool set includes:

- Eric Zimmerman: AmcacheParser, AppCompatCacheParser, EvtxECmd, JLECmd, LECmd, MFTECmd, PECmd, rla, SBECmd, SrumECmd, SumECmd.
- RegRipper.
- Hayabusa.
- Takajo.
- Juntei (full collection, IIS W3C and optional bundled Sigma rules).
- Chainsaw.
- DuckDB CLI.
- NirSoft BrowsingHistoryView.
- forensic-webhistory.
- parseusbs.
- Boobook.
- Microsoft Log Parser 2.2.

## Tool Acquisition Rules

Use staged installs. Do not extract directly over an existing install.

For shared install directories such as `EZTools\net`, back up only conflicting staged items, not the whole shared folder. Match the folder as `EZTools\net*` so the next framework move needs no code change.

Prefer staging under the final install directory for Defender-sensitive tools. Chainsaw, Hayabusa, Takajo, and rule-heavy archives can trigger Defender if extracted under `%TEMP%`. Use short staging paths such as `_s\<id>\d` and `_s\<id>\x` to reduce long-path extraction failures.

Support `.NET` ZIP extraction fallback because `Expand-Archive` can fail when the local `Microsoft.PowerShell.Archive` resources are damaged. If both PowerShell and .NET extraction fail, try 7-Zip when available.

Support `.tar.gz` and `.tgz` with the `tar.exe` that ships with Windows 10 1803 and later, falling back to 7-Zip in two passes.

A GitHub latest-release tool may list several `assetPattern` values. Try them in order, newest name first, so an upstream rename does not stop the download, and say which assets the release actually has when none match. Such a tool may omit `packageType`; `Resolve-IbisToolPackageType` then takes it from the matched asset. A tool with a fixed `downloadUrl` must still declare `packageType`.

Support MSI packages (`packageType` `msi`) with `msiexec /a` (administrative install) into the staging folder: it extracts files only, registers nothing, and needs no admin rights. Build the msiexec command line with `Get-IbisMsiExecArgumentString` and pass it through `Invoke-IbisProcessCapture -ArgumentString`. msiexec needs `PROPERTY="value"`; the usual `"PROPERTY=value"` quoting opens a help window that waits for a click, even with `/qn`. Keep msiexec's time limit. The admin image nests files under `program files\...` beside a copy of the package, so such a tool sets `publishFromExecutableParent`.

Check for partial installs. If files exist but the expected executable is missing, report `Install Incomplete`.

Known layout quirks:

- EvtxECmd has its own `EZTools\net\EvtxECmd` subfolder.
- Most other current EZTools sit directly under `EZTools\net`.
- EZTools are framework-dependent .NET 10 builds downloaded from `https://download.ericzimmermanstools.com/net/<Tool>.zip`. Install them under `EZTools\net`, the same folder Eric Zimmerman's own `Get-ZimmermanTools.ps1` uses. Neither the download path nor the folder carries a framework version, so do not add one.
- Chainsaw may require renaming a platform-specific executable to the configured expected executable.
- Takajo will not write to an existing output folder, so back up the folder first.

## Defender Handling

Some tools and rule content may trigger Defender false positives.

Important behaviours:

- Standard-user Defender exclusion checks may be incomplete or denied.
- Warn the user when not running as Administrator.
- Add/remove Defender exclusions only when running as Administrator.
- Do not treat "no exclusions found" as authoritative in a standard-user session.

## GUI Requirements

Current tab order:

1. `Info`
2. `Setup tools`
3. `Run tools`
4. `Settings`
5. `Logs`
6. `About`

GUI behaviour:

- Auto-check tools when the Setup tools tab/form opens.
- Include an Open tools folder button that is enabled only when the folder exists.
- Include admin-only Windows long path support enable/disable controls.
- Include a Visual C++ Redistributable 2015+ x64 prerequisite check and link to Microsoft's supported download page.
- Include a .NET runtime prerequisite check with `Get-IbisDotNetRuntimeStatus` and link to Microsoft's download page. EZTools are framework-dependent, so a missing runtime makes every one of them fail with an error that does not mention Ibis. The runtime step is ready only when both prerequisites are present. Keep the minimum major version a parameter, not a hard-coded number.
- Tool management buttons include `Recheck Tools`, `Download Missing Tools`, `Guidance`, and `Update Hayabusa Rules`.
- Defender controls include check/add/remove exclusions and admin-aware enablement.
- Run tools groups source, output, hostname, and processing modules.
- Evidence source label should indicate read-only intent and warn users to use read-only mounts or evidence copies.
- Processing module checkboxes have hover hints from `config.json`. A module with a `caution` (slow or large work) gets the amber warning symbol after its name, and the caution first in its hover help, through `Get-IbisModuleDisplay`.
- DuckDB summaries depend on EvtxECmd.
- Takajo depends on Hayabusa.
- Hayabusa 4.0.0 replaced `csv-timeline` and `json-timeline` with `dfir-timeline -t csv|jsonl`. Ibis supports both eras: ask the installed executable with `Get-IbisHayabusaCapability`, then build arguments with `Get-IbisHayabusaTimelineArgumentList`. Never hard-code a timeline command.
- Always pass `-C` to Hayabusa. Without it Hayabusa refuses to overwrite an existing timeline but still exits 0, so a re-run would silently keep stale output.
- Disable relevant controls during background operations.
- Provide progress, pause/resume, and cancel controls. Cancel must stop the tool that is running, not only skip the next module.
- Confirm before closing the window while a background run, download, or rule update is active, then stop and dispose those runspaces.
- When a processing module throws, record the failure on disk with `Write-IbisModuleFailureSummary` so the output folder shows every selected module, not only the ones that finished.
- Processing modules are dispatched from one place only: the `switch` inside the processing runspace. Do not add a second dispatch path.
- The Setup tab reads left to right as the order of work: the numbered machine-preparation groups on the left, tool management on the right. PowerShell readiness is first, because nothing else can run until Ibis itself is allowed to. Keep new setup controls in that order.
- Every module in `config.json` carries a `group`. The Run tab lists modules under that group, in file order, so `config.json` decides both the reading order and the run order. Keep a group contiguous in the file, and keep a module that depends on another in the same group as it.
- When more than one tool reads the same artefact, each tool gets its own folder beneath one shared parent: `EventLogs\<Tool>`, `WebHistory\<Tool>`, `USB\<Tool>`, `IIS\<Tool>`. Add the parent with a `Get-Ibis<Artefact>ToolOutputDirectory` helper rather than joining the path at each call site.
- Do not filter modules by a hand-written list of ids. The run filters on `status -eq 'implemented'` from `config.json`, and a test asserts every implemented module has a dispatch case.
- Give each setup step a status symbol with `Get-IbisSetupStepIndicator`: green tick for ready, amber warning for attention, red for blocked. Build symbols from code points, never as literal characters, because Windows PowerShell reads a script without a byte order mark as ANSI.
- Warn before an action whose common failure mode is caused by a skipped setup step. Downloading tools without Defender exclusions is the worked example: `Get-IbisToolDownloadReadiness` decides, and the analyst can still continue.
- Print a processing summary at the end of each run, especially highlighting failures and explaining skipped modules.
- Notify at completion with a popup and optional beep.
- Use the embedded base64 Ibis icon; no external icon file is required.
- Normalise text displayed in WinForms text boxes so CRLF and ANSI/control sequences render cleanly.

## Processing Module Pattern

Each module should:

- Resolve source paths first.
- Return `Skipped` without creating host output when the source artefact is absent.
- Create output and `_Working` folders only when it has real work to do or a failure to record.
- Resolve the required tool by ID from tool definitions.
- Return `Failed` and write summary JSON when the source exists but the tool is missing.
- Capture stderr for failed external tools where practical.
- Drain stdout and stderr concurrently while external tools run; do not read one stream to completion before reading the other.
- Log full command line hints.
- Write a summary JSON with source, output, tool result, warnings, renamed outputs, and useful paths.
- Return a structured object with `ModuleId`, `Status`, `HostOutputRoot`, `OutputDirectory`, `JsonPath`, and `Message` where practical.

Avoid stopping the whole run because one module failed.
Within a module, avoid stopping all artefacts because one source, parser, rename, copy, or external process failed.

## Module Notes

- System Summary: RegRipper plugins; final text/JSON in host root; helper plugin output in `_Working`.
- Velociraptor Results: locate nearby `Results` folder and copy it under host output.
- Registry Hives: cache hives and logs, attempt dirty hive replay with `rla`, process cached copies. Never assume the name `rla` gives its output. Run it into an empty `_rla` staging folder and promote whatever hive it leaves there over the cached copy, then re-check. `rla` 2026.10 writes `drive_profile_name` even without `--cn`, and a replayed hive that is not promoted means every later tool silently reads the dirty one.
- Amcache: prepare `Amcache.hve`, run AmcacheParser and RegRipper variants.
- AppCompatCache: prepare SYSTEM hive and run AppCompatCacheParser.
- Prefetch: run PECmd and rename timestamped output.
- NTFS Metadata: locate `$MFT` and `$UsnJrnl:$J` across mounted roots and Velociraptor NTFS uploads; run MFTECmd once as `-f $J -m $MFT` and rename the timestamped `$MFT` CSV it also writes (MFTECmd 2026.10 and later). Run a separate `$MFT` pass only when that pass leaves no `$MFT` CSV: older MFTECmd, a failed pass, or no usable `$J`. Never run both passes unconditionally, because the second leaves a duplicate `$MFT` CSV of hundreds of MB. Skip a zero-byte `$J` with a message.
- SRUM: run SrumECmd with SRUDB.dat and prepared SOFTWARE hive; rename timestamped output.
- User Artefacts: process all profiles, including default/system profiles; avoid duplicate folder nesting such as `PSReadLine\PSReadLine`; record per-user/per-artefact failed and skipped results and continue through later artefacts/profiles after a failure; emit progress/log records in user order as each artefact step finishes; run JLECmd once per jump list folder (`Recent\AutomaticDestinations`, `Recent\CustomDestinations`), each into its own output folder, never against `Recent` itself, because JLECmd 2026.10 tries to parse the folders and `desktop.ini` there and exits 1.
- Event Logs: run EvtxECmd.
- DuckDB Event Summaries: sub-module of EvtxECmd using editable SQL templates.
- Hayabusa: produce super-verbose JSONL timeline and support `update-rules` from Setup tools; keep the channel filter on by not passing `-a` or `-A`, because with the filter off Hayabusa 4.2.0 opened every log, aborted on a 10 GiB allocation reading `Kernel-PnP%4Configuration.evtx`, and lost the whole timeline; do not pass `-x` (record carving), which Hayabusa leaves off by default; save stdout and stderr under `_Working` when a pass fails; move a timeline from a run that died to `_Working` as `<name>.incomplete.jsonl.txt`.
- Takajo: consume Hayabusa JSONL, but never a timeline from a run that did not finish; say the timeline is incomplete and name the partial file rather than report that Hayabusa never ran; run `automagic` and stack commands; back up output folder first; pass `--skipProgressBar` by long name, because `-s` means `sourceUsers` for `stack-users`; save any stderr under `_Working` and quote a short excerpt in the result message.
- Chainsaw: process event logs and normalise staged output.
- UAL/SUM: run SumECmd against `Windows\System32\LogFiles\Sum`; rename timestamped output.
- Browser History: BrowsingHistoryView with offline `Users` folder; write results beneath `WebHistory\BrowsingHistoryView`.
- Forensic Webhistory: run with `--date-format iso`; write results beneath `WebHistory\ForensicWebHistory`.
- ParseUSBs: stage system hives and transaction logs, per-user `NTUSER.dat` hives and logs, user LNK files, and supported USB event logs under `USB\_Working`; clear read-only attributes on the staged copies; accept Velociraptor percent-encoded event log names and stage them under the canonical Windows name; run one staged volume-mode pass only, because explicit hive mode crashes in ParseUSBs 1.8; leave zero-byte event logs out of the staging area, because ParseUSBs memory-maps every log it finds and dies on an empty one, losing the registry and LNK results too; treat "no USB device connections found" as a completed result rather than a failure.
- IIS Config: copy, never move, `inetsrv\config\*.config`, `inetpub\history`, `web.config` under each web root, .NET `web.config`/`machine.config`, and Failed Request Tracing files into `IIS\Config`, keeping the source-relative path. Read `applicationHost.config` with `Read-IbisXmlDocument` (no DTD processing). Map configured paths with `Resolve-IbisIisEvidencePath`: the source root stands for the system drive, and a path on another drive or a share is a warning, not an error.
- Log Parser (IIS logs): use `-i:W3C`, never `-i:IISW3C`, which returns no rows for FTP logs or any custom field. Always pass `-oCodepage:65001`. Never hand Log Parser a log Ibis has not checked: `-i:W3C` joins a short row to the next row, pushes extra fields into the last column, keeps the first `#Fields` set for a whole file, and writes no CSV when the last line is cut off, all without an error. Scan with `Get-IbisIisW3CLogScan`; give any file with bad rows or more than one `#Fields` set a fixed copy with `Write-IbisIisW3CFilteredCopy`, which keeps line numbers by writing `#Remark` lines; write one CSV per `#Fields` set, with a `HOSTNAME-IIS-<Service>-Parts-Explained.txt` note beside them when there is more than one; list removed rows in `RejectedRows.csv`; check Log Parser's `Elements output` against the scanner's count. Log Parser's negative exit codes are HRESULTs, not crashes. Log Parser is 32-bit, so send live `System32` paths through `ConvertTo-IbisWow64VisiblePath`.
- Juntei (full collection): opt-in; warn before the run that output can be large and sensitive. Run `auto-parse -d <source> -o <stage> -K`, adding `--sigma` only when the shared Juntei Sigma checkbox is on. Stage under `Juntei\_Working\<run id>`, check the version 2 `manifest.json` against `manifest.csv` with `Read-IbisJunteiManifest`, and promote to `Juntei\Parsed` only when no task failed. A failed run with successful tasks stays Failed, but gets a partial index under `_Working`; never feed it to the timeline or IIS reuse. Mark managed folders with `.ibis-juntei` and refuse to replace an unmarked folder. Check the tool is present before moving the earlier `Parsed` folder to `_Working`.
- Juntei sorted timeline: depends on this run's full collection only, never an earlier one. Check the collection id marker and that the executable hash is unchanged. Estimate scratch space with `Get-IbisJunteiTimelineSpace`; on low or unknown space ask in the GUI and skip by default. Verify the gzip trailer with `Assert-IbisJunteiTimeline` before publishing.
- Juntei Persistence Hunter: output under `Persistence\Juntei`. Reuse full-collection tables only when coverage is off, correlation is on, no custom profile is set, and the collection ran with `--min-severity info`; otherwise run `persistence-hunter` separately.
- Juntei (IIS access logs): run `parse-file iis` once per W3SVC folder so rotations keep their line numbers. Probe `parse-file iis --help` for `--directory` and `--sigma` before use. Reuse full-collection requests for a site only when `Test-IbisJunteiSiteCoverage` matches every original line; otherwise run the site separately. Move the earlier `Sites` folder only after the tool and probe pass.

## Versioning

Use pre-1.0 semantic-style versioning while beta:

- `v0.5.0` was the first rebuilt beta baseline.
- Patch releases such as `v0.5.9` record incremental fixes, documentation refreshes, and small additions.
- Do not create `.10` patch versions. After `v0.5.9`, roll to `v0.6.0`; after `v0.6.9`, roll to `v0.7.0`, and so on.

When changing behaviour, update:

- `config.json` version.
- `CHANGELOG.md`.
- Tests that assert the current version.

## Testing

Use Pester for testable PowerShell logic. Tests should not require real forensic tools, internet access, or real evidence images.

Run both:

```powershell
Import-Module .\modules\Ibis.Core.psm1 -Force
Import-Module .\modules\Ibis.Gui.psm1 -Force
Invoke-Pester -Path .\tests -PassThru | Select-Object TotalCount, PassedCount, FailedCount
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Set-Location 'C:\Tools\Ibis'; Import-Module .\modules\Ibis.Core.psm1 -Force; Import-Module .\modules\Ibis.Gui.psm1 -Force; Invoke-Pester -Path .\tests -PassThru | Select-Object TotalCount, PassedCount, FailedCount"
```

Keep slower whole-module or evidence-safety checks that cannot run in both editions under `tests\manual`, and run them by hand after changing the behaviour they cover.

Add tests for:

- Tool definition parsing.
- Expected tool paths.
- Source path discovery.
- Skip behaviour when artefacts are absent.
- Failure behaviour when tools are absent.
- Output path and hostname handling.
- Output filename normalisation.
- Registry hive cache/replay behaviour.
- GUI-independent dependency logic.
- Text display normalisation.

## Constraints

- Do not use network access unless the user asks for implementation that requires it.
- Do not store secrets in the repo.
- Do not overwrite user work without checking first.
- Do not run external forensic tools against evidence unless the user explicitly asks.
- Do not perform destructive cleanup or source modification unless explicitly requested.
- Preserve existing user edits in the working tree.

## Workflow Notes

- Read `README.md`, `TODO.md`, `CHANGELOG.md`, and this file before implementation work.
- Retain useful workflow intent, command patterns, and edge cases without preserving accidental complexity.
- Prefer small, reviewable changes.
- If a design choice affects analyst workflow, document the tradeoff before implementing it.

