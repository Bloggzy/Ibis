# Changelog

All notable Ibis changes are recorded here.

Ibis uses pre-1.0 semantic-style versioning while it is still in beta. Patch releases such as `v0.5.1` are intended for incremental project changes and small feature additions.

## v0.8.7 - 2026-12-14

- Added optional Juntei Persistence Hunter with severity, YAML profile, correlation and coverage options, a searchable offline HTML report and CSV exports under `Persistence\Juntei`. Compatible full-pass results can be reused when per-check coverage is disabled.
- Moved the shared IIS Sigma checkbox beneath the Juntei IIS parser in the module list.
- A missing Juntei, or one that fails the IIS option check, now leaves the earlier `Juntei\Parsed` or `IIS\Juntei\Sites` results in place. Before, Ibis moved them to `_Working` first and then failed.
- Setup tools no longer freezes for 10 to 20 seconds after a tool install. The session log now records the changed tool files in one write instead of opening the log once per file. With about 17,000 new files this took 15 seconds and now takes under one second.
- Setup tools now says what it is doing while it checks the installed tools and records file changes, and shows a wait cursor. Before, the window stopped responding with no message.
- The evidence source no longer has to be the exact system root. Ibis looks below the selected folder for a Windows system root, for example `uploads\auto\C%3A` in a Velociraptor collection or `KAPE\C` in a KAPE export, and the Run log says which folder it uses. If it finds roots from more than one collection, it lists them and does not start. NTFS metadata is still found in `uploads\ntfs`. The Juntei modules read the selected folder.
- Renamed the run index to `HOSTNAME-Ibis-Results.html` and `HOSTNAME-Ibis-Results.csv`, so it is clear that it lists every module in the run, not one tool's results. An older `HOSTNAME-Results` pair stays where it is.
- Juntei (full collection) now has a warning symbol after its name on Run tools. Its hover help says first that the run is slow and large, because Juntei parses everything below the selected folder, including `$MFT` and the USN journal. Other modules can use the same `caution` field in `config.json`.
- Juntei sorted timeline has the warning symbol too. Its hover help says the sort is slow and needs temporary disk space of about eight times the size of the parsed tables.
- The Juntei full collection, sorted timeline and Persistence Hunter now report every 30 seconds while Juntei runs: the elapsed time, how many files and how much data Juntei has written so far, and the newest file. Juntei prints nothing until it ends, so before this a long run showed no change for many minutes. `Invoke-IbisProcessCapture` has a `-Heartbeat` for any other quiet tool.
- The progress text above the Run tools log box no longer runs under the log box when a message is long, such as the Juntei disk space check. It keeps to two lines and ends with an ellipsis. Hover over it to read the whole message, which is also in the log box.
- The Persistence Hunter Options window and the README now say that the options apply only to the `Persistence\Juntei` report. The full collection's Persistence Hunter table keeps every severity.

## v0.8.6 - 2026-12-13

- Failed Juntei collections with a validated manifest and successful tasks now expose those tables in the results index and a partial report under `_Working`. Failed tasks link to available diagnostics. Incomplete collections remain ineligible for timeline sorting and IIS reuse.
- Checks available working space before a Juntei sort. Low or unknown space defaults to skipping the timeline. Analysts can continue from the GUI and review the estimate and decision in the timeline summary.

## v0.8.5 - 2026-12-13

- Juntei full collection now reports partial IIS coverage when its native log says malformed rows were skipped. The run summary and indexes keep the warning alongside usable tables.
- Reconciles IIS requests by original filename and line number. A streaming reader handles large tables and rejects duplicate, missing or reordered references before reusing a site.
- Retries transient Juntei output folder locks. If a results index is locked during replacement, Ibis attempts to restore the original pair and writes the current results under fresh names listed in the run log.

## v0.8.4 - 2026-12-13

- Added searchable offline HTML and CSV indexes under the host root. Topic and status filters bring current Ibis tool results together with Juntei tables and diagnostic links.
- Added an optional sorted Juntei timeline gated on this run's full collection. The compressed UTC CSV includes available IIS alerts and omits routine web requests. Ibis checks the collection identity, executable and output before publication.
- Extended the offline smoke check to cover cross-tool navigation, reruns, empty timelines and chronological alert sorting.

## v0.8.3 - 2026-12-13

- Added optional Juntei full collection parsing with an offline HTML index, per-computer CSVs, version 2 manifest checks and task-level reporting. Incomplete output remains under `_Working`.
- Shared the IIS Sigma setting across both Juntei modules. The IIS module reuses verified current-run results and processes uncovered services independently. Direct runs now capture Juntei's version, request count and rule matches when available.
- Added an offline Windows smoke check using synthetic W3C and PowerShell history files.

## v0.8.2 - 2026-12-13

- Added Juntei to Setup tools. Selecting Juntei offers a reinstall of the latest Windows x64 release and its bundled Sigma rules.
- Added optional Juntei IIS processing with a separate Sigma checkbox. Ibis checks the installed command, runs each web service separately and links completed tables from an offline index in `IIS\Juntei\Sites`. Previous results, diagnostics and partial output stay under `_Working`.

## v0.8.1 - 2026-12-12

- When the IIS log columns change and Log Parser writes a `-part2` CSV, Ibis now also writes `HOSTNAME-IIS-<Service>-Parts-Explained.txt` beside the CSVs. It says why there is more than one CSV and that no row is in two of them. For each part it gives the CSV name, the row count from the logs and from Log Parser, the log file and line where that set of columns first appears, and the columns, with what was added or removed compared with part 1. It also says why the change can matter: the IIS logging settings were changed. Before, the only explanation was in the run log and the summary JSON. The service message in the run log names the note.

## v0.8.0 - 2026-12-12

- Added Microsoft Log Parser 2.2 (2.2.10) to the tool set. Ibis downloads `LogParser.msi` from Microsoft and unpacks it with `msiexec /a` (an administrative install) into `LogParser` under the tools folder. Nothing is registered, nothing goes to Program Files, and no administrator rights are needed. `LogParser.exe` runs on its own; `LogParser.dll` is not registered because Ibis does not use it.
- Tool definitions can now be MSI packages (`"packageType": "msi"`, or a `.msi` URL), and can carry a `sha256`. A download that does not match its hash installs nothing and says which hash was expected and which was found. `publishFromExecutableParent` publishes only the folder that holds the executable, because an MSI administrative image nests the files under `program files\...` and keeps a copy of the package beside them.
- msiexec needs `TARGETDIR="C:\a b"`, not the usual `"TARGETDIR=C:\a b"`. Given the usual form it opens a help window that waits for a click, even with `/qn`. Ibis now passes that command line exactly as written, gives msiexec a 600-second limit, names its common exit codes (for example `1618`, another installation in progress), and keeps the msiexec log beside the tools when unpacking fails.
- New `IIS logs` group on the `Run tools` tab, between Windows Event Logs and browser history, with two modules:
  - `IIS config copy-out` copies `applicationHost.config` and the other IIS config files, the IIS config history (`inetpub\history\CFGHISTORY_*`), every `web.config` under each web root, the .NET `web.config` and `machine.config`, and Failed Request Tracing files into `IIS\Config`, keeping each file's original folder path. It writes `HOSTNAME-IIS-Sites.csv`, with one row per log service (`W3SVC1` is "Default Web Site"), its bindings, web root and log folder, and whether each is in the evidence. It warns when a site logs to another drive or a share, and when `applicationHost.config` holds stored credentials.
  - `Log Parser (IIS logs to CSV)` finds every IIS log service folder (`W3SVC`, `FTPSVC`, `SMTPSVC` and older names, in the default folder, the IIS 6 folder, and any folder named in `applicationHost.config`) and `HTTPERR`, then writes `IIS\LogParser\HOSTNAME-IIS-<Service>.csv`.
- Log Parser's `-i:W3C` input loses data on damaged logs without an error, so Ibis checks every log before Log Parser reads it. In testing, Log Parser 2.2.10 joined a short row to the next row (losing a good row), pushed extra fields into the last column, kept the first `#Fields` set for the whole file so later columns were joined together, and stopped with no CSV at all when the last line was cut off, which is common when logs are collected while IIS is still writing. `-e:-1` did not help. `-i:IISW3C` is worse: it returns no rows at all for FTP logs and for any log with a custom field such as `X-Forwarded-For`. Ibis therefore:
  - Reads clean logs where they are, with your usual `-i:W3C -o:CSV` command.
  - Makes a fixed copy under `_Working\stage` of any log with bad rows or a change of `#Fields`. Each removed line becomes a `#Remark` line, so Log Parser's `RowNumber` still matches the line number in the original file.
  - Writes one CSV per `#Fields` set (`-part2`, `-part3`) and lists every removed row, with its file, line number, reason and text, in `HOSTNAME-IIS-<Service>-RejectedRows.csv`.
  - Compares Log Parser's row count with its own count of good rows and warns if they differ.
- Log Parser CSVs are written as UTF-8 (`-oCodepage:65001`). Without it, non-ASCII text such as `é` in a URL is damaged. `u_ex` logs and `HTTPERR` logs are read as UTF-8.
- Log Parser's negative exit codes are COM error codes, not crashes, and are reported as such (for example `0x800401E4`). A partial CSV from a run that stopped is moved to `_Working` as `<name>.incomplete.csv.txt`.
- Log Parser is 32-bit. When the source is the live system drive, Ibis reads `Windows\System32` through `Sysnative`, so Windows does not silently send Log Parser to `SysWOW64` instead.

## v0.7.9 - 2026-12-12

- Eric Zimmerman tools now install under `EZTools\net`, not `EZTools\net10`. Eric Zimmerman's own installer, `Get-ZimmermanTools.ps1`, has saved .NET 10 builds to a folder named `net` since 17 October 2026, with no version in the name. Ibis picked `net10` itself in v0.7.6. Now Ibis and `Get-ZimmermanTools.ps1` can share one folder, and the next .NET move needs no rename. Tools already installed under `EZTools\net10` are reported as missing; download them again and delete the old folder when you are satisfied with the new one.

## v0.7.8 - 2026-11-24

- NTFS Metadata now parses `$MFT` once instead of twice. Ibis ran MFTECmd against `$MFT`, then again against `$J` with `-m $MFT` to fill in parent paths. MFTECmd 2026.10 also writes the full `$MFT` CSV during that `-m` pass, byte for byte the same as the first pass, under its own timestamped name. So every run parsed `$MFT` twice and left a duplicate `<timestamp>_MFTECmd_$MFT_Output.csv` beside `HOSTNAME-MFTECmd-MFT-Output.csv`. On a 1.2 GB `$MFT` that duplicate is about 650 MB. Ibis now runs the `$J` pass first and renames its `$MFT` CSV. The `$J` output is unchanged.
- A separate `$MFT` pass still runs when the `$J` pass writes no `$MFT` CSV: MFTECmd before 2026.10 (2026.5.0 does not write it), a failed `$J` pass, no `$J`, or an empty `$J`. The summary JSON records which pass wrote each CSV (`Pass`) and why a fallback ran (`FallbackReason`). A `$MFT` CSV from a `$J` pass that did not finish cleanly is moved to `_Working` as `<name>.incomplete.txt`, not used.
- Fixed a USN Journal that was never found. An export with `$Extend\$UsnJrnl%3A$J` directly under the source root, rather than below `uploads\ntfs`, was missed, and the journal was skipped without a warning. Ibis also no longer takes a Velociraptor `.idx` index file, such as `$J.idx`, for the journal.
- An empty (zero-byte) `$J` is now skipped with a clear message, and `$MFT` is still processed. Before, MFTECmd was run against it, exited 0 with `Not enough data found`, and the module reported `Completed With Warnings` because the expected CSV was not found.
- A failed MFTECmd pass now saves stdout as well as stderr under `_Working`, and reports a crash by name rather than as a negative exit code.
- Missing tools can no longer hide on the `Setup tools` tab. The `5. Tool management` tick copied the Defender state and never looked at the tools, so it showed green with every Eric Zimmerman tool missing. The list kept file order, which put the Eric Zimmerman tools below the visible rows, and the only count was in the status bar. Now:
  - The step 5 tick comes from the tools as well as Defender: red if any tool is missing, amber if an install is incomplete or Defender exclusions are not confirmed, green only when both are fine.
  - Step 5 has a summary line, such as `11 of 22 tools missing. Click Download Missing Tools.`, above the Defender line.
  - Missing tools are listed first, then incomplete installs, then present tools. File order is kept within each group. The order holds after a download too, because the list is now filled from one place.
  - A tool with files but no runnable executable (`Partial`, `Needs Normalization`, `Ambiguous Existing Versions`) counts as a problem and turns step 5 red, the same as a missing tool.
- Audited every green tick and success message for checks that report success without checking. The Setup tab checks for PowerShell readiness, Defender, long paths, Visual C++, .NET, and administrator rights all read the real state. Two more false successes were found and fixed:
  - The end-of-run popup always said `Ibis processing run complete.` with an information icon, even when every module failed. It now gives the worked, warning, failed, and skipped counts, names the failed and warning modules, and uses a warning or error icon and title when something went wrong or every module was skipped.
  - The run summary counted `Completed With Warnings` as worked and never named those modules, so a module whose expected output was missing read as a clean success. The summary now reads `N worked, N worked with warnings, N failed, N skipped`, and lists each warning module with its message. A result with no status counts as a warning, not as worked.

## v0.7.7 - 2026-10-25

- Fixed registry hive transaction replay, which had stopped taking effect. Ibis ran `rla` with `--out` pointing at the prepared hive cache and `--nop`, and assumed the replayed hive would come back under its own name. `rla` 2026.10 names its output `drive_profile_name` instead, even without `--cn`, so a cleaned `NTUSER.dat` arrived as something like `C__Working_NTUSER.dat` and was never used. Ibis re-checked the untouched cached copy, reported `Hive still appears dirty after transaction replay`, and every later tool read the dirty hive while the cleaned one sat unused beside it.
- `rla` now writes into an empty `_rla` staging folder of its own rather than into the hive cache, which already holds the hive and its transaction logs. Ibis takes whatever hive `rla` left there, whatever it is called, and puts it in place of the cached copy. A hive rebuilt under its original path is found too, so a change to how `--nop` behaves cannot break this again. The replay result records the name of the file that was promoted, and the hive summary JSON shows it.
- Affects any dirty hive, user or system. Output taken from a dirty hive before this release reflects the state before the last writes were replayed. Re-run the affected modules to pick up the cleaned hives.
- A tool that dies is now reported as a crash rather than as an exit code. Hayabusa 4.2.0 ended a run with `-1073740791`, which Ibis reported as `exited with code -1073740791`. That is `0xC0000409`, a Windows stack buffer overrun: the tool crashed, it did not choose to stop. Negative exit codes are now named, for example `crash 0xC0000409 (stack buffer overrun)`, and the result records `Crashed` and `ExitDescription`.
- The Hayabusa JSONL timeline now keeps Hayabusa's channel filter on, the same as the CSV pass, by no longer passing `-a` (scan every evtx file) or `-A` (apply every rule to every channel). Both switches turn the filter off, so Hayabusa opened every log in the folder rather than only the ones its rules read. On a real triage collection that made Hayabusa 4.2.0 open `Microsoft-Windows-Kernel-PnP%4Configuration.evtx`, request a single 10 GiB allocation (`memory allocation of 10737418240 bytes failed`), and abort with `0xC0000409`, losing the whole timeline Takajo reads. Tested by hand on that collection: with `-A` alone it still crashed on that file; with neither switch it finished in 36 seconds and wrote a 92 MiB timeline. The filter only skips logs that no rule can match, so little is lost.
- The JSONL timeline also no longer passes `-x` (`--recover-records`, carve records from evtx slack space). It was not the cause of the crash above, but Hayabusa leaves it off by default, the CSV pass never used it, and nothing records why the JSONL pass did. The cost is records recovered from slack space, which matter mainly when logs were cleared. Run Hayabusa by hand with `-x` when a case calls for it.
- Hayabusa's own output is now saved under `_Working` when a pass fails, as stdout and stderr files. Hayabusa was the only tool whose output was never kept, so a crash left nothing but an exit code to work from.
- A Hayabusa JSONL timeline from a run that died is moved to `_Working` as `<name>.incomplete.jsonl.txt`. A truncated timeline left in place was read by Takajo as a finished one, so every Takajo result was quietly built on part of the evidence. Takajo now skips and says the timeline is incomplete and where the partial file is, rather than reporting that Hayabusa never ran.
- ParseUSBs no longer stages an empty USB event log. ParseUSBs memory-maps every event log it finds and dies on a zero-byte one with `cannot mmap an empty file`, which lost the registry and LNK results too. An empty channel is normal in a triage collection, so it is left out and recorded as skipped with a reason.
- JLECmd now runs once against `Recent\AutomaticDestinations` and once against `Recent\CustomDestinations`, instead of once against `Recent`. JLECmd 2026.10 hands every entry under `Recent` to its custom jump list reader, including both jump list folders themselves and `desktop.ini`, so it exited 1 on every profile even when every real jump list parsed. Each run writes into its own folder, `JumpLists\AutomaticDestinations` and `JumpLists\CustomDestinations`, so neither can overwrite the other's CSV. A missing folder is skipped on its own and does not stop the other.
- A failed user artefact tool now has its stdout saved as well as its stderr, under `_Working` rather than among the analyst's results. JLECmd exited 1 with an empty stderr, because the Eric Zimmerman tools report parse problems on stdout, so there was nothing to read.

## v0.7.6 - 2026-10-25

- Eric Zimmerman moved his tools to .NET 10 and changed the download path. The old `net9` path now returns 404, so every Eric Zimmerman download failed. All eleven tool definitions now download from `https://download.ericzimmermanstools.com/net/<Tool>.zip` and install under `EZTools\net10`. Tools already installed under `EZTools\net9` are reported as missing; download them again and delete the old folder when you are satisfied with the new one.
- The shared-install rule that stops one EZTool backing up another now matches any `EZTools\net*` folder, so the next framework move needs no code change.
- Added a `.NET 10` runtime check to `Runtime prerequisites` on the `Setup tools` tab, beside the Visual C++ check, with its own link to Microsoft's download page. The Eric Zimmerman tools are framework-dependent builds, so without the runtime every one of them exits immediately with a framework error that does not mention Ibis. The step shows ready only when both runtimes are present, and the missing runtime is written to the run log and the guidance box with a `winget` command.
- Fixed the DuckDB download, which failed with `No GitHub release asset matching 'duckdb_cli-windows-amd64.zip' was found for duckdb/duckdb`. DuckDB 2.0.0 renamed the Windows CLI asset to `duckdb-cli-windows-amd64.tar.gz` and changed it from ZIP to tar.gz.
- A tool definition may now list several asset names for a GitHub latest-release download. Ibis tries them in order, so an upstream rename no longer stops the download. The failure message also lists the assets the release actually has.
- A latest-release tool may now leave out `packageType`. Ibis takes it from the asset it matched, so a change of archive format is absorbed without an edit. DuckDB uses this.
- Added `.tar.gz` and `.tgz` extraction, using the `tar.exe` that ships with Windows 10 1803 and later, falling back to 7-Zip in two passes.
- Added `Ibis.cmd`, a double-click launcher. It saves the analyst from opening a terminal, changing the execution policy, and typing the script path. It asks for Administrator rights first, because Defender exclusions and Windows long path support need them, and still starts Ibis if the prompt is declined, saying which two abilities are unavailable. `/noadmin` skips the prompt, `/elevated` is the internal marker that stops an elevation loop. The `-ExecutionPolicy Bypass` applies to the launched process only and changes nothing on the machine.
- `Ibis.cmd` is now unblocked along with the PowerShell files, by `Unblock Ibis Files` on the `Setup tools` tab and by the README command. A launcher still carrying the internet-origin mark raises a SmartScreen warning the moment it is double-clicked, before Ibis can explain anything.
- The `Setup tools` tab grew the runtime prerequisites group by one row and moved the tool list, guidance box, and help text down to match.

## v0.7.5 - 2026-08-20

- Added Boobook as a processing module. It parses USB artefacts into a self-contained analyst report, plus CSV and JSONL of every device, event, and correlation. Ibis runs it with `-in-place` so the results land in `USB\Boobook` rather than a run directory Ibis did not name, and moves any earlier result into `USB\_Boobook-Output-Backups` first, because Boobook refuses to write into a folder that already holds anything.
- ParseUSBs output moved from `USB\` into `USB\ParseUSBs\`, so the two USB tools sit beside each other the way the event log and browser history tools already do. Existing output folders are not migrated; a re-run writes to the new location.
- The `Run tools` module list is now grouped by the artefact each module reads: system and registry, Windows Event Logs, browser history, USB artefacts. Groups come from a new `group` field in `config.json`, which decides both the reading order and the run order. The columns are chosen to keep every module on screen without scrolling, which gave the run log a taller box.
- Module names lost the words the group heading now carries, so `Windows Event Logs (EvtxECmd)` is `EvtxECmd` and `Browser history (BrowsingHistoryView)` is `BrowsingHistoryView`. The run log uses these names.
- The run no longer filters modules against a hand-written list of ids, which silently dropped any module nobody remembered to add to it. It filters on the `implemented` status already recorded in `config.json`, and a test asserts every implemented module has a dispatch case.

- Added a Buy Me a Coffee sponsor link. It appears as the GitHub Sponsor button through `.github/FUNDING.yml`, as a `Support` section in the README, and as a link on the `About` tab. Supporting Ibis is optional and buys no priority, no support obligation, and no influence over what Ibis does.
- Repaired the manual verification command in the README, where a tab character sat in place of the backslash in `.\tests\manual`, so the command as printed could not run.

## v0.7.4 - 2026-08-20

- A processing module that throws now writes a failure summary to `_Ibis-Failures\HOSTNAME-<module>-Failure.json` under the output root, recording the error message, exception type, script stack trace, and the source, tools, and output paths used. Previously a throwing module left nothing on disk, so the output folder gave no sign it had ever run. The run log names the file.
- The failure recorder never raises an error of its own, so one failing module cannot take down the rest of the run.
- Removed 364 lines of unreachable code from the `Run tools` button handler. A bare `return` sat above a second, full module dispatch chain that had not run since processing moved into a background runspace. Editing it had no effect, which made it a trap. Processing modules are now dispatched from one place only, and tests enforce that.
- Added support for Hayabusa 4.0.0, which merged `csv-timeline` and `json-timeline` into `dfir-timeline` and renamed `--ISO-8601` to `--iso-8601`. Both of the old commands now exit 2, so Hayabusa stopped working for anyone who installed or reinstalled it. Ibis asks the installed executable which commands it has and builds the right arguments, so Hayabusa 3.x and 4.x both work. The detected version, command, and detection method are recorded in the Hayabusa summary JSON.
- Hayabusa is now always run with `-C`. Without it Hayabusa refuses to overwrite an existing timeline but still exits 0 and writes nothing, so re-running a host into the same output folder silently kept the previous timeline and reported success. This affected Hayabusa 3.x as well.
- Reorganised the `Setup tools` tab so it reads in the order the work has to happen. The left column now holds the numbered machine-preparation steps: PowerShell readiness, Defender exclusions, Windows long paths, and runtime prerequisites. Tool management moved to the right column as step 5. Long path controls moved out of the tool management group into their own group.
- Every setup step now shows a status symbol in its title: a green tick when it is ready, an amber warning when it needs attention, and a red mark when it blocks work. Tool management shows the warning until the Defender exclusions are confirmed.
- `Download Missing Tools` now checks the Defender exclusions first and warns before downloading if they are missing, cannot be confirmed from a standard-user session, or could not be checked. The analyst can still continue, and the choice is recorded in the log. Downloading before adding exclusions let Defender quarantine Hayabusa and Chainsaw rule content mid-extraction, which made the tools look broken rather than blocked.
- Tool management now shows the Defender exclusion state next to the download button, so it is visible before the button is pressed.

## v0.7.3 - 2026-08-20

- Cancelling a processing run now stops the external tool that is currently running instead of waiting for it to finish. Ibis stops the process and its children, records the reason in the captured stderr, and reports `Cancelled` on the tool result.
- Added an optional `-TimeoutSeconds` to external tool capture, with process-tree termination when it is reached. The default remains no timeout, because forensic parsers can legitimately run for hours.
- Closing the Ibis window while a processing run, tool download, or Hayabusa rule update is active now asks for confirmation, then requests cancellation and stops and disposes the background runspaces instead of ending them mid-write.
- Removed a second, unreachable definition of `Resolve-IbisComparablePath`. Two copies with different behaviour existed and the later one silently won.
- Defender exclusion checks no longer treat two blank paths as a match.
- Fixed the Takajo `stack-users` failure. Takajo maps `-s` to `skipProgressBar` for every stack command except `stack-users`, where it means `sourceUsers`. Ibis was therefore leaving the progress bar enabled for that one command, which crashes with `Error: unhandled exception: The handle is invalid.` because Ibis redirects the console. Ibis now passes `--skipProgressBar` by its long name for `automagic` and every stack command, and asks for target users rather than source users.
- Takajo now writes each operation's stderr to `EventLogs\Takajo\_Working\HOSTNAME-Takajo-<mode>.stderr.txt` when the tool says anything, and includes a short excerpt of the error in the summary JSON message.
- Takajo failure and warning messages now name the summary JSON path and the operations that failed, instead of saying only "See summary JSON for details".
- Clarified the Takajo warning text: it now says Takajo writes no CSV when nothing matched, rather than implying the output is missing.
- Added regression coverage for timeout termination, analyst cancellation, cancellation checks that call back into the caller scope, single-definition path comparison, tool error excerpting, and the Takajo progress bar flag.

## v0.7.2 - 2026-08-20

- Removed the ParseUSBs explicit hive pass. ParseUSBs 1.8 crashes in that mode with `NameError: name 'userfolders' is not defined`, even with the syntax from its own help text, so it could never produce output. The module now runs one staged volume-mode pass, which covers the same registry hives and adds USB event logs and user LNK files.
- Accept Velociraptor percent-encoded USB event log names such as `Microsoft-Windows-Partition%254Diagnostic.evtx`, and stage them under the canonical Windows name so ParseUSBs can find them. The selected name and discovery method are recorded in the USB summary JSON.
- Report "no USB device connections found" as a completed result with an explicit message, instead of a warning about missing output files.
- Simplified ParseUSBs output names to `HOSTNAME-ParseUSBs-<file>` now that there is a single pass.

## v0.7.1 - 2026-08-20

- Stage ParseUSBs registry configuration files and transaction logs beneath the module working directory before the tool runs, ensuring any transaction replay remains isolated from source evidence.
- Clear the read-only attribute on Ibis working copies of evidence files so registry transaction replay by `rla` and ParseUSBs can write to the cached copy. Source evidence keeps its original attributes and is never written to.
- Added `tests\manual\Verify-ParseUsbContainment.ps1`, a manual whole-module check that proves ParseUSBs processing leaves a read-only evidence tree unchanged and is only ever given staged paths.

## v0.7.0 - 2026-07-22

- Expanded the DuckDB user-session activity timeline with workstation lock/unlock, screen saver, shutdown/restart, operating-system boundary, and clean/unexpected shutdown evidence.
- Corrected Window Station reconnect/disconnect and NTLM credential-validation labels so they do not overstate RDP or domain-controller semantics.
- Normalised Event ID, channel, username, logon type, Security logon ID, terminal session ID, related session, session name, and disconnect-reason fields across EvtxECmd event maps.
- Retained event provenance and raw evidence fields in the DuckDB result, including computer, provider, record identifiers, source file, user SID, and payload.
- Publish successful DuckDB results from a per-run staged CSV so a failed rerun preserves, and is clearly distinguished from, any previous analyst-facing output.
- Added regression coverage for the expanded event set, correlation fields, provenance columns, and current version.
- Expanded USN Journal `$J` discovery to identify bounded `$Extend` candidates extracted as `$UsnJrnl_$J`, `$UsnJrnl-$J`, standalone `$J`, or flattened `$UsnJrnl`, in addition to the existing mounted-volume and encoded Velociraptor forms.
- Prefer canonical collection names over alternates and record the selected USN Journal discovery method and confidence in the NTFS metadata summary JSON.
- Added regression coverage for renamed USN Journal candidates and canonical-name selection.

## v0.6.9 - 2026-07-18

- Separated Windows Event Log outputs into dedicated `EvtxECmd`, `DuckDB`, `Hayabusa`, `Takajo`, and `Chainsaw` folders beneath `HOSTNAME\EventLogs`.
- Standardised generated Event Log output files to the `HOSTNAME-Tool-...` convention, including recursive normalization of Takajo automagic output files.
- Kept Takajo backup and audit material outside its result directory so prior results can be archived reliably before a new run.
- Remove empty Takajo temporary workspaces and apply a final recursive naming pass to Takajo output files.
- Continue Takajo cleanup when Defender or another process blocks an individual output-file rename, and record the affected files as warnings.

## v0.6.8 - 2026-07-18

- Added tool install assessments that distinguish missing installs, a single versioned executable needing normalization, multiple ambiguous legacy executables, partial installs, and canonical installs with legacy files still present.
- Fixed versioned executable installs for Hayabusa and Takajo by selecting the executable from the newly staged release before publishing, rather than allowing old versioned binaries to make the post-install rename ambiguous.
- Added a confirmation-gated `Reinstall Selected` action on the Setup tools tab. It downloads the latest configured source and archives the active contents of a dedicated tool folder under `_ibis-backup` before publishing the new release.
- Preserved shared `EZTools` installations during forced reinstalls: Ibis does not clear the shared directory wholesale.

## v0.6.7 - 2026-07-17

- Added a PowerShell readiness check on the Setup tools tab that runs automatically and can be rechecked on demand.
- Checks execution-policy scopes, Group Policy enforcement, internet-origin marks on Ibis PowerShell files, and a fresh background-runspace import of `Ibis.Core.psm1` before downloads begin.
- Blocks a tool download before it starts when the background runspace cannot import Ibis, and shows the child PowerShell error instead of only the `EndInvoke` wrapper.
- Added an explicit, confirmation-gated action to remove internet-origin marks from trusted local Ibis PowerShell files. Ibis does not change execution policy or bypass Group Policy, AppLocker, or WDAC.

## v0.6.6 - 2026-06-19

- Added ordered per-user progress logging inside User artefact processing so log entries for each profile are emitted as each artefact is processed before moving to the next profile.
- Suppressed end-of-module replay of User artefact command/file hints in the background processing path to reduce confusing log duplication and out-of-context entries.
- Added broader hidden-item discovery by using `-Force` on remaining file/directory lookup paths and related `Get-Item` checks.
- Added regression coverage for hidden user artefact paths and per-user progress ordering.

## v0.6.5 - 2026-06-19

- Hardened User artefact processing so a failure in one user profile artefact does not stop later artefacts for the same user or later user profiles.
- Added per-user/per-artefact failed and skipped result records for NTUSER.dat, UsrClass.dat, Jump Lists, Recent LNKs, ShellBags, and PSReadLine processing.
- Updated processing summaries so nested skipped tool/artefact records are reported even when the parent processing module failed or completed with warnings.
- Added a regression test for an external user artefact tool launch failure on the first user profile while later profile artefacts continue processing.
- Added a regression test for a missing target artefact path in the first user profile while later artefacts and profiles continue processing.

## v0.6.4 - 2026-05-07

- Changed processing file move/rename hint logging so move records are emitted through the background progress log as each module completes, instead of being replayed in one batch at the end of the run.

## v0.6.3 - 2026-05-07

- Updated external tool process capture to drain stdout and stderr concurrently while tools run, preventing pipe-buffer hangs seen with ParseUSBs.
- Added a regression test that runs a noisy child PowerShell process and verifies Ibis captures large stdout and stderr streams without blocking.

## v0.6.2 - 2026-04-28

- Extended the end-of-run processing summary to list skipped modules/tools and their skip reasons, in addition to failed items.

## v0.6.1 - 2026-04-28

- Added an end-of-run processing summary that reports worked, failed, and skipped module counts.
- Failed modules and nested failed tool results are now listed at the end of the run so analysts know what to revisit in the logs.

## v0.6.0 - 2026-04-28

- Added a project versioning note that patch versions roll from `.9` to the next minor version rather than using `.10`.
- Added a Visual C++ Redistributable 2015+ x64 prerequisite check on the Setup tools tab.
- Added a Setup tools button that opens Microsoft's latest supported Visual C++ Redistributable page.
- Added guidance for installing the runtime with `winget install -e --id Microsoft.VCRedist.2015+.x64`.

## v0.5.9 - 2026-04-28

- Renamed the Setup tab to `Setup tools`.
- Added an `Open tools folder` button beside the tools folder browser, enabled only when the selected folder exists.
- Added admin-only controls for the Windows `LongPathsEnabled` setting.
- Shortened Defender-aware tool staging paths and extraction subfolders to reduce path length pressure during installs such as Chainsaw.
- Added a 7-Zip extraction fallback after `Expand-Archive` and .NET ZIP extraction fail.

## v0.5.8 - 2026-04-27

- Added the Info tab tagline: "A bin chicken for Windows forensic artefacts."

## v0.5.7 - 2026-04-27

- Renamed module helper folders from `Workings` to `_Working` so transparency/audit folders sort to the top and stand out as special output.
- Changed background processing command line hints so they are emitted through progress updates alongside the module that produced them, rather than being appended at the end of the run.

## v0.5.6 - 2026-04-27

- Refreshed `README.md` as a prospective user/GitHub guide for the current GUI, workflow, tools, modules, logging, configuration, and test process.
- Refreshed `AGENTS.md` as a development playbook aligned to the current architecture and implementation lessons.
- Updated `TODO.md` to separate completed functionality from remaining validation, hardening, packaging, and design follow-ups.

## v0.5.5 - 2026-04-27

- Normalised SrumECmd timestamped CSV outputs to the host-aware `Hostname-SrumECmd-...` filename format.
- Confirmed User Access Logs / SUM already normalises SumECmd timestamped CSV outputs to the host-aware `Hostname-SumECmd-...` filename format.

## v0.5.4 - 2026-04-27

- Refined Setup tab layout with automatic initial tool checking, clearer tool management button labels, and a larger guidance/output text area.
- Renamed Setup tool check action to `Recheck Tools` and clarified the missing-tools download button.
- Expanded Run tools log output space and updated the hostname extraction button label to identify the SYSTEM hive source.
- Adjusted About tab title styling to better match other non-hero tab titles.

## v0.5.3 - 2026-04-27

- Applied the GUI text normalisation helper consistently across the Setup page guidance/output text box.
- Normalised setup output line endings and stripped ANSI/control sequences before display for tool checks, Defender actions, downloads, and Hayabusa rule updates.
- Kept session log and output-file behaviour separate from GUI display cleanup so forensic output records are not silently rewritten.

## v0.5.2 - 2026-04-27

- Moved the About tab to the end of the tab list so core workflow tabs stay first.
- Fixed changelog display in the About tab by normalising line endings for WinForms text boxes.
- Fixed Hayabusa rule update output display by normalising line endings and stripping ANSI colour/control sequences before writing to the Setup page output box.
- Set external process stdout/stderr decoding to UTF-8 where supported, improving display of Unicode output from tools such as Hayabusa.

## v0.5.1 - 2026-04-27

- Added application version tracking in `config.json`.
- Added this changelog as the release history record.
- Added an About tab to show the current version and changelog in the GUI.

## v0.5.0 - 2026-04-26

Initial beta baseline after the major initial build of Ibis from scratch (over the Anzac long weekend 2026-04-25).

- Added a WinForms GUI for setup, tool acquisition, evidence selection, output selection, processing module selection, settings, and logs.
- Added downloader and installer support for configured DFIR tools, including GitHub latest-release handling, staged installs, backups, executable renaming, and install validation.
- Added Microsoft Defender exclusion checks, add/remove actions, and administrator-awareness for tools likely to trigger false positives.
- Added background processing for tool downloads and processing runs so the GUI stays responsive.
- Added progress reporting, pause/resume, cancel-before-next-module, completion popup notifications, and optional completion beep.
- Added session logging with ISO-style timestamps, command line hints, file operation audit records, and quick access to the logs folder/current log.
- Added source read-only boundary checks and GUI wording to remind analysts to use read-only mounts or evidence copies.
- Added host-aware output grouping, including optional blank hostname prefixes without forced `HOST` folders.
- Added System Summary processing with RegRipper.
- Added Velociraptor Results copy-out when a Results folder is present.
- Added Windows Registry hive preparation, dirty hive transaction replay attempts, prepared hive caching, and RegRipper processing.
- Added Amcache, AppCompatCache / ShimCache, Prefetch, SRUM, User artefacts, Windows Event Logs, Hayabusa, Takajo, Chainsaw, User Access Logs / SUM, BrowsingHistoryView, Forensic webhistory, ParseUSBs, and NTFS metadata modules.
- Added MFTECmd processing for `$MFT` and USN Journal `$J` discovery across mounted images and Velociraptor NTFS upload folders.
- Added DuckDB event log summaries using editable SQL query files.
- Added GUI hover hints for processing modules.
- Added Apache 2.0 licence file and GUI disclaimer/licence text.
