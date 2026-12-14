# Juntei integration plan for Ibis

The reference release is Juntei 1.3.0 for Windows x64. The local validation install used Ibis with a GitHub digest check and synthetic evidence. The earlier plan below describes the target workflow.

## Partial results and disk space (v0.8.6)

When Juntei finishes with a validated manifest containing both failed and successful tasks, keep the module Failed. Write a clearly marked index inside its unique working tree and expose successful tables and parser logs from the host index. Never promote that tree or pass it to a timeline or IIS reuse. A crash, cancellation, invalid manifest or unexplained nonzero exit has no partial index.

Before sorting, check free space on the actual scratch volume. The NTFS trial used at least 8.59 GB for 1.09 GB of successful tables. Use ten times the unique CSV bytes plus 1 GiB as a planning allowance for scratch and compressed output. It is neither a guarantee nor a measured maximum. On low or unknown space, let the GUI analyst continue or skip just the timeline. Default to skipping when no interactive decision is available. Keep the check and decision in the timeline summary.

## IIS verification (v0.8.5)

If an index is locked during a rerun, retry briefly. Keep the previous HTML and CSV together and publish the current pair under a unique name. The run log must point to the current pair and warn about the alternate names.

Surface dropped rows from each successful IIS task's native parser log in the full collection and host indexes. Keep the usable tables. For combined runs, compare original line numbers as well as file counts before reusing a site's requests. A reordered or unsupported table can trigger an extra site pass. Prefer that cost over claiming complete coverage. Stream the source references and cap bookkeeping for fragmented logs.

## Navigation and timeline increment (v0.8.4)

Create the host HTML and CSV index at the end of processing when the run produced results or diagnostics. Use the run's module results, file audit and validated Juntei tasks. Preserve unrelated documents and avoid copying bulk data. A skipped run does not create a host folder. The Run log identifies the current index. Use shared topic links in the index instead of creating placeholder USB and browser folders.

Keep the sorted timeline opt-in under the full collection checkbox. Sort from the validated Parsed working directory with scratch files outside it. Publish the compressed CSV in Parsed alongside the manifest so it follows the same backup lifecycle. Include IIS alerts and omit routine requests. An empty timeline can be legitimate when records lack timestamps. Never use a previous run or combine separate host evidence with this timeline implicitly.

## Collection increment (v0.8.3)

Keep full parsing opt-in and warn about sensitive output. Use CSV and UTC with the native version 2 manifest and a run-specific HTML index inside Parsed. The IIS page can point to that index when the same run accounts for an entire service. This keeps a later replacement of Parsed from silently redirecting an old page to a new scan. Compare original W3C row counts against request source paths only when both modules run. Where coverage or identity is uncertain, spend the extra time to run the site separately. A full pass with a failed task stays under _Working. The wider host index and sorted timeline remain separate work.

## First increment (v0.8.2)

Start with targeted IIS. Keep the existing installer and use its Reinstall Selected action to update the binary and embedded rules together. Label that action for Juntei when selected. It fetches the latest release even when the installed version is current. Check command support at processing time so opening Setup does not execute downloaded software. Place the Sigma switch beside the Run controls. Publish only completed site directories under IIS\Juntei\Sites and keep a local HTML index. Hold the cross-artefact and host-wide index work until the native manifest contract has been tested. The remaining sections describe the target design.

## 1. What the analyst sees

Add one managed tool with two ways to run it. Preserve the existing module selections and paths. Both new processing choices start unchecked. A full pass can read a large volume of data, duplicate expensive parsing and produce sensitive account, browser, email and screen content. Explain that before it starts, including when selected via Select all.

| Run tools group | Choice | Behaviour |
|---|---|---|
| IIS logs, after Log Parser | Juntei – IIS access logs | Target web logs even on a partial export. Works independently of IIS config copy-out and Log Parser. |
| Cross-artefact analysis, before IIS logs | Juntei – full collection | Run automatic discovery once over the selected evidence. Includes supported IIS logs and overlapping parsers. |
| Cross-artefact analysis | Juntei – sorted timeline | Depends on the full pass in this run. Off by default. |

Show one shared **Scan IIS requests with bundled Sigma rules** option when either parser is selected. Recommend it on by default within these opt-in modules. Show the effective choice and version in the run preview. Turning it off still parses requests. Keep the existing Hayabusa rules button specific to Hayabusa.

**When both parsers are selected**, run the full pass first. Treat the IIS selection as a request to ensure coverage. Reconcile the current full pass with Ibis's independently discovered web logs. Reuse verified complete site results. Run a targeted pass for uncovered sites, including custom paths, or when host discovery fails. If file coverage cannot be established, run the whole uncertain site together and flag potential overlap. Never add the two sets of counts. Prefer the site pass in the IIS view when complete. Explain any fallback in the log. No cross-group checkbox dependency is needed.

## 2. One copy of each published result, several ways to find it

Example with Ibis hostname WEB01 and Juntei computer identity WEB01. Paths below the chosen host output root are illustrative. Only create entries for relevant work.

~~~text
WEB01\
  WEB01-Ibis-Results.html
  WEB01-Ibis-Results.csv
  Juntei\
    Parsed\
      manifest.json
      manifest.csv
      WEB01\
        NetworkActivity\
          IIS-Requests.csv
          IIS-SigmaAlerts.csv
        ProcessExecution\
          Prefetch.csv
        BrowserActivity\
        ExternalDevices\
        ...
    WEB01-Juntei-SuperTimeline.csv.gz
    _Working\
      WEB01-Juntei-Summary.json
  IIS\
    Config\
    LogParser\
    Juntei\
      WEB01-Juntei-IIS.html
      W3SVC1\                   (only for a targeted pass)
      _Working\
  WebHistory\
    BrowsingHistoryView\
    ForensicWebHistory\
    Juntei\WEB01-Juntei-Browser.html
  USB\
    ParseUSBs\
    Boobook\
    Juntei\WEB01-Juntei-USB.html
~~~

Use Get-IbisHostOutputRoot and the existing tool directory helpers. Omit the outer host and filename prefix when blank. Preserve the inner Comp directory even if its name matches the analyst label. It is part of Juntei's native data model. Keep native tables, logs, manifests and filenames together under Parsed. Renaming or redistributing them would break provenance and downstream consumers. Avoid junctions, shortcuts and duplicate bulk CSVs. A targeted pass keeps its native files inside its own collision-safe site directory.

**Start at the host index.** Generate a static offline HTML page grouped by investigative question and a sortable CSV equivalent. Put failed or partial work and IIS alerts first. Each row gives topic, tool, computer, artefact, state, relative result and log links, and any coverage warning. Show counts only where known. Include other selected Ibis tools alongside Juntei using their actual current-run results, linking to the folder when individual files are unknown. Mark unselected alternatives as such. A link to an old file is never evidence of a successful run.

Use small local HTML pages under the three shared parents above to link directly to the relevant files and back to the index. For existing host-root results such as Prefetch and MFTECmd, use the index itself. No migration of previous cases. Make links portable after moving the host folder. Encode HTML, URL path segments and spreadsheet-sensitive metadata safely. Never display raw command history, account secrets, cookies or email bodies in navigation or session logs.

### Topic map

| Analyst question or area | Juntei category and starting points | Existing Ibis comparison or context |
|---|---|---|
| Process execution | ProcessExecution, Prefetch timeline, BAM/DAM, UserAssist, SRUM | PECmd, SrumECmd, event logs |
| File system and existence | FileSystem and FileExistence, MFT, USN, I30, Recycle Bin, Windows Search | MFTECmd, AmcacheParser, AppCompatCacheParser |
| File and folder opening | FileAndFolderOpening, Office MRUs, RecentDocs, LNK, Jump Lists, ShellBags | User artefacts including LECmd, JLECmd and SBECmd |
| External devices | ExternalDevices, USB volumes | USB page with ParseUSBs and Boobook |
| Registry | Registry, keys and values | Prepared hive workflow and RegRipper |
| Startup and persistence | Persistence, services, autostarts, scheduled tasks | Registry and event log evidence |
| Account usage | Accounts, local account inventory | System summary and logon events for actual usage |
| Installed programs | Applications, installed programs | Amcache and registry |
| Lateral movement | LateralMovement, RDP cache, remote clients, UAL | SumECmd, logons, Hayabusa and Takajo |
| System information | SystemInformation, OS, profiles, time zone | System summary |
| Application history | Applications, application history | Amcache and execution artefacts |
| Audit policies | SystemInformation, audit policy | Registry and event log coverage |
| Shell history | ShellHistory, PSReadLine | User artefact copies. File time does not date each command. |
| Browser activity | BrowserActivity, browser and WebCache tables | WebHistory page with BrowsingHistoryView and Forensic Webhistory |
| Communication | Communication, Outlook items and attachments metadata | Link to relevant user context where available |
| Network activity | NetworkActivity, interfaces, shares, SRUM and IIS | SrumECmd and IIS page |
| Security products | SecurityProducts, Defender history, quarantine metadata and settings | Defender event logs and hunts |

Map actual manifest files to topics. A single task can produce files in several categories, particularly SRUM. Split Applications and SystemInformation into useful views by file. Keep unknown outputs discoverable under their native category. Two parsers reading the same record are alternate interpretations, not independent confirmation. File presence alone does not establish execution.

## 3. Setup tools and rule lifecycle

1. Add tools/juntei.json following Takajo's staged install pattern. Use id juntei, repository Yamato-Security/juntei, latest-release, ZIP pattern juntei-*-win-x64.zip, install directory Juntei and expected Juntei\juntei.exe. Normalise the versioned executable name in staging. Use the releases page for manual guidance. Verify the archive layout and any published digest before promotion. Do not add a new prerequisite or automatic Defender exclusion.
2. On Setup open and Recheck Tools, use Test-IbisToolStatus for missing, incomplete and present states. Probe the local binary with bounded version and subcommand help checks. Cache by executable identity. Show installed version, IIS, Sigma and timeline capability separately. An old or incompatible executable needs an upgrade message. Never silently omit requested scanning.
3. Download Missing Tools installs missing or incomplete copies via the existing background installer. Add an explicit **Update Juntei and bundled rules** action for installed copies. Compare stable versions on demand, show installed and offered versions, stage and verify before swapping, back up the working version and roll back on failure. Recheck after install. Keep offline setup checks and evidence runs network-free. If absent during a run, fail only the affected selection with the Setup remedy.
4. The 1.3.0 IIS rules ship inside the executable. No separate rule updater is documented. Record executable version and SHA-256 as the bundled rule identity. Do not use Hayabusa's updater or fetch an unrelated Sigma repository. Later, allow an explicit local YAML file or directory via --sigma-rules, which enables scanning and supplements bundled rules. Keep it outside the install tree, inventory hashes and report rejected rules. Never silently substitute bundled-only scanning after a custom-rule failure.

## 4. Processing contract

Build argument arrays in Ibis.Core.psm1. These examples show the intended operations with fresh, non-overlapping destinations under the output working area.

~~~text
juntei.exe auto-parse -d "<source>" -o "<new parsed directory>" --sigma
juntei.exe parse-file iis -d "<one site directory>" -o "<new site output>" --sigma
juntei.exe super-timeline -d "<validated Parsed>" -o "<new timeline.csv.gz>" --sort
~~~

* Use the selected read-only mounted or exported source. Reject overlapping source and output trees in either direction, including redirected paths. Inspect hidden entries. Test KAPE and both Velociraptor layouts. Do not broaden to a parent collection without consent. A Users-only or IIS-only tree may lack the Windows discovery marker. Explain a full-pass skip and offer the targeted mode where applicable. Never create host output for a wholly absent source artefact.
* Keep the Ibis hostname as an output label. Compare it with manifest Hostname, Comp and EvidenceRoot. Show discrepancies. If multiple computers are discovered, preserve each separately, warn prominently and suppress automatic joins with single-host Ibis results until attribution is clear. Never flatten or combine by name alone.
* Default to CSV and UTC. No extra SIEM pass, quarantine extraction, raw image ingestion or extra recovery switches initially. Full parsing uses Juntei's own evidence readers. Do not assume Ibis's replayed hive cache was used. Record this distinction when comparing results. Warn about free space and cap worker concurrency after benchmarking.
* Use the existing processing runspace switch, config order and implemented status. Run via Invoke-IbisProcessCapture with full command hints, concurrent stream draining and process-tree cancellation. Pause between safe units. Emit progress per site and parser where reliably available. Leave unrelated modules running after local failures.
* Parse manifest.json and reconcile manifest.csv, task statuses, OutputFiles, Output and Log against files on disk. Validate the manifest version and resolve paths inside the fresh output only. Reject escaping paths and unsafe links. Preserve skipped reasons and per-task errors. Never infer completion solely from exit code or file existence.
* Publish a verified complete tree together. For a normal partial run with a trustworthy manifest, keep the tree under _Working, mark the module Failed with partial coverage, and link only verified successful tasks as partial-run results. On crash, cancellation, invalid manifest or uncertain completion, quarantine the attempt and block consumers. Use Save-IbisToolOutputForFailure and Format-IbisProcessExitCode. Record structured summaries and thrown failures through the standard Ibis paths.
* Give every attempt a run ID. Back up previous managed outputs before replacement, keep them visibly separate from the current index and invalidate stale navigation on rerun. Do not overwrite unrelated files. Generate navigation once from current results after processing, including on partial failure. Log the index path. Navigation failure must leave original results accessible.
* Build the optional sorted timeline only from a complete current manifest. Include IIS alerts by default and omit bulk request events. Explicitly label any targeted-only IIS results outside this timeline. Keep the timeline separate from Hayabusa initially. Evaluate importing a verified same-run, same-host Hayabusa JSONL later. Make sort cost and temporary disk use visible.

## 5. IIS review workflow

Reuse Get-IbisIisLogLocation and safe applicationHost.config reading even when config copy-out is unchecked. Include default, legacy and configured in-evidence web paths. Preserve site identity and distinguish duplicate service names. Report off-evidence paths. Keep FTP, SMTP, NNTP and HTTPERR processing with Log Parser. Document unsupported or ambiguous logs.

Pass original W3C logs directly, never Log Parser CSVs or filtered copies. Keep each site's rotated logs together so a correlation can span files. Separate sites when identifying fields are missing. If the full scan cannot establish isolation, flag its correlations for review and prefer a site-scoped rerun. Use Ibis's W3C scan for independent coverage checks, with differences explained where possible.

The IIS page should answer **which site, what matched, and where can I check it?** Show site name and service, input files, scan state, rule identity, alert counts and links to requests, alerts, site config, Log Parser parts and rejected rows when available. Preserve encoded URLs and UTC. Trace SourceFile plus SourceLine within the correct evidence root to the original request. Show both contributing records when supplied for a correlation. Never equate CSV row number with source line.

Distinguish scanning disabled, no eligible logs, scan failed, partial coverage, completed with zero alerts and completed with alerts. Verify how the installed version represents empty results before reporting zero. Highlight NemesIIS and IIS2Bleed alongside other bundled web rules. A match may be a probe or failed attempt. Review the response, host execution, file changes and persistence before drawing a compromise conclusion.

## 6. Delivery and acceptance

| Stage | Deliverable | Required checks |
|---|---|---|
| 1 | Tool management and CLI contract | Mock releases, incomplete installs, incompatible versions, failed upgrade rollback and offline recheck. On a Windows VM capture 1.3.0 help, archive names, manifest fields, direct IIS filenames, empty results and exit codes using synthetic inputs. |
| 2 | Targeted IIS and IIS page | IIS-only export without Windows, custom and hidden paths, two sites, rotation, changing headers, malformed rows, mixed protocols, scan off/on, fixture alerts, original line lookup, site failure isolation. |
| 3 | Full collection, shared navigation and overlap handling | Mounted and triage layouts, multi-host mismatch, blank and already-selected hostname, multi-output tasks, unknown categories, sensitive metadata, portable links, both selections, missing custom sites and no double counting. |
| 4 | Sorted timeline and operational hardening | Validate relocated manifests, chronology, alert inclusion, request exclusion, low disk, locked output, stale reruns, corrupt manifests, process-tree cancellation and source hashes before/after. |

Use offline Pester fixtures and fake processes in both Windows PowerShell 5.1 and PowerShell 7. Put real-binary synthetic smoke tests under tests\manual. Verify no change to existing default modules, paths or dispatch coverage. Update README, TODO, config version, changelog and version tests when behaviour ships. Defer a separate parser-per-checkbox interface until measured costs justify selective modes.

## Upstream references

* [Juntei 1.3.0 release and Windows assets](https://github.com/Yamato-Security/juntei/releases/tag/v1.3.0)
* [Automatic discovery, categories, manifests and output options](https://yamato-security.github.io/juntei/commands/auto-parse/)
* [IIS command and site grouping](https://yamato-security.github.io/juntei/commands/execution/#parse-file-iis)
* [Super timeline inputs, sorting and provenance](https://yamato-security.github.io/juntei/commands/super-timeline/)

## Persistence Hunter and run controls (0.8.7)

Keep the optional hunt under Startup and persistence. Place the shared IIS Sigma switch directly below the IIS parser in the same scrolling module list. It applies to both IIS parsing paths, independently of the hunt.

Default to Medium and above, timestamp correlation and a per-check coverage CSV. The automatic pass lacks that CSV, so requesting it costs a separate hunt. When coverage is off and settings match, filter the current complete collection's all-severity results locally. Custom profiles or disabling correlation require a fresh hunt. Keep native collection tables intact. Publish the separate searchable report and CSVs under Persistence\Juntei, with diagnostics and prior managed reports under Persistence\_Working. Treat gaps in evidence as a coverage warning.

