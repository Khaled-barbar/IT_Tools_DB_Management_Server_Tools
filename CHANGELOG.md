# Changelog

This file records significant changes to the D4A IT Automation and Operations Toolkit. Small wording, formatting, and other minor adjustments are intentionally omitted.

The main IT Tools script and the scheduled monitoring component use separate versions because monitor code can be upgraded independently while preserving site-specific configuration and Scheduled Tasks.

For project context, architecture, and operating procedures, see the [project overview](docs/01-project-overview.md), [technical design](docs/02-technical-design.md), and [technical user guide](docs/03-user-guide.md). `version.txt` and `update-manifest.json` remain the machine-readable sources used by the automatic updater; this changelog is the human-readable release history.

## Monitoring 7.14.1 (Decide4Action 4.0 edition) - 2026-12-23

- **Update source:** the 4.0 monitor now downloads its updates from `Decide4action/D4A-ScheduledMonitor-Releases`, a public repository that holds only the monitor script, its version file, and a manifest. It is filled from the Decide4Action organization's IT Tools repository. This release moves installed 4.0 monitors to that address: later 4.0 versions are published there, not here. The 3.9 monitor and IT Tools keep their current source.

## Monitoring 7.14.0 (Decide4Action 4.0 edition) - 2026-12-23

- **Memory alert threshold:** the new `MemoryAlertThreshold` JSON setting accepts free memory (`"500MB"`, or `500`) or used memory (`"90%"`). An invalid value is rejected by `-ValidateConfiguration`.
- **New default:** memory now alerts with 500 MB or less free instead of 90 percent used, so a server with 16 GB no longer alerts with 1.6 GB still free. Existing configurations get the new default on update; set `"MemoryAlertThreshold": "90%"` to keep the previous behavior.
- Memory messages now include the free memory in MB. CPU stays at 90 percent, two consecutive runs are still required, and the log-only memory warning stays at 85 percent used. The 3.9 monitor is unchanged at 7.12.1.

## Monitoring 7.13.2 (Decide4Action 4.0 edition) - 2026-12-18

- Fixed false **Database connectivity** alerts on every Decide4Action 4.0 server (all 7.13.x releases). The helper that collects the `D4AKEY`/`D4AIV` sources declared a parameter named `IV`, which conflicts with the `-iv` alias of PowerShell's common `-InformationVariable` parameter. Every call threw `The parameter 'IV' cannot be specified because it conflicts with the parameter alias...`, so the password was never decrypted and SQL Server was never contacted; the error was reported as the generic `Database connection test failed` message. The parameter is renamed. The decryption itself was correct.

## Monitoring 7.13.1 (Decide4Action 4.0 edition) - 2026-12-17

Database connectivity fixes for servers deployed by the Decide4Action 4.0 installer. IT Tools stays at 7.13.1, and the 3.9 monitor stays at 7.12.1.

- **Alert detail:** when every SQL instance attempt failed, the alert showed only `Database connection test failed. Review the database and monitor logs for the exception details.` because the per-attempt reasons were discarded. The alert now lists each attempted SQL instance with its reason (login rejected, database not accessible, host unreachable, TLS trust, timeout, or Windows logon failure). Password values are never included.
- **Windows authentication:** the 4.0 installer can configure the API with a domain account (`user`/`password` plus a top-level `domain`, which the API signs in with NTLM). The monitor ignored `domain` and tried the account as a SQL login, which SQL Server rejected while the API worked. The monitor now opens the connection while impersonating that domain account (a network logon for a local SQL Server, a new-credentials logon for a remote one). It also reads the mssql `authentication: { type: 'ntlm', options: { ... } }` form.
- **Database keys:** the 4.0 installer encrypts passwords with the machine-level `D4AKEY`/`D4AIV` when a valid pair exists, otherwise with its own key in `installer-key.json` (`%ProgramData%\Decide4Action\Installer`, or `D4A_INSTALLER_DATA`). That file is now the last key source tried, after the environment, the instance service environment, and `API\.env`. The decryption itself (AES-256-CBC, base64 key and IV) is unchanged from 3.9 and matches the 4.0 API's `DecryptPassword.js`.
- **Error classification:** SQL errors wrapped by PowerShell are unwrapped before classification. SQL error 916 (the login has no access to the configured database) now has its own message. A decrypted value containing DEL (0x7F) is rejected as not printable, like the 4.0 installer does.

## 7.13.1 / Monitoring 7.13.0 (Decide4Action 4.0 edition) - 2026-11-24

- Fixed **Add New Site Monitoring** stopping with `A parameter cannot be found that matches parameter name 'Directory'` during Decide4Action version detection on servers without a `D:` or `E:` drive. `Get-ChildItem -Directory` is a FileSystem-provider parameter that cannot be bound for a path on a missing drive, even with `-ErrorAction SilentlyContinue`. Detection now checks each default `Decide4Action` base folder exists and lists it with .NET, skipping missing drives, missing folders, and unreadable folders.

## 7.13.0 / Monitoring 7.13.0 (Decide4Action 4.0 edition) - 2026-11-24

Added `D4A-ScheduledMonitor-4_0.ps1`, a monitoring edition for servers deployed with the Decide4Action 4.0 installer. It is based on Monitoring 7.12.1 and keeps its checks, thresholds, notification, cooldown, recovery, maintenance-window, and rule-key behavior. The 3.9 monitor (`D4A-ScheduledMonitor.ps1` and the `D4A-ScheduledMonitor-v5.ps1` bridge) is unchanged at 7.12.1.

**Monitoring 7.13.0 (4.0 edition): integration fixes**

- **Release channel:** the edition updates only from the new `d4a40Monitoring` definition and `monitor-4_0-version.txt`. The channel is set by a `# D4A-Monitor-Channel: d4a40` header, not by the filename, so a copy vendored as `D4A-ScheduledMonitor.ps1` by the 4.0 installer is never replaced by the 3.9 release, and a 3.9 script is rejected as an update. The 3.9 logic would otherwise have put any non-canonical filename on the legacy `-v5` channel.
- **Update opt-out:** the new `AutomaticUpdateEnabled` JSON setting (default `true`) lets a copy managed by the installer pin its version without changing the Scheduled Task arguments.
- **Instance discovery:** a folder counts as a 4.0 instance only when it contains `API\dbconfig.js` and is also confirmed by an attached Windows service, the JSON configuration, or the installer `<base>\Runtime` folder. Copied folders and drive roots are ignored. Finds 4.0 instances below `<base>\<instance>` (default `C:\Decide4Action\<name>`) from Windows service paths and NSSM parameters, `D4AInstallRoot`, the new `D4ABaseFolder`, `D4A_HOME`, and the default bases. 3.9 roots are still recognized. `-ShowConfiguration` lists the discovered instances, services, and API ports.
- **Database settings:** reads `<instance>\API\dbconfig.js` (4.0) as well as `Services\API\dbconfig.js` (3.9), including paths derived from Data Collector services.
- **Database keys:** `D4AKEY`/`D4AIV` are no longer required at machine level. When they are missing, the monitor reads them from the Windows service environment of the instance API service (service `Environment`, NSSM `AppEnvironmentExtra`, or a WinSW `<env>` entry), where the 4.0 installer stores them, and then from an `API\.env` file. Every candidate is tried. Key values are never logged; the run log records only the source used.
- **Email:** the Node email helper receives the matching keys in its own process environment, so `dbconfig.js` can decrypt its SMTP settings on 4.0 servers. The installer Node runtime under `<base>\Runtime\node-v*` is also used when Node is not on `PATH`.
- **API port:** API ports are no longer assumed to be `32167`. The monitor discovers the port each instance API service (and its child processes) listens on. The API listener check now runs per instance API service. It uses two-run confirmation, alerts only when the process and port inventories both succeeded, and keeps the 3.9 port check when a 3.9 installation runs on the same server. Direct-API failures on a discovered address are log-only until `LocalApiAddress` confirms it; public API and API health checks still alert. A local API address stored by IT Tools on port 32167 is redirected for the run when nothing listens on 32167 and exactly one 4.0 API port exists. A `LocalApiAddress` changed from the default is always used as configured.
- **API protocol:** when the direct API does not answer over the configured protocol but answers over the other one (HTTP or HTTPS, the Watchdog `apiProtocol` case), the run continues with the working protocol and logs a non-notifying warning to update `LocalApiAddress`.
- **API routes:** on 4.0 servers, an HTTP 404 on the API health route or on a direct-API performance route is logged without a notification, because the API answered but the route differs. Public API routes still alert on HTTP 404, since nginx or IIS routing usually causes it. Routes can be set with the new `ApplicationPerformanceEndpoints` setting.
- **Services:** installer-named services whose executables are inside a discovered 4.0 instance folder, and the machine-wide 4.0 Watchdog service, are now monitored even when their names do not start with `D4A`/`Decide4Action`. Broker and web services keep their dedicated checks, and 3.9 servers keep exactly the 3.9 service scope.
- **Watchdog:** the 4.0 Node Watchdog service logs in `<instance>\logs`, `<base>\logs`, or its service folder are analyzed as log-only evidence (restarts, possible restart loops, failures, and inactivity beyond the new `WatchdogLogStaleMinutes`). The legacy `Log\TaskSchedulerOutput` analysis is kept for servers still running the PowerShell Watchdog, including below 4.0 instance folders.
- **Data Collector:** because the 4.0 Watchdog no longer writes Data Collector `LastEventTime` evidence, the monitor reads the latest event time directly from `P4A_LineMonitoringStatus` with a read-only, time-limited query when that table exists. Results are log-only by default because idle lines are normal outside production. The new `DataCollectorSqlFreshnessAlerts` setting makes the critical threshold notify.
- **Behavior on 3.9 servers:** with no 4.0 instance, database discovery, nginx search, Windows-event relevance, email `dbconfig.js` choice, and service scope are exactly those of Monitoring 7.12.1.
- **nginx and events:** on 4.0 servers, machine-wide nginx is found from an nginx service installed below `<base>`, or in `<base>\nginx`. Windows-event relevance adds the discovered API ports and Watchdog events. `netstat` parsing no longer depends on the localized `LISTENING` text.
- **Logs:** `monitor-logs\README.txt` gains a "DECIDE4ACTION 4.0 EDITION" section.

**IT Tools 7.13.0**

- **Add New Site Monitoring** detects whether the server runs Decide4Action 3.9.x or 4.0 and asks the operator to confirm. 4.0 deployments download and verify `D4A-ScheduledMonitor-4_0.ps1` from the `d4a40Monitoring` release, default to the machine-wide `<base>\Monitoring` folder (created on confirmation), and write a 4.0 JSON configuration without the legacy `TaskSchedulerOutput` Watchdog path. That configuration includes `D4ABaseFolder`, `MonitorPlatform`, `AutomaticUpdateEnabled`, `ApplicationPerformanceEndpoints`, `DataCollectorSqlFreshnessAlerts`, and `WatchdogLogStaleMinutes`.
- **Monitoring Version Update** selects the release that matches the installed edition. On a server upgraded to 4.0, it offers to switch a 3.9 monitor to the 4.0 edition while keeping its filename, settings, logs, ignore rules, and Scheduled Tasks. Cross-edition switches are not treated as downgrades, and the template edition is verified after download. When switching to 4.0, a 3.9 `D4AInstallRoot` and a `Log\TaskSchedulerOutput` `WatchdogLogRoot` are removed from the configuration after the backup, so the 4.0 monitor does not keep checking a stale installation. A 3.9 installation that still runs is found again from its Data Collector service.
- Version detection treats a folder found by scanning `C:`/`D:`/`E:\Decide4Action` as 4.0 only when the installer `Runtime` folder sits beside it.
- Task names, task arguments, and the JSON location are unchanged, so existing tools and the planned Decide4Action installer Monitoring tab recognize monitors of both editions.

## 7.12.4 / Monitoring 7.12.1 - 2026-10-30

- Added the official signed `SqlServer.22.4.5.1.nupkg` release package for database tools on servers where PowerShell Gallery or NuGet access is unavailable.
- SqlServer installation now uses finite online checks and timeouts, then validates and installs the package beside IT Tools directly into the current user's module path without requiring PowerShellGet or the NuGet provider.
- Offline installation verifies the pinned SHA-256, module name, module version, manifest, and `Invoke-Sqlcmd` command before reporting success. Missing or invalid packages display the public download URL and exact destination path.

## 7.12.3 / Monitoring 7.12.1 - 2026-10-30

- Added **Execute SQL update folder (recursive)** to Database Tools for approved DBUpdate-style deployments against the currently selected database.
- The workflow preflights every `.sql` file in the selected folder and its subfolders, blocks hidden server/database switching directives, creates one timestamped backup per detected existing target table, and executes files in deterministic path order.
- A red destructive-action warning requires `y` or `yes`; `n`, `no`, or `q` aborts without changes. Successfully executed files are removed, while SQL failures and removal failures remain with a final reason summary.

## 7.12.2 / Monitoring 7.12.1 - 2026-10-30

- Added the signed `nodemailer-9.1.1.tgz` release package for monitoring installation on servers without internet access. Version 9.1.1 is pinned for compatibility with existing Node.js installations.
- Monitoring setup now reuses a healthy approved Nodemailer installation, performs an eight-second npm registry check, and applies finite online-install timeouts instead of waiting indefinitely.
- When npm is unavailable, IT Tools verifies the local package SHA-256, installs it in offline mode, and confirms with Node.js that Nodemailer can be loaded.
- Missing or corrupted local packages stop safely and display the GitHub download URL, IT Tools folder, and exact destination path.

## 7.12.1 / Monitoring 7.12.1 - 2026-10-30

- Made the latest-release check optional for new monitoring installations and monitoring version updates when GitHub is unavailable.
- When online verification fails, IT Tools now accepts an existing `D4A-ScheduledMonitor.ps1` beside the main script only after validating its PowerShell syntax and monitoring version headers.
- Disk Analyzer, DBConfig Diagnostic, SMTP Diagnostic, Watchdog Checker, and downloadable SQL companions now check for a verified update when selected and fall back to their safe local copy when the server is offline.
- Missing or unsafe local files now show the direct download URL, the IT Tools folder, and the exact destination path required for manual installation.

## 7.12.0 / Monitoring 7.12.1 - 2026-10-29

- Added offline fallback support for standalone companion PowerShell tools, including Watchdog Checker, DBConfig Diagnostic, SMTP Diagnostic, and Disk Analyzer.
- When online manifest or update verification fails, IT Tools now uses an existing non-empty local companion script after PowerShell parser validation and clearly states that its release version could not be verified.
- When no safe local copy is available, IT Tools now explains the likely internet or network restriction, prints the manual-download URL, and prints the exact folder path where the companion file must be placed.

## Monitoring 7.12.1 - 2026-10-28

- Added persistent two-run confirmation for Windows-service, SQL-engine, MQTT, web-infrastructure, API-listener, and Watchdog service-log alerts.
- The first failed monitoring run is logged but cannot notify, giving Watchdog time to complete an automatic service restart. Only the same rule failing on the immediately following monitoring run becomes notification-eligible.
- A healthy or missing result on the next run resets the pending counter. Alerts that were actually delivered after two failures retain the existing recovery-notification behavior.

## Monitoring 7.12.0 - 2026-10-27

- Suppressed all Watchdog `Failed to publish health data` evidence, including timeout and transport failures, because direct endpoint and Windows-service checks remain the authority for actionable availability alerts.
- Added a healthy result under the same Watchdog rule key when publication failure is the only recent evidence, allowing previously delivered publication alerts to send their normal one-time recovery notification.
- Other actionable Watchdog Scheduler evidence remains eligible for alerting and prevents a false recovery for the shared Scheduler rule.

## 7.11.1 / Monitoring 7.11.2 - 2026-10-19

- Manual monitoring commands launched from IT Tools now wait for an overlapping scheduled or manual run to finish instead of immediately returning an overlap warning.
- IT Tools shows five-second wait progress and enforces a 15-minute timeout before starting the selected command.
- A temporary process environment marker lets the updated monitor preserve the wait across the launch handoff without adding an incompatible command-line parameter. Scheduled Task executions retain the existing skip-on-overlap behavior.

## Monitoring 7.11.1 - 2026-10-19

- Synchronized the `D4A-Monitor-Version` and `D4A-Monitor-Release-Date` header comments with the embedded runtime metadata and release manifest in both canonical and legacy monitoring payloads.
- Restored automatic-update compatibility for Monitoring 7.11.x by ensuring downloaded-script metadata validation sees the same version and release date advertised by `monitor-version.txt` and `update-manifest.json`.

## 7.11.0 / Monitoring 7.11.0 - 2026-10-19

- Watchdog API timeout/restart evidence is reconciled with the current API endpoint and API service/listener checks. A completed restart followed by healthy live checks is soft-ignored and explicitly resolves the original Watchdog rule; the alert remains actionable when the endpoint or service is still unhealthy.
- Every alert receives a random `D4A-XXXXXXXXXXXX` notification reference shown in email and Discord and saved with the delivered issue. The matching recovery reuses the same reference.
- Forced recovery can resolve a saved alert by pasted notification reference, recheck its exact rule, and either send recovery or display the original and current failure details. A single legacy Watchdog alert without a reference remains recoverable by selecting **Watchdog service logs**.
- IT Tools now exposes `R` in the guided recovery target list for pasting a notification reference and validates that reference before running the monitor.

## Monitoring 7.10.6 - 2026-10-09

- Excluded the optional Watchdog health-publication failure caused specifically by a missing `dbo.D4A_Health_GenerateHealthData` stored procedure; no Scheduler alert is generated for this evidence.
- Excluded the informational `[config] mqtt-broker uptime: ... stale ... grace ...` threshold declaration so the word `stale` is not mistaken for an active MQTT failure.
- Other health-publication exceptions, missing stored procedures, and actual MQTT stale conditions remain actionable.

## 7.10.5 / Monitoring 7.10.5 - 2026-10-09

- Added option `0`, **Add planned maintenance**, to the **Execute Monitoring Commands** menu.
- The guided workflow supports numbered Once, Daily, Weekly, and Monthly schedules, validated start/end times, overnight intervals, and an optional maintenance comment.
- Monitoring now suppresses checks and notifications for the full configured start/end interval while preserving legacy one-to-three-minute `DurationMinutes` entries.
- Planned maintenance changes back up the JSON configuration, validate the updated file, roll back failed changes, and record the confirmed configuration update in the action log.

## Monitoring 7.10.4 - 2026-10-09

- SQL Database Engine service health is now evaluated as aggregate availability: an alert is sent only when no detected `MSSQLSERVER` or `MSSQL$<instance>` service is running.
- Stopped leftover or secondary engine instances are recorded as individually ignored while any engine is available, and historical per-service keys receive healthy results so earlier false alerts can recover.
- SQL Server Agent, Browser, Full-text, Analysis Services, CEIP, and VSS services remain excluded from mandatory Database Engine availability.

## 7.10.4 - 2026-10-05

- Updated Watchdog Checker for both legacy and recent installed Watchdog policies without executing their entry points.
- Healthy API, queue, workflow, KPI, and scheduled-command simulations now complete their in-memory recovery paths instead of reporting null-array execution errors.
- Added reviewed compatibility for newer MQTT uptime, MQTT subscription, and service-discovery helpers, plus dynamic service ensure checks and daily-restart guards.
- A missing optional service that the Watchdog explicitly skips is now reported as skipped rather than as a diagnostic execution failure.

## 7.10.3 - 2026-10-05

- Fixed Watchdog Checker compatibility with installed Watchdogs that initialize their state folder inside a protected top-level discovery loop.
- Made nested policy descriptions null-safe so unsupported or optional configuration values cannot terminate the diagnostic.
- Excluded configuration helper calls from the health-check report while retaining the installed Watchdog's actual checks.

## 7.10.2 - 2026-10-05

- Updated Watchdog Checker configuration parsing to support restricted `Get-ConfigValue` reads used by newer installed Watchdog versions, including `apiProtocol` and paths needed to build `monitoringConfig`.
- Missing nested policy values now produce a contained compatibility result instead of terminating the diagnostic with `Cannot index into a null array`.
- Watchdog Checker now checks its signed companion release whenever the troubleshooting feature opens and automatically installs a verified newer copy.

## 7.10.1 - 2026-10-05

- Corrected the main IT Tools release hash using the staged Git blob so automatic updates validate the same bytes published by GitHub.

## 7.10.0 - 2026-10-05

- Fixed on-demand Watchdog Checker downloads by correcting release-manifest hashes to match the exact bytes served by GitHub.
- Refreshed affected companion-file hashes using commit-pinned raw downloads so line-ending conversion on Windows cannot invalidate release verification.

## Monitoring 7.10.3 - 2026-10-02

- Fixed 24-hour duplicate-alert suppression for checks that do not produce a result in every scan, including Watchdog log checks with short evidence windows.
- Automatic cooldowns now remain active through inconclusive scans and are removed only when the same rule key receives an explicit healthy result, preserving recovery notifications.

## 7.9.4 - 2026-09-30

- Added a separated final SMTP result block with overall, connection/authentication, and optional delivery status, plus a sanitized failure reason and recommended action.
- Replaced the SMTP diagnostic's generic pause with `R` to rediscover configurations and restart or `q` to return to Troubleshooting.

## 7.9.3 - 2026-09-30

- Added **SMTP Delivery Diagnostic** to Troubleshooting as a verified, independently updateable companion script.
- Added numbered automatic discovery of `dbconfig.js` files from active Decide4Action Data Collector installations, plus `M` for masked manual SMTP host, port, TLS, username, and password entry.
- SMTP checks verify connectivity, TLS, and authentication without sending by default, with a separate opt-in test message after a secure configuration succeeds.

## 7.9.2 - 2026-09-30

- Split the SQL session diagnostic into **Pending SQL Queries** first and **Sleeping User Sessions** second for faster review.
- Selecting a Session ID now prints the current statement and the full current or most recently executed SQL command in dedicated, readable output blocks.

## 7.9.1 - 2026-09-30

- Expanded **Pending SQL queries** to include sleeping user sessions by starting from `sys.dm_exec_sessions` and using the connection's most recent SQL handle when no request is active.
- Added blocking relationships, blocking-session identification, waits, open transactions, active and idle durations, connection metadata, current statement, and recent SQL preview. Session details now work for both active and sleeping sessions.

## 7.9.0 - 2026-09-30

- Added a Windows Authentication option immediately after the manual SQL credential option in Database Tools. It uses the current Windows account, supports detected or manually entered SQL Server instances, and presents a numbered database selection.
- Propagated Windows Authentication through shared `Invoke-Sqlcmd`, SQL-file execution, database search, performance, import/export, and transactional ADO.NET connection paths without storing a database password.

## Monitoring 7.10.2 - 2026-09-30

- Watchdog `service not found` evidence is now reconciled with live Windows services by component type. A former API, App, Data Collector, MDC, PLC, Mosquitto/MQTT, Nginx, Node-RED, reverse proxy, IIS, Watchdog, or Scheduler name is soft-ignored when a renamed `Running/OK` counterpart exists.
- Alias resolution emits an explicit healthy result on the original Watchdog rule key, allowing previously delivered false missing-service alerts to send recovery notifications.

## Monitoring 7.10.1 - 2026-09-30

- Disabled duplicate MDC, PLC, Mosquitto/MQTT, and Nginx services are soft-ignored when another renamed service in the same family is running. Existing per-service result keys are retained so an ongoing duplicate-service alert can recover.
- SQL service alerts now apply only to Database Engine services (`MSSQLSERVER` and `MSSQL$<instance>`). SQL Server Agent and Browser are explicitly treated as optional, while CEIP and VSS Writer remain excluded.

## Monitoring 7.10.0 - 2026-09-30

- Soft-ignores Watchdog evidence when either the optional `PLC` or `D4A_PLC` service is not installed, and emits an explicit healthy result that can recover previously delivered missing-service alerts.
- Database internal free-space alerts now require both less than 500 MB unallocated space and disabled file autogrowth. Low space with enabled autogrowth is healthy; restoring free space or enabling autogrowth sends recovery for an ongoing alert.
- Database file results now include the physical filename and `AutoGrowthStatus`; an unknown autogrowth state is diagnostic-only and cannot falsely clear an active alert.

## Monitoring 7.9.1 - 2026-09-25

- A previously delivered Watchdog SQL availability alert now receives one recovery notification as soon as every configured direct database probe successfully completes `SELECT 1`.
- Recent shutdown evidence still inside the Watchdog log lookback window no longer delays recovery after live SQL connectivity has been confirmed.

## Monitoring 7.9.0 - 2026-09-25

- Added JSON-configured one-time, daily, and weekly maintenance windows. Monitoring checks and all notifications are skipped for a configurable one-to-three-minute period after the scheduled start.
- Existing configurations automatically receive an empty `MaintenanceWindows` array while retaining all site-specific settings.
- Watchdog SQL `SHUTDOWN is in progress` and session kill-state failures are consolidated into the existing debounced database availability/connectivity incident instead of producing separate Scheduler alerts.

## Monitoring 7.8.5 - 2026-09-25

- Treats Watchdog messages stating that `D4A_PLC` was not found and its PLC connection check was skipped as a healthy optional-component result instead of an alert.
- Forced PLC recovery notifications now state that PLC is not configured on the server and that the check was skipped.

## Monitoring 7.8.4 - 2026-09-25

- Fixed the forced-recovery command when exactly one healthy result matches the selected target. The result now remains an array, preventing strict-mode failure when notification logic reads its count.
- Zero, one, and multiple forced-recovery results now follow the same array-safe notification path.

## 7.8.1 - 2026-09-25

- Added **Database internal free space** to the guided component list used by the forced-recovery monitoring command.

### Monitoring 7.8.3 - 2026-09-25

- The existing dbconfig-based database probe now queries `sys.database_files` through the same verified SQL connection and reports total size plus unallocated internal space for each non-log `ROWS` file.
- A database data file with less than 500 MB unallocated produces a notification-eligible per-file alert. Values at exactly 500 MB remain healthy, `_log` and SQL `LOG` files are excluded, and query failures are logged without being misreported as low-space alerts.
- Stable per-database/file rule keys allow the normal 24-hour cooldown and recovery notification workflow to apply when capacity is increased.

## 7.8.0 - 2026-09-25

- Added **Execute Monitoring Commands > Check a component and force a recovery notification if healthy** with numbered discovered services and standard application/resource targets.
- Operators can select `M` to enter a Windows service name, display name, monitoring check, component text, or rule key without typing a PowerShell command.

### Monitoring 7.8.2 - 2026-09-25

- Added `-ForceRecoveryTarget`, which performs live monitoring checks and sends a recovery through enabled channels only when every matching result is `OK`.
- Manually named Windows services not represented by a normal monitor result are checked directly and must be running. Unrelated active alerts are logged but are not delivered during the focused forced-recovery command.

## Monitoring 7.8.1 - 2026-09-23

- Nginx and Watchdog log discovery now skips paths on unavailable drives instead of aborting the monitoring run with `Cannot find drive`.
- Both checks now fall back to the application root containing the installed monitor, so stale `D:` configuration or environment paths do not block a valid installation on `C:`.

## Monitoring 7.8.0 - 2026-09-23

- Successful Discord delivery now creates the same automatic 24-hour per-issue cooldown as successful email delivery, preventing the same alert from being posted every monitoring cycle.
- Discord-only alerts now persist notification state, allowing the monitor to send a recovery when the same check later explicitly returns `OK`.
- Notification and recovery state is committed when at least one enabled delivery channel succeeds; partial email or Discord delivery failures no longer break suppression or recovery tracking.

## 7.7.2 - 2026-09-16

- Watchdog Checker now discovers `D4AWatchdog.ps1` and `TaskScheduler.ps1` from Decide4Action Data Collector installation paths and presents numbered file choices while retaining manual full-path entry.
- After a diagnostic, `R` repeats the same watchdog, `M` refreshes the detected list and changes the selection, and `Q` returns to the Troubleshooting menu.

## 7.7.1 - 2026-09-16

- New monitoring deployments now write `EnableEmailNotifications` as `false`, while preserving configured recipient addresses for optional later use.

### Monitoring 7.7.0 - 2026-09-16

- Email delivery is now disabled by default. Existing site configurations automatically add `"EnableEmailNotifications": false` after the monitor updates, and email can be enabled per site by changing the value to `true`.
- Discord delivery remains independent. Test or daily email commands are skipped cleanly while email is disabled, without blocking normal checks, logs, or eligible Discord alerts.

## 7.7.0 - 2026-09-16

- Added **Troubleshooting > Watchdog Checker**, which accepts an installed `D4AWatchdog.ps1` path and launches a standalone, read-only dry-run diagnostic with plain-language check results, predicted actions, root-cause guidance, and handling steps.
- Added `Test-InstalledD4AWatchdog.ps1` as an on-demand companion. Its first download is verified against the release manifest and parsed before launch; an existing downloaded copy participates in future IT Tools automatic updates.

## Monitoring 7.6.6 - 2026-09-11

- Combined duplicate Watchdog SQL Server connection failures from API, workflow, KPI, and scheduler logs into one shared database-connectivity incident.
- The first newly observed Watchdog SQL connectivity failure batch is logged without notification. A single alert becomes eligible only after a second freshly timestamped failure batch is detected on a consecutive monitoring run; rereading the same entries does not advance the counter.

## Monitoring 7.6.5 - 2026-09-11

- Replaced broad Watchdog keyword matching with structured entry classification. Explicitly healthy evidence such as `Application error events: healthy (no matching events)` is ignored and can no longer generate a false Mosquitto alert.
- Successful service recovery and Watchdog event-query failures are retained as non-notifying warnings, while confirmed unhealthy states, stopped or missing services, timeouts, crashes, detected error events, and failed restarts remain notification-eligible alerts.

## Monitoring 7.6.4 - 2026-09-11

- Aligned database password resolution with the standalone connectivity tester so primary `dbConfig` passwords can be either AES-encrypted or plaintext without heuristic misclassification.
- Remote named SQL instances now use the proven `tcp:server\instance` data source format from `options.instanceName`; local and unnamed-instance behavior remains unchanged.

## 7.6.2 - 2026-09-11

- Fixed the monitoring installation wizard so a valid Discord webhook URL advances to the deployment summary instead of repeating the same prompt.
- Site collection now asks whether another frontend site should be added. Pressing Enter continues to the existing per-site friendly-name and API-address questions, and `P` can remove and correct the most recently entered site.

## Monitoring 7.6.3 - 2026-09-10

- Synchronized the machine-readable `D4A-Monitor-Version` header with the embedded monitor version and release manifest so IT Tools and automatic monitoring updates consistently detect the current release.

## 7.6.1 - 2026-09-10

- Manual monitoring commands launched from IT Tools now stream results as they are produced and preserve severity colors: `INFO` is blue, `OK` is green, `WARNING` is yellow, and `ALERT`, `ERROR`, or `FATAL` is red.

## Monitoring 7.6.2 - 2026-09-10

- Corrected database connectivity monitoring to test only the exact primary `dbConfig` object from each discovered `dbconfig.js` file, preventing duplicate checks for secondary application configurations.
- The monitor now honors `options.instanceName` as the authoritative SQL named instance. Local and remote SQL targets are constructed directly from that setting, then the configured database is selected and tested with `SELECT 1`; unrelated instances are no longer probed.
- Configurations without `options.instanceName` retain the legacy SQL-instance discovery fallback.

## Monitoring 7.6.1 - 2026-09-10

- Standardized monitor console colors by severity: `INFO` is blue, `OK` is green, `WARNING` is yellow, and `ALERT` or `ERROR` is red. Daily monitoring log files remain unchanged.

## 7.6.0 - 2026-09-10

### Monitoring 7.6.0 - 2026-09-10

- Added read-only database connectivity monitoring. For every complete `dbConfig*` object found in `dbconfig.js` files discovered from active D4A Data Collector services, the monitor decrypts the configured password only in memory and runs `SELECT 1` against the configured database.
- Added the configurable `DatabaseConnectionTimeoutSeconds` setting, defaulting to 10 seconds. New installations receive the setting and existing monitoring configurations add it automatically during their next run.
- Database results identify only the configured database and dbConfig object; SQL hostnames, usernames, passwords, connection strings, encryption keys, and IV values are never written to monitoring logs or notifications.

## 7.5.1 - 2026-09-09

### Monitoring 7.5.1 - 2026-09-09

- Fixed the no-notification validation path so a run using both `-DisableEmail` and `-DisableDiscord` completes its health checks and logs without requiring an enabled delivery channel.

## 7.5.0 - 2026-09-09

### Monitoring 7.5.0 - 2026-09-09

- Changed **Site Monitoring > Execute Monitoring Commands > Run monitoring without notifications** to run the full health check and write logs while suppressing both email and Discord webhook delivery. The monitor records the intentional suppression in its run log.

## 7.4.10 - 2026-09-03

- Extended automatic D4A database connection discovery to evaluate every complete `dbConfig*` object in a detected `dbconfig.js` file. Remote SQL Server hostnames and IP addresses now retain their configured TCP port and use an explicit TCP SQL endpoint, while local configurations continue to work normally.
- Kept the database-selection screen limited to database names and retained the manual connection workflow as a fallback. Stored passwords are still decrypted only in memory; legacy plaintext configurations are supported without displaying the password.

## 7.4.8 - 2026-09-03

- Fixed DBConfig Diagnostic 1.5.1 so the detailed scan report is rendered in the same PowerShell window after interactive launch instead of being lost in a child process.

## 7.4.7 - 2026-09-03

- Updated DBConfig Diagnostic to 1.5.0. It discovers D4A `dbconfig.js` files from active Data Collector service executable paths, lists multiple detected installations by full path, and retains manual selection when discovery is unavailable.

## 7.4.6 - 2026-09-02

- Added **Troubleshooting** as the third top-level menu and the on-demand **DBConfig.js Diagnostic** feature. It downloads `Test-DBConfigFile.ps1` only when selected, verifies its manifest hash and PowerShell syntax before launch, and automatically refreshes an existing downloaded copy through future IT Tools releases.
- Added DBConfig Diagnostic 1.4.1 with `q` support at the interactive configuration-path prompt.

## 7.4.5 - 2026-09-02

### Monitoring 7.4.2 - 2026-09-02

- Added the editable `LocalApiAddress` setting for the Direct API performance probe. New deployments write `http://127.0.0.1:32167/`; existing canonical and legacy monitoring configurations add it automatically with a one-time pre-migration backup, preserving all public site and API endpoint settings.

## 7.4.4 - 2026-09-02

- Corrected automatic-update integrity validation to use the exact LF byte stream published by GitHub rather than local Windows line endings. The updater now provides the SHA-256 verification reason while it retries a temporarily inconsistent release.

## 7.4.3 - 2026-09-02

### Monitoring 7.4.1 - 2026-09-02

- Added configurable API endpoints aligned with each frontend site in `D4A-ScheduledMonitor.config.json`. New deployments and site-addition workflows prompt for an API endpoint per site, with Enter retaining the established derived default. Existing configurations are migrated safely to their current derived API endpoints and can be updated through **Update Existing Monitoring Settings**.

## Monitoring 7.4.0 - 2026-09-02

- Added Windows-service monitoring for detected Node-RED, Nginx, reverse proxy, IIS, World Wide Web Publishing Service, and Internet Information Services services. A service outside `Running/OK` uses the established alert and recovery notification workflow.

## 7.4.2 - 2026-09-01

- Simplified automatic D4A database selection: the connection screen now refers to active Decide4Action installations and displays only numbered database names.

## 7.4.1 - 2026-09-01

- Added automatic Database Tools connection discovery for active Decide4Action Data Collector installations. The toolkit resolves each installation's `Services\API\dbconfig.js`, selects its configured database, decrypts the existing password only in memory using the installed `D4AKEY` and `D4AIV` environment variables, and verifies the connection before starting the session.
- Retained the existing username/password workflow as an explicit manual fallback available by typing `M` at the automatic database-selection prompt.

## 7.4.0 - 2026-09-01

- Extended user-initiated file searches, Data Collector event tracing, and recent-file scans to a finite 10-minute timeout, with clear progress messaging for large folders and logs.
- Removed duplicate Monitoring release headings from the changelog.

### Monitoring 7.3.0 - 2026-09-01

- Added automatic database service monitoring for installed SQL Server Database Engine instances, SQL Server Agent instances, and SQL Server Browser. A detected service that is not `Running/OK` sends the existing service alert and recovery notification. SQL CEIP telemetry and SQL VSS Writer are excluded.

## 7.3.1 - 2026-08-31

### Monitoring 7.2.0 - 2026-09-01

- Corrected mojibake in recovery notifications by repairing historical alert state before rendering the check name, category, alert value, and current value.

### Monitoring 7.1.2 - 2026-08-31

- Recovery notifications now display the alert-time value and the current recovered value for resource, endpoint, and service checks. Existing alert state created by an earlier version remains compatible and identifies when an original measurement is unavailable.

### Monitoring 7.1.1 - 2026-08-31

- Corrected Discord embed rendering so line breaks and Markdown markers are sent as actual Discord formatting rather than literal PowerShell escape text.
- Standardized the notification time as `DAY HH:MM:SS` and strengthened legacy UTF-8/Windows-1252 name repair for accented monitoring names.
- Added a safe Discord webhook placeholder and explanatory note to new and automatically updated local monitoring configurations. The placeholder is not treated as a configured credential.

## 7.3.0 - 2026-08-31

### Monitoring 7.1.0 - 2026-08-31

- Reworked Discord embeds with preserved line breaks, readable sections, and Discord-rendered severity markers for alerts, warnings, site/API outages, and recovery notifications.
- Added an optional Discord webhook step to the new-monitor deployment wizard. The URL is validated, stored only in the local JSON configuration, and never displayed, logged, or committed.
- Added `P` navigation to return to the previous answer during the safe monitoring-deployment selection wizard before files, packages, or Scheduled Tasks are changed.

## 7.2.3 - 2026-08-28

### Monitoring 7.0.1 - 2026-08-28

- Added a **Run monitoring and send concise Discord status** command under Site Monitoring > Execute Monitoring Commands.
- The Discord-only status runs the full health check and sends a compact summary even when healthy, with endpoint availability, D4A and Mosquitto service status, and CPU, memory, and disk usage. It does not send an email or change alert cooldown and recovery state.

## 7.2.2 - 2026-08-28

### Monitoring 7.0.0 - 2026-08-28

- Renamed the canonical monitoring release to `D4A-ScheduledMonitor.ps1` for all new deployments.
- Added a two-channel verified update definition: the canonical file is used by new deployments, while `D4A-ScheduledMonitor-v5.ps1` remains an identical compatibility payload for installed versioned monitors.
- Existing monitor files continue to update in place with their current filename and Scheduled Task path, including older `v5`, `v6`, and custom versioned filenames; no manual rename is required.

## 7.2.1 - 2026-08-25

### Monitoring 6.10.3 - 2026-08-28

- Added optional Discord webhook delivery alongside the existing email path for alerts, recovery notices, test runs, and daily summaries.
- Discord uses compact native embeds that identify the site, notification type, affected component, server, timestamp, diagnostic details, rule key, and monitoring log; webhook credentials stay only in the local JSON configuration and are never written to logs or release files.
- Email and Discord deliveries are isolated so an issue in one channel does not block the other. Existing cooldown and recovery state remains tied to successful email delivery to preserve the established alert policy.

### Corrected

- SSL Checker now uses an explicit TLS 1.2 handshake rather than the legacy-incompatible `SslProtocols.None` value.

### Monitoring 6.10.2

- Automatic monitoring-update backups are now created only after the downloaded release and local configuration validate. Only successful updates retain a backup, the newest three folders are kept, and a failed-update backup is removed after a successful restore.
- Safely handle Scheduled Task action types that do not expose an `Arguments` property, preventing the prior automatic-update warning.

### Monitoring 6.10.1

- Certificate inspections now explicitly negotiate TLS 1.2. SSPI and legacy TLS-runtime inspection failures are recorded as non-notifiable warnings because endpoint availability is checked independently.

## 7.2.0 - 2026-08-25

### Corrected

- Forced TLS 1.2, and TLS 1.3 where supported, before GitHub API and release-file requests. This resolves companion-script download failures on Windows PowerShell sessions that inherit obsolete TLS defaults, without bypassing certificate validation.
- Applied the same verified download path to on-demand companion files, including the monitoring template used by **Add Site Monitoring**.

### Monitoring 6.10.0

- Monitoring self-updates now explicitly enable TLS 1.2, and TLS 1.3 where available, before contacting GitHub.

## 7.1.16 - 2026-08-21

### Corrected

- Automatic updaters now resolve the current `main` commit through GitHub and download the manifest, IT Tools, and monitoring files from that immutable commit. This prevents CDN cache skew between individual release files; a verified retry fallback remains available if the API cannot be reached.

### Monitoring 6.9.2

- Monitoring now resolves the same immutable GitHub commit for its release metadata and script download, avoiding mixed monitoring-version responses during an update.

## 7.1.15 - 2026-08-21

### Corrected

- Corrected GitHub release SHA-256 values to hash the exact `LF` files distributed by GitHub rather than local `CRLF` working copies. This resolves false integrity failures for the IT Tools script and companion files.
- IT Tools now retries each manifest-listed file download with a fresh cache-busting request until its verified hash matches, so a temporary GitHub/CDN mismatch cannot block a multi-version update.

### Monitoring 6.9.1

- Monitoring release downloads now use a fresh cache-busting URL on every retry and require a matching SHA-256 before installation, supporting safe upgrades from older monitor releases.

## 7.1.14 - 2026-08-21

### Changed

- Updated the main menu title to display the installed IT Tools version and release date, and reordered Local server and file tools so recent-file review is option 7 and Data Collector event tracing is option 8.

## 7.1.13 - 2026-08-21

### Corrected

- Simplified SSL Checker to one domain/subdomain or HTTPS URL prompt. The supplied hostname now drives DNS, TCP, and SNI validation; redirect and mixed-content checks always run automatically. A plain hostname uses port 443, while an HTTPS URL may retain an explicitly specified port.

## 7.1.12 - 2026-08-21

### Corrected

- Defined independent update channels for IT Tools and Monitoring. `version.txt` now applies only to IT Tools, while `monitor-version.txt` and the manifest `monitoring` definition identify the monitor release.
- Monitoring runs now require the monitor version, manifest definition, script filename, release date, and SHA-256 values to agree before code is downloaded or installed. Inconsistent GitHub/CDN responses are retried every five seconds for up to one minute and recorded in the monitor run log.

### Monitoring 6.9.0

- Added an explicit Monitoring release definition and independent version check so scheduled monitor executions can reliably detect and install a newer release while preserving site-specific configuration, logs, filename, and Scheduled Tasks.

## 7.1.11 - 2026-08-21

### Corrected

- Corrected automatic updates during GitHub/CDN propagation. When `version.txt` and `update-manifest.json` temporarily come from different releases, IT Tools now shows five-second retry progress for up to one minute instead of immediately continuing with the outdated menu.
- Added no-cache request headers to the update check and retained a finite retry limit with full daily error logging if the release never becomes consistent.

## 7.1.10 - 2026-08-21

### Corrected

- Corrected the automatic IT Tools update flow so it verifies the copied main-script hash and embedded version, keeps the update summary visible until a key press, and reloads the verified release in the same PowerShell window. The older script session can no longer proceed to its stale main menu after an update.
- The update summary now shows the previous and installed versions, release date, and number of verified files. Its feature overview is read from the installed release rather than the in-memory older script.

## 7.1.9 - 2026-08-21

### Added

- Added **SSL Checker** to Local server and file tools. It performs DNS, TCP, TLS/SNI, certificate identity and validity, Windows chain trust and CRL/OCSP, TLS protocol, HTTPS redirect, and static mixed-content checks without requiring a module, OpenSSL, or administrator rights.
- Reorganized Local server and file tools into health/connectivity, storage/SQL backups, and file/application-log groups.

### Safety

- Added finite 15-second network timeouts to the SSL diagnostic so unreachable hosts cannot leave the interactive session waiting indefinitely.

## 7.1.8 - 2026-08-20

### Corrected

- Corrected monitoring JSON reads under Windows PowerShell 5.1 to use UTF-8 explicitly, preserving accented friendly site names such as `Salé` in email subjects and configuration updates.
- Added safe repair for existing UTF-8/Windows-1252 mojibake such as `SalÃ©` and double-encoded variants when loading user-facing monitoring names.
- Changed all monitor email delivery paths to display `D4A Monitoring` as the sender name while preserving the configured sender address.

### Monitoring 6.8.0

- Added Unicode-safe configuration loading and sender-name normalization for Node.js/Nodemailer and PowerShell SMTP delivery.

## 7.1.7 - 2026-08-19

### Corrected

- Replaced the immediate **Monitoring version update** failure when a related Scheduled Task is running with a fault-tolerant wait loop.
- IT Tools now refreshes related task state every five seconds, displays the running task names, elapsed time, next check, and timeout, then starts the verified update automatically as soon as execution finishes.
- Added a 15-minute timeout with full daily error logging so an abnormally stuck monitoring task cannot leave the interactive session waiting indefinitely.

## 7.1.6 - 2026-08-19

### Corrected

- Corrected **Update monitoring script version** so it downloads and verifies the current GitHub release before comparing versions. An outdated companion file beside IT Tools is refreshed automatically instead of being mistaken for the latest release.
- Added cache-busting release requests so GitHub/CDN cache state cannot leave IT Tools or the installed monitor comparing against an older manifest or script.
- Strengthened scheduled monitor self-updates with a cross-process update lock, configuration compatibility validation, installed-version metadata updates, and restoration of both the script and JSON configuration after an installation failure.

### Monitoring 6.7.1

- Scheduled and stand-alone runs now install a newer verified monitor release directly into the currently executed script path while preserving filenames such as `D4A-ScheduledMonitor-v5.ps1`, `D4A-ScheduledMonitor-v6.ps1`, or versioned variants.
- Concurrent recurring and daily Scheduled Tasks cannot race to install the same release; one process updates while the other continues its health check.

## 7.1.5 - 2026-08-19

### Changed

- Reduced non-actionable monitoring email: relevant Windows event warnings and errors remain in `error_log` and daily/test reports, while independent Windows-service checks determine whether a service outage needs an immediate alert.
- Removed disk-space warning notifications. Disk space now alerts only at 5 GB free or less, or 95 percent used or more.
- Added one-time recovery emails for previously notified issues after the same check explicitly returns healthy; missing or failed checks cannot create a false recovery.
- Updated normal alert subjects to identify the affected component and notification level, including `API Alert` and `Disk Space Critical`; more than one distinct issue uses `Multiple Alerts detected`.

### Monitoring 6.7.0

- Added backward-compatible notification history to the monitor state file so successful alert delivery and later recovery can be correlated without changing site configuration.
- Added component-aware alert and recovery subjects and documented the notification policy in generated `monitor-logs\README.txt` files.

## 7.1.4 - 2026-08-18

### Added

- Added monitoring creation and configuration-update results to the shared `C:\Users\edit_log.txt` action history using the current Windows identity, timestamp, selected non-sensitive values, and success or failure status.
- Monitoring creation entries identify the site hostnames, recurring schedule frequency, recurring-task status, and daily-monitoring status.
- Monitoring update entries identify only newly added site hostnames and notification email addresses; persistent site additions from **Execute Monitoring Commands** are also recorded.

### Changed

- Generalized **Logs > Last Actions done by this script** so its ten-line view describes both database interventions and monitoring changes.

## 7.1.3 - 2026-08-18

### Corrected

- Corrected the PowerShell 5.1 nodemailer installation job so informational `npm notice` output on stderr does not become a false failure when npm returns exit code `0`.
- npm installation success and failure are now determined from the native exit code; real failures retain a concise portion of npm output in the full daily error log.
- Extended safe `RESUME` detection to a deployment where nodemailer completed before the false job failure but Scheduled Tasks were not yet created.

## 7.1.2 - 2026-08-18

### Corrected

- Corrected Add New Site Monitoring so Node.js and npm are resolved from the current command path, standard Windows installation folders, environment variables, and registry installation data.
- Added a guided, progress-visible installation or repair of the official `OpenJS.NodeJS.LTS` package through Windows Package Manager when Node.js/npm are genuinely absent.
- Moved Node.js/npm and nodemailer validation before creation of new monitoring files, preventing the missing-npm error from leaving another partial deployment.
- Added safe `RESUME` handling for an incomplete deployment left by the previous failure, preserving its monitor and JSON settings while backing up and recording absolute Node.js/nodemailer paths.

## 7.1.1 - 2026-08-18

### Added

- Added a mandatory operator-name prompt before persistent database changes and a centralized intervention audit at `C:\Users\edit_log.txt` with timestamp, operator, action, selected non-sensitive variables, and success or failure result.
- Added a fourth main menu, **Logs**, with a **Last Actions done by this script** view for the ten newest database intervention entries.
- Added autonomous monitoring updates on every execution, with manifest and SHA-256 verification, release metadata validation, PowerShell syntax validation, and safe continuation when an update cannot be applied.

### Monitoring 6.6.0

- The monitor now checks its own GitHub release independently of IT Tools and safely installs newer verified monitor code.
- Before replacement, the monitor backs up its installed script, external JSON configuration, and related Scheduled Task definitions while preserving the deployed filename and all site-specific behavior.
- Added `-SkipAutomaticUpdate` for a temporary troubleshooting run without a network update check.

## 7.1.0 - 2026-08-18

### Corrected

- Corrected Add New Site Monitoring so each site can receive a friendly name without attempting to overwrite PowerShell's read-only `$Host` automatic variable.

## 7.0.9 - 2026-08-12

### Added

- Introduced a three-layer documentation model:
  - project case study for recruiters, managers, and non-technical readers;
  - technical architecture and engineering design reference;
  - Level 1/Level 2 operator guide with workflows, expected results, troubleshooting, and escalation boundaries.
- Reworked the root README into a concise repository landing page.
- Documented the project's evolution from recurring manual tasks to a centralized team-enablement toolkit.

### Corrected

- Corrected the main script header to state that the toolkit contains three tool groups.
- Synchronized the monitoring script's runtime version with its machine-readable header.

### Monitoring 6.5.1

- Corrected runtime version reporting so configuration, validation, and logs identify the installed monitor accurately.

## 7.0.8 - 2026-08-12

### Added

- Added one friendly display name per monitored frontend site.
- Added `SiteDisplayNames` to external monitor configuration while preserving compatibility with older installations.
- Updated configuration display and settings management to show site-to-name associations.

### Monitoring 6.5.0

- Monitoring results and email subjects can identify multiple configured sites by their individual friendly names.

## 7.0.5 - 2026-08-12

### Changed

- Separated **Add New Site Monitoring** from **Update Existing Monitoring Settings**.
- Added independent paths for updating site settings, monitor code, and Scheduled Tasks.
- Preserved production configuration, logs, ignore rules, filenames, task triggers, frequency, and task identity during monitor updates.

## 7.0.3 - 2026-08-12

### Corrected

- Reduced false endpoint alerts: frontend and API response time is logged above 4,500 ms but only unreachability can trigger email.
- Required two consecutive executions at 90 percent or more before CPU or memory email alerts.
- Excluded known harmless NSSM output-rotation and ended-pipe events.
- Added retry and persistence logic for Data Collector SQL health checks while its Windows service is running.
- Added LastHealthy warning and critical evaluation for Data Collector evidence.
- Required a sustained Nginx error rate above 20 errors per minute for two consecutive minutes before alerting.

### Monitoring 6.4.0

- Added stateful alert evaluation, recovery handling, and lower-noise operational notifications.
- Added ignore-rule rotation on the 3rd, 13th, and 23rd of each month while retaining active rules and only three archives.

## 7.0.2 - 2026-08-11

### Changed

- Restricted companion-file downloads to the moment a user selects the feature that requires the missing file.
- Prevented the automatic updater from downloading unused companion scripts or SQL files.

## 7.0.1 - 2026-08-11

### Added

- Added verified on-demand download support for official companion PowerShell and SQL files.
- Required companion files to match SHA-256 values in the release manifest before being saved locally.
- Added user-facing download progress and safe handling for non-writable script folders.

## 7.0.0 - 2026-08-11

### Added

- Established GitHub `main` as the canonical distribution source.
- Added automatic startup version checks using `version.txt`.
- Added `update-manifest.json` as the release allowlist and integrity source.
- Added HTTPS staging downloads, SHA-256 validation, PowerShell syntax validation, safe replacement, and automatic relaunch.
- Preserved the installed version when any update validation fails.

### Changed

- Introduced semantic release versioning for IT Tools.
- Kept site-specific monitoring configuration, credentials, logs, state, and ignore rules outside release payloads.

## Monitoring 6.3.0 and earlier toolkit evolution

Before the public `7.0.x` release workflow, the project evolved through repeated operational requirements and production corrections.

### Central toolkit and user experience

- Consolidated stand-alone scripts into numbered **Database Tools**, **Local server and file tools**, and **Site Monitoring** menus.
- Standardized `q` navigation, readable results, press-any-key return behavior, and persistent timestamped progress for long operations.
- Added clipboard-compatible hidden password entry.
- Added daily full error logs with operation context, exception details, and stack information.
- Added finite timeouts for deep scans and expensive WMI/CIM or SQL operations.

### Database translation and import capabilities

- Added language-file export for all content or only missing translations.
- Added translated CSV staging, preview, update, and insert workflows.
- Added case-insensitive column detection, Unicode-safe text, apostrophe handling, blank-translation skipping, invalid RootId reporting, and duplicate RootId consolidation.
- Corrected SQL connection failures caused by wrapped PowerShell objects being passed to connection-string builders.
- Corrected duplicate-key migration failures caused by duplicate RootIds in source data.
- Added identity-column detection for environments where `TranslationId` is database-generated.
- Added generic CSV/XLSX staging imports and controlled table-to-table migrations.

### Database safety and diagnostics

- Standardized timestamped table backups using `TableNameyyyyMMddHHmmss`.
- Added transactions, previews, explicit confirmation words, post-change validation, and blank-value protection.
- Added a global rollback menu that discovers and restores backups created by toolkit features while first backing up current state.
- Added database text, column-name, and stored-procedure searches.
- Added table-size, SQL error-log, pending-query, heavy-query, cached-resource, and SQL CPU diagnostics.
- Added activity copying between machines with duplicate avoidance.
- Added Line Detailed View configuration and Luleburgas system-settings and role-permission workflows.

### Server and file operations

- Added system health reports, recent-file discovery, recursive text search, TCP port tests, and SQL backup-folder permission management.
- Added Data Collector log tracing by date, time range, required text, and exclusions.
- Corrected active-log access by opening files with read/write sharing.
- Integrated the stand-alone visual disk analyzer while keeping it independently executable.

### Site monitoring

- Added scheduled monitoring for frontend sites, derived API endpoints, TLS certificates, D4A services, Mosquitto/MQTT, API listeners, CPU, memory, disks, Nginx, Windows events, and Watchdog evidence.
- Added silent Scheduled Tasks running as `SYSTEM` when no user is logged in.
- Moved site-specific settings to `monitor-logs\D4A-ScheduledMonitor.config.json`.
- Added test, normal, daily-summary, validation, temporary-site, no-email, and cooldown management commands.
- Added daily run/error logs, five-day retention, monitoring state, recovery detection, and issue cooldowns.
- Added monitor version updates that back up code, configuration, and Scheduled Task definitions before replacement.
