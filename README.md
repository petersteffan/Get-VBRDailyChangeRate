# Get-VBRDailyChangeRate

PowerShell script for **Veeam Backup & Replication (VBR)** that calculates the **daily change rate** and related sizing values of an existing backup environment straight from the VBR server.

The results are the input values you need for the **Veeam Sizer** / Veeam calculator when planning a new repository, a hardware refresh, a migration to object storage or a second copy. You no longer have to collect them manually from job statistics.

The script creates:

- an **HTML report** that you can hand over to a customer or colleague,
- **CSV files** for Excel with readable headers, units and numbers in the local format,
- a **console summary**.

> [!IMPORTANT]
> **Community project – not created, endorsed or supported by Veeam Software.**
> There is **no guarantee** that the values calculated by this script are correct or complete. Always check the results for plausibility before using them for a sizing, an offer or any other decision. See the [Disclaimer](#disclaimer).

---

## Table of contents

1. [What the script measures](#what-the-script-measures)
2. [Supported workloads](#supported-workloads)
3. [Requirements](#requirements)
4. [Installation](#installation)
5. [Usage](#usage)
6. [Parameters](#parameters)
7. [Output](#output)
   - [HTML report](#html-report)
   - [CSV files](#csv-files)
   - [Console output](#console-output)
8. [How the values are calculated](#how-the-values-are-calculated)
   - [VM backup jobs](#vm-backup-jobs)
   - [Agent backups](#agent-backups)
   - [NAS / file shares](#nas--file-shares)
   - [Application plug-ins](#application-plug-ins)
   - [Backup copies](#backup-copies)
   - [Run classification](#run-classification)
   - [Normalisation to 24 hours](#normalisation-to-24-hours)
   - [Totals and weighting](#totals-and-weighting)
   - [Repository growth](#repository-growth)
9. [Using the results in the Veeam Sizer](#using-the-results-in-the-veeam-sizer)
10. [Choosing the analysis period](#choosing-the-analysis-period)
11. [Known limitations](#known-limitations)
12. [Troubleshooting](#troubleshooting)
13. [FAQ](#faq)
14. [Disclaimer](#disclaimer)

---

## What the script measures

| Value | Meaning | Use |
|---|---|---|
| **Protected data** | Used size of the protected source data, uncompressed (VMs & agents, plug-in databases, NAS, and the total) | Source size in the Veeam Sizer |
| **Daily change rate all workloads** | Changed data per day of VMs, agents, plug-ins and NAS, relative to all protected data | **Veeam Sizer input** |
| **Daily change rate VMs & agents** | Changed data per day of VMs and agents, relative to their protected data | **Veeam Sizer input** |
| **Daily change rate plug-ins** | Delta / log data per day, relative to the database size | **Veeam Sizer input** |
| **Daily change rate NAS** | Changed / new file data per day, relative to the size of the file shares | **Veeam Sizer input** for unstructured data |
| **Combined change rates** | Any combination of VMs, agents, plug-ins and NAS, selected with checkboxes in the report | **Veeam Sizer input** |
| **Average daily change** | The same in GB / day | Plausibility check |
| **Repository growth** | Data actually written to the repositories per day, **including active fulls**, after compression and deduplication | Check the sizing result against reality. **Not** a Sizer input |

The **change rate** always **excludes full backups**. The Veeam Sizer calculates the space for fulls itself from the retention and the full schedule. If you entered a change rate that already contains fulls, the fulls would be counted twice and the repository would be heavily oversized.

---

## Supported workloads

| Workload | Data source | Included in |
|---|---|---|
| VM backup jobs (VMware vSphere, Microsoft Hyper-V, …) | Task sessions (`Get-VBRBackupSession`, `Get-VBRTaskSession`) | Change rate VMs & agents |
| Veeam Agent – **policies managed by agent** | Restore points in the VBR database (`Get-VBRBackup`) | Change rate VMs & agents |
| Veeam Agent – **jobs managed by the backup server** | Restore points in the VBR database | Change rate VMs & agents |
| NAS / file share backups (unstructured data) | Task sessions (`Get-VBRUnstructuredBackupSession`, fallback `Get-VBRNASBackupSession`) | Own change rate (NAS) |
| Application plug-ins: SAP HANA (Backint), Oracle RMAN, MS SQL, Db2 | Restore points in the VBR database | Own block and own change rate |
| Backup copies (VM, agent, plug-in) | Restore points in the VBR database | Repository information only |

Supported repository types: classic and hardened repositories (XFS / ReFS / NTFS), Scale-out Backup Repositories and **object storage** (S3 compatible, Veeam Data Cloud Vault, …). The values come from the VBR configuration database, not from the backup files themselves, so the repository type does not matter.

Not covered (yet): Veeam Backup for Microsoft 365, Veeam Backup for AWS / Azure / Google Cloud, Kasten, tape, CDP and replication jobs.

---

## Requirements

- **Veeam Backup & Replication v12 or newer** with the PowerShell module `Veeam.Backup.PowerShell`. The script was developed against the v12/v13 object model. Older versions load the `VeeamPSSnapIn` as a fallback, but are not tested.
- **Windows PowerShell 5.1 or PowerShell 7.x.**
- A user with at least the **Veeam Backup Viewer** role. The script only reads data and does not change anything.
- Run it **on the VBR server**, or on a machine with the VBR console installed together with `-Server` (for example against a Veeam Software Appliance).
- The **session history retention** in VBR must cover the analysis period: *Main menu → Options → History → Sessions*.

---

## Installation

1. Copy `Get-VBRDailyChangeRate.ps1` to the VBR server, for example to `C:\Scripts\`.
2. If the file was downloaded from the internet, unblock it:

   ```powershell
   Unblock-File C:\Scripts\Get-VBRDailyChangeRate.ps1
   ```

3. If the execution policy blocks scripts, allow them for the current session only:

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   ```

You do not need to load the Veeam module first; the script imports it itself.

---

## Usage

```powershell
# Default: last 14 days, all jobs, results next to the script
.\Get-VBRDailyChangeRate.ps1

# 35 days (covers a monthly active full), results to C:\Temp
.\Get-VBRDailyChangeRate.ps1 -Days 35 -ExportFolder C:\Temp

# Only jobs that start with "PROD"
.\Get-VBRDailyChangeRate.ps1 -JobName "PROD*"

# Remote, for example from a management server against a Veeam Software Appliance
.\Get-VBRDailyChangeRate.ps1 -Server vbr01.customer.local -Credential (Get-Credential)

# Stricter full-read detection (incremental runs reading >= 30 % are treated as full reads)
.\Get-VBRDailyChangeRate.ps1 -FullReadThreshold 0.3
```

Runtime: in large environments, reading all backup sessions (`Get-VBRBackupSession`) can take several minutes. A progress bar is shown while the task sessions are read.

---

## Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-Days` | int (1–365) | `14` | Analysis period in days. Must not be longer than the session history retention in VBR. For monthly active fulls use at least `35`. |
| `-JobName` | string | `*` | Job name filter with wildcards. Applies to VM, agent, NAS, plug-in and backup copy jobs. |
| `-Server` | string | – | VBR server to connect to. Leave empty when running on the VBR server itself. |
| `-Credential` | PSCredential | – | Credentials for `-Server`. |
| `-FullReadThreshold` | double (0.05–1.0) | `0.5` | An incremental run that reads at least this share of the protected size is treated as a **full read** (CBT reset, new disk, …) and excluded from the change rate. For plug-ins it is also used to tell full data backups apart from delta / log backups. |
| `-MinIntervalHours` | double (0–48) | `1` | Runs that start less than this many hours after the previous run of the same object are ignored (manual re-runs, retries). |
| `-ExportFolder` | string | script folder | Folder for the HTML report and the CSV files. It is created if it does not exist. |
| `-Top` | int | `25` | Number of workloads shown in the console and in the "Top workloads" table of the report. |

---

## Output

All files get a timestamp: `ChangeRate_<name>_<yyyyMMdd_HHmm>`.

### HTML report

`ChangeRate_Report_<timestamp>.html` opens in any browser and contains everything in one file. It has no external dependencies, so it can be sent by e-mail.

**Header:** analysis period, number of jobs and workloads, creation time and VBR server name.

**Tiles – row "Protected data":**

| Tile | Content |
|---|---|
| Protected data total | VMs, agents, plug-in databases and NAS together (highlighted) |
| Protected data VMs & agents | Used size of the VM disks and agent machines, uncompressed |
| Protected data plug-ins | Database size (largest data backup per instance), before Veeam compression |
| Protected data NAS | Size of the protected file shares |

**Tiles – row "Daily change rate (excl. fulls)":**

| Tile | Content |
|---|---|
| Daily change rate all workloads | VMs, agents, plug-ins and NAS together (highlighted, Sizer input) |
| Average daily change | All workloads in GB / day, with the protected data used as basis |

**Tiles – row "Daily change rates separated":**

| Tile | Content |
|---|---|
| VMs & agents | Change rate of VM jobs and agent backups, with GB / day |
| Plug-ins | Delta / log data relative to the database size, with GB / day |
| NAS | Change rate of the file shares, with GB / day |

A tile shows "–" if the workload type does not exist in the environment or has no backups in the period.

**Combined change rates (interactive):**

Tick the workload types you want to combine (VMs, Agents, Plug-ins, NAS). The combined change rate is calculated directly in the browser:

```
Σ daily change (GB) of the selected types ÷ Σ protected data (GB) of the selected types
```

Next to each checkbox you see the protected data and the individual change rate of that type. Below the result, the report shows the combined GB / day, the protected data used as basis and the selected types. Types without data are greyed out. The calculator needs JavaScript in the browser; everything else in the report works without it.

**Sections (top to bottom):**

1. **Summary** – one row per metric with section, value, unit and description (scope and change rate)
2. **Change rate per job (excl. fulls)**
3. **Top workloads by daily change**
4. **NAS / file shares** – one row per share
5. **Application plug-ins** – one row per database instance
6. **Repository information (grey block)** – actual space consumption incl. active fulls, split into incrementals and fulls, plug-ins and backup copies, plus tables per job and per backup copy
7. **Notes on the calculation**

### CSV files

Delimiter and number format follow the regional settings of the server. On a German system that means `;` and decimal comma, so Excel opens the files correctly with a double-click.

| File | Content |
|---|---|
| `ChangeRate_1_Summary_*.csv` | All metrics as rows: Section, Metric, Value, Unit, Description. Contains everything, including NAS, plug-ins and repository growth. |
| `ChangeRate_2_Jobs_*.csv` | Per VM / agent job: type, workloads, used size, daily change (GB and %), daily transferred |
| `ChangeRate_3_RepoGrowth_*.csv` | Per job: days analysed, used size, active fulls, full reads, data written by fulls / incrementals / total, average growth per day, share of fulls |
| `ChangeRate_4_Workloads_*.csv` | Per VM / agent machine: type, job, incremental runs, used size, average / median / maximum daily change (%), average daily change and transferred (GB) |
| `ChangeRate_5_Runs_*.csv` | Every single run or restore point with its classification (raw data for your own analysis) |
| `ChangeRate_6_Plugins_*.csv` | Per plug-in instance: backup files, last backup, database size, full data backups, delta / log data (GB and % per day), all data incl. fulls, written to repository, data reduction |
| `ChangeRate_7_BackupCopies_*.csv` | Per backup copy: type, backup files, data written in the period, average per day |
| `ChangeRate_8_NAS_*.csv` | Per file share: same columns as the workloads file |

Files 6–8 are only created when the corresponding workload type exists.

**Columns of the runs file (`5_Runs`):**

| Column | Meaning |
|---|---|
| Type | `VM`, `Agent` or `NAS` |
| Job / Workload / Start | Job, object and start time of the run |
| Run type | `Incremental`, `Full`, `FullRead`, `NoPrevious`, `ShortInterval` (see [Run classification](#run-classification)) |
| Interval (h) | Hours since the previous run of the same object |
| Used (GB) | Protected size of the object |
| Read (GB) | Changed data (VMs/NAS: read from source, agents: uncompressed restore point size) |
| Transferred (GB) | Data written after compression / deduplication |
| Read of used (%) | Read ÷ Used for this run |
| Daily change (%) / (GB) | Normalised to 24 h (incremental runs only) |
| Daily transferred (GB) | Transferred, normalised to 24 h |

### Console output

- Top workloads by daily change
- Change rate per job
- Repository growth per job
- NAS shares, plug-in instances and backup copies (if present)
- Number of runs per run type
- Summary table
- Path of the report and the CSV files

---

## How the values are calculated

### VM backup jobs

For every finished session of an image-level backup job, the script reads the task session of each VM (only status *Success* and *Warning*). From the task statistics it uses:

| Field | Shown in the VBR console as | Meaning |
|---|---|---|
| `TotalUsedSize` | Processed | Used size of the VM disks (protected data) |
| `ReadSize` | Read | Data read from source. With CBT (vSphere) or RCT (Hyper-V) these are the **changed blocks** |
| `TransferedSize` | Transferred | Data after compression and deduplication |

**Change of one run** = `ReadSize` ÷ `TotalUsedSize`

`ReadSize` is measured at **Veeam block size** (1 MB by default, 512 KB / 4 MB / 8 MB depending on the storage optimisation setting). If only 4 KB of a block change, the whole block is read. That is exactly what the backup has to store, so it is the right basis for sizing. It is usually higher than a change rate measured inside the guest or on the storage array.

### Agent backups

Agent policies managed by the agent only distribute their configuration through VBR; the VBR session contains no data. The script therefore reads the **restore points** (`.vbk` / `.vib`) of every agent backup from the VBR database, including per-machine child backups. This works the same way for policies and for jobs managed by the server.

- **Protected data** = uncompressed data size of the latest full restore point of the machine
- **Change of one run** = uncompressed data size of the incremental restore point ÷ protected data
- **Transferred** = size of the restore point on the repository

### NAS / file shares

The script reads the unstructured data sessions (`Get-VBRUnstructuredBackupSession`, on older versions `Get-VBRNASBackupSession`) and their task sessions. It then uses the same logic as for VMs:

- **Protected data** = size of the share
- **Change of one run** = changed and new file data read ÷ size of the share

The first run of a share (initial full) and runs that read most of the share are excluded. NAS is reported **separately** with its own change rate, because the Veeam Sizer has its own input for unstructured data.

The object model of unstructured sessions differs between VBR versions, so the script looks for several possible property names. If it finds NAS sessions but cannot read their statistics, it prints a warning with the available properties (see [Troubleshooting](#troubleshooting)).

### Application plug-ins

With plug-ins (SAP HANA Backint, Oracle RMAN, MS SQL, Db2), **the database decides** what is backed up (full data backup, delta, logs). There is no CBT and therefore no block-level change rate. The script reads all backup files (`.vab`) of each instance in the analysis period from the VBR database:

| Value | Calculation |
|---|---|
| Database size | Largest data backup of the instance in the period (`DataSize`) |
| Full data backups | Files with at least `FullReadThreshold` (50 %) of the largest backup. Plug-in files are not flagged as full in VBR, so the size is used to recognise them |
| Delta / log data per day | Sum of all other files ÷ days |
| Delta / log rate | Delta / log data per day ÷ database size |
| All data incl. fulls | Everything delivered by the database per day |
| Written to repository | Size on the repository after Veeam compression, per day |

**About "uncompressed":** `DataSize` is the data volume **as the database delivers it to Veeam**, before Veeam compression and deduplication. Whether the database itself compresses data before handing it over (HANA keeps column store data compressed in memory and can compress backups depending on version and settings) cannot be seen from VBR. For the Sizer this is still the correct basis, because Veeam processes exactly this data. Cross-check for SAP HANA: the size of the latest data backup in the HANA backup catalog (`M_BACKUP_CATALOG_FILES`, column `BACKUP_SIZE`) should roughly match the database size in the report.

### Backup copies

Backup copies create no changes of their own. They are only listed in the repository block, with the data written in the analysis period, because they need additional space on the copy target.

### Run classification

Every run (VMs and NAS: task session, agents: restore point) is classified. **Only `Incremental` runs are used for the change rate.** All runs are counted for the repository growth.

| Run type | Condition | Why excluded |
|---|---|---|
| `Full` | Session in full mode (active full, first run of a job) or full restore point | A full reads everything – this is not a change |
| `FullRead` | Incremental run with Read ≥ `FullReadThreshold` × Used | CBT/RCT reset, new or resized disk, VM added to the job, missing agent CBT driver |
| `NoPrevious` | First run of an object in the period | The interval to the previous run is unknown |
| `ShortInterval` | Less than `MinIntervalHours` after the previous run | Manual re-runs would distort the per-day value |
| `Incremental` | everything else | **used** |

Note: a large number of `FullRead` runs often points to CBT problems in the environment. The `5_Runs` file shows exactly which workloads are affected.

### Normalisation to 24 hours

Jobs do not always run once a day. Each incremental run is therefore normalised:

```
Daily change = Change of the run × 24 / hours since the previous successful run of the same object
```

This makes jobs that run every 4 hours, daily or every other day comparable. A failed run in between does not matter, because the next successful run contains all changes since the last successful run.

The normalisation is linear:

- For intervals **longer than 24 h**, the result is a **lower bound**: a block that changes on two days is read only once.
- For intervals **shorter than 24 h**, it is an **upper bound**: a block that changes in two intervals is counted twice.

With daily jobs the value corresponds 1:1 to what the VBR console shows.

### Totals and weighting

1. **Per workload:** average (plus median and maximum) of all normalised incremental runs.
2. **Per job and total:** `Σ average daily change (GB)` ÷ `Σ protected data (GB)`

The total change rate is therefore **weighted by data volume**: a 5 TB VM with 5 % change counts more than ten small VMs with 0.2 %. This is how the Veeam Sizer calculates as well. The **median per workload** is shown in addition, as an indicator of the "typical" workload.

**Workloads in several jobs** (for example two jobs writing to different repositories) are counted **once per job**, because every job keeps its own backup chain and needs its own space.

**Change rate of all workloads and combined change rates:**

```
Σ daily change of the selected types ÷ Σ protected data of the selected types
```

Daily change per type: VMs and agents = average daily change, plug-ins = delta / log data per day, NAS = average daily change of the shares. Protected data per type: used size, database size or share size.

### Repository growth

The grey block at the end of the report shows the **actual space consumption**: everything written to the repositories in the period (`Transferred` or restore point size, **after** compression and deduplication), **including active fulls**, divided by the days analysed. It is split into incrementals and fulls, plus plug-ins and backup copies.

- Synthetic fulls and GFS of **VM jobs** on ReFS/XFS (fast clone) do not appear in the task sessions and are therefore not counted. This matches reality, because they consume almost no additional space.
- For **agents and backup copies**, the size comes from the restore points. Fast-cloned synthetic fulls are counted with their **logical** size, so the real consumption can be lower.

> The repository growth is **not a Sizer input**. Use it to check the sizing result: the daily growth calculated by the Sizer should be in the same range. If it is far lower, the full schedule in the Sizer usually does not match the real one.

There is intentionally **no repository growth in %**. It would put compressed data (written) over uncompressed data (protected) and is not comparable with the change rate.

---

## Using the results in the Veeam Sizer

| Sizer input | Value from the report |
|---|---|
| Source data, everything in one workload | **Protected data total** |
| Daily change rate, everything in one workload | **Daily change rate all workloads** |
| Source data VMs / servers | **Protected data VMs & agents** |
| Daily change rate VMs / servers | **Daily change rate VMs & agents** |
| Databases (plug-ins) | **Protected data plug-ins** and **Daily change rate plug-ins** |
| Unstructured data | **Protected data NAS** and **Daily change rate NAS** |
| Any other combination (for example VMs + plug-ins) | **Combined change rates** – tick the types you need |
| Retention, GFS, full schedule, compression | from the job settings (not part of the report yet) |

Use the **weighted** change rate, not the median.

If workloads are sized separately in the Sizer (for example a dedicated HANA site), use the per-job values from `2_Jobs` or the plug-in values from `6_Plugins`.

---

## Choosing the analysis period

| Situation | Recommended `-Days` |
|---|---|
| Daily jobs, synthetic fulls / forever incremental | 14 |
| Weekly active fulls | 14–21 |
| Monthly active fulls | 35 |
| Month-end peaks (batch, accounting, reporting) | 35–45 |
| Plug-ins with weekly full data backups | at least 14 |

Things to keep in mind:

- The period must not be longer than the **session history retention** in VBR, otherwise VM and NAS runs are silently missing.
- Holidays, maintenance windows or migrations in the period distort the result. If possible, choose a "normal" period.
- If no active full is found in the period, the script prints a warning.

---

## Known limitations

- **Plug-ins:** full data backups are recognised by size, not by a flag. If the database grows or shrinks strongly within the period, the classification can be wrong. Instances without a backup in the period (for example decommissioned databases) are listed with database size 0 and their last backup date.
- **Plug-ins:** the "uncompressed" size is the size delivered by the database, before Veeam compression (see [Application plug-ins](#application-plug-ins)).
- **Agents and backup copies:** fast-cloned synthetic fulls are counted with their logical size in the repository growth.
- **Change rate at Veeam block size:** higher than the change rate inside the guest or on the storage array. For array-based replication sizing, use the storage vendor's tools.
- **Multiple VBR servers:** run the script on each server and combine the CSV files yourself.
- **Not covered:** Veeam Backup for Microsoft 365, cloud-native backups (AWS, Azure, Google Cloud), Kasten, replication, CDP, tape.
- **Annual data growth** and **job settings** (retention, GFS, full schedule) are not part of the report yet.

---

## Troubleshooting

**`The term 'Get-VBR…' is not recognized`**
The Veeam module could not be loaded. Check that the VBR console is installed and import the module manually:

```powershell
Import-Module Veeam.Backup.PowerShell -DisableNameChecking
```

**`No successful VM / NAS task sessions or agent restore points found`**
- `-JobName` does not match any job, or
- the period contains no finished sessions, or
- the session history retention is shorter than `-Days`.

**`No usable incremental runs found`**
All runs in the period are fulls, full reads or first runs. Increase `-Days` or check `-FullReadThreshold`. The `5_Runs` file shows the classification of every run.

**Warning: `Found x NAS session(s), but could not read their statistics`**
The property names of the NAS task sessions in your VBR version differ from the expected ones. The warning is followed by the list of available properties. Please report this list (for example as a GitHub issue) so the script can be adapted.

**Many `FullRead` runs**
Usually CBT/RCT resets (after storage vMotion, snapshot problems, host updates), new or resized disks, or agents without the Veeam CBT driver. Check the affected workloads in `5_Runs`.

**Numbers in Excel look wrong or are shown as dates**
The CSV files use the regional settings of the machine where the script ran. If you open them on a machine with different settings, use *Data → From Text/CSV* in Excel and choose the delimiter and decimal separator manually.

**Remote connection fails**
Check the firewall (TCP 9392 to the VBR server) and that the user has at least the Veeam Backup Viewer role.

---

## FAQ

**Why is the median so much lower than the weighted change rate?**
A few large workloads with a high change rate (databases, file servers, Exchange) push up the weighted rate, while most VMs change very little. For sizing, the weighted value counts, because those large workloads determine the space consumption.

**Why are active fulls not part of the change rate?**
A full reads the whole disk, even if nothing has changed. That is not a change but a new copy. The Sizer calculates the fulls itself from the full schedule. Including them in the change rate would count them twice.

**Why does the repository growth look lower than the change rate, although it contains fulls?**
The repository growth is measured after compression and deduplication, the change rate before. With a data reduction of 2–5×, the written data can be lower than the changed data even with fulls included. That is why the report shows the repository growth only in GB / day and not in %.

**A VM is in two jobs. Is it counted twice?**
Yes, intentionally. Every job keeps its own backup chain and needs its own space.

**Does the script change anything in VBR?**
No. It only reads data and writes files to `-ExportFolder`.

**Does it work with a Veeam Software Appliance (VBR on Linux)?**
Yes, run it from a Windows machine with the VBR console installed and use `-Server`.

---

## Disclaimer

**This is a pure community project.** The script and this documentation were **not created by Veeam Software** and are **not an official Veeam tool**. The project is not affiliated with, endorsed, reviewed or supported by Veeam Software. Do not open Veeam support cases for this script.

- **No guarantee of correctness:** The values are estimates based on the statistics stored in the VBR configuration database and on the assumptions described in this README. There is **no guarantee** that they are correct, complete or suitable for a particular purpose.
- **Check before use:** Always check the results for plausibility (for example against the job statistics in the VBR console) before using them for a sizing, an offer, a purchase or any other decision.
- **No warranty, no liability:** The script is provided "as is", without warranty of any kind, express or implied. The author accepts no liability for damage, wrong sizing or costs resulting from its use.
- **Use at your own risk:** The script only reads data from VBR and does not change the configuration. Nevertheless, test it in a non-production environment first.
- **Changes in VBR:** Future Veeam Backup & Replication versions may change the PowerShell object model. Values can then be missing or wrong without an error message.

Veeam and Veeam Backup & Replication are trademarks of Veeam Software. All other trademarks belong to their respective owners.

Author: Peter Steffan – [petersvirtualworld.de](https://petersvirtualworld.de)
