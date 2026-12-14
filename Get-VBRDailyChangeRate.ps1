#Requires -Version 5.1
<#
.SYNOPSIS
    Calculates the daily change rate of protected workloads from Veeam Backup & Replication job sessions.

.DESCRIPTION
    Covered: VM backup jobs (vSphere, Hyper-V, ... - task sessions), NAS / file share backups (task
    sessions, separate change rate), Veeam Agent policies and agent jobs
    managed by the server (restore points), application plug-ins like SAP HANA / Oracle / MS SQL (separate
    block, restore points) and backup copies (repository information only).

    For every successful incremental run of an image-level backup job (vSphere, Hyper-V, ...) the script
    takes the amount of data read from the source (with CBT/RCT = changed blocks at Veeam block size)
    and puts it in relation to the used size of the workload.

    Each run is normalised to 24 h, based on the time since the previous successful run of the same
    object. Jobs that run every 4 hours, daily or every other day are therefore comparable.

    Excluded from the statistics (but still listed in the runs CSV):
      - Full        : active full / first run of the job (session in full mode)
      - FullRead    : incremental run that read more than -FullReadThreshold of the used size
                      (CBT reset, new disk, VM added to job, ...)
      - NoPrevious  : first run of an object in the analysed window (interval unknown)
      - ShortInterval: run less than -MinIntervalHours after the previous one (manual re-runs)

    Results:
      - Per object : average / median / max daily change in % and GB
      - Per job    : sum of used size and daily change, weighted change rate
      - Total      : the number you need for sizing
    Exports: an HTML report (ChangeRate_Report_*.html) and CSV files for Excel with readable
    headers, units and numbers in the local format (summary, jobs, repo growth, workloads, runs).

.PARAMETER Days
    Number of days of session history to analyse (default 14). Must not exceed the session history
    retention configured in VBR.

.PARAMETER JobName
    Job name filter, wildcards allowed (default '*').

.PARAMETER Server
    Optional VBR server to connect to (e.g. when running from a remote console / against a
    Veeam Software Appliance). Leave empty when running on the VBR server itself.

.PARAMETER Credential
    Optional credential for -Server.

.PARAMETER FullReadThreshold
    Share of the used size (0.05 - 1.0) above which an incremental run is treated as a full read.
    Default 0.5 (= 50 %).

.PARAMETER MinIntervalHours
    Runs closer than this to the previous run are ignored (default 1).

.PARAMETER ExportFolder
    Folder for the HTML report and the CSV files (default: script folder).

.PARAMETER Top
    Number of objects shown in the console (default 25, sorted by GB/day).

.EXAMPLE
    .\Get-VBRDailyChangeRate.ps1

.EXAMPLE
    .\Get-VBRDailyChangeRate.ps1 -Days 30 -JobName "PROD*" -ExportFolder C:\Temp

.EXAMPLE
    .\Get-VBRDailyChangeRate.ps1 -Server vbr01.lab.local -Credential (Get-Credential)

.NOTES
    Tested logic against VBR v12/v13 PowerShell objects (Veeam.Backup.PowerShell module).
    Values are estimates:
      - Normalisation is linear. For intervals > 24 h the result is a lower bound (blocks changed
        several times are read only once), for intervals < 24 h it is an upper bound.
      - Read size is measured at Veeam block size (default 1 MB). That is what matters for backup
        sizing, but it is usually higher than the change rate seen inside the guest.
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 365)]
    [int]$Days = 14,

    [string]$JobName = '*',

    [string]$Server,

    [System.Management.Automation.PSCredential]$Credential,

    [ValidateRange(0.05, 1.0)]
    [double]$FullReadThreshold = 0.5,

    [ValidateRange(0, 48)]
    [double]$MinIntervalHours = 1,

    [string]$ExportFolder = $(if ($PSScriptRoot) { $PSScriptRoot } else { $PWD.Path }),

    [int]$Top = 25
)

$ErrorActionPreference = 'Stop'

#region Helpers
function Get-Median {
    param([double[]]$Values)
    $s = @($Values | Sort-Object)
    $n = $s.Count
    if ($n -eq 0) { return $null }
    if ($n % 2) { return $s[[int][math]::Floor($n / 2)] }
    return ($s[[int]($n / 2) - 1] + $s[[int]($n / 2)]) / 2
}

function Round-Num([object]$Value, [int]$Digits = 2) {
    if ($null -eq $Value) { return $null }
    return [math]::Round([double]$Value, $Digits)
}
function Format-Value([object]$Value) {
    # Numbers in the local format (e.g. 1.234,56 in de-DE), everything else unchanged
    if ($Value -is [double] -or $Value -is [decimal] -or $Value -is [single]) {
        return ([double]$Value).ToString('#,##0.##', [cultureinfo]::CurrentCulture)
    }
    if ($Value -is [int] -or $Value -is [long]) { return ([long]$Value).ToString('#,##0', [cultureinfo]::CurrentCulture) }
    if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd HH:mm') }
    return $Value
}

function Get-BackupFile {
    # Returns all restore point files of a backup (incl. per-machine child backups) with their sizes
    # from the VBR configuration database - independent of the repository type.
    param($Backup)
    $children = @()
    try { $children = @($Backup.FindChildBackups()) } catch { }
    if ($children.Count -eq 0) { $children = @($Backup) }

    foreach ($c in $children) {
        $name = $null
        try { $name = (@($c.GetObjects()) | Select-Object -First 1).Name } catch { }
        if (-not $name) { $name = $c.Name }

        foreach ($st in @($c.GetAllStorages())) {
            if (-not $st.Stats) { continue }
            [pscustomobject]@{
                Job         = $Backup.Name
                Object      = $name
                Time        = $st.CreationTime
                IsFull      = [bool]$st.IsFull
                DataBytes   = [double]$st.Stats.DataSize
                BackupBytes = [double]$st.Stats.BackupSize
            }
        }
    }
}

function Get-FirstValue {
    # Returns the first non-empty property value found on the object or its progress/stats sub-objects.
    # Used for NAS / unstructured sessions, whose object model differs between VBR versions.
    param($Object, [string[]]$Names)
    if ($null -eq $Object) { return $null }
    foreach ($o in @($Object, $Object.Progress, $Object.Info, $Object.Info.Progress, $Object.Stats, $Object.Statistics)) {
        if ($null -eq $o) { continue }
        foreach ($n in $Names) {
            $prop = $o.PSObject.Properties[$n]
            if ($prop -and $null -ne $prop.Value -and "$($prop.Value)" -ne '') { return $prop.Value }
        }
    }
    return $null
}

function New-SummaryRow([string]$Section, [string]$Metric, [object]$Value, [string]$Unit, [string]$Description) {
    [pscustomobject]@{ Section = $Section; Metric = $Metric; Value = $Value; Unit = $Unit; Description = $Description }
}

function ConvertTo-ExportObject {
    # Renames columns (readable headers incl. units) and formats numbers for the local Excel
    param(
        [Parameter(ValueFromPipeline)]$InputObject,
        [System.Collections.Specialized.OrderedDictionary]$Map
    )
    process {
        $o = [ordered]@{}
        foreach ($key in $Map.Keys) {
            $v = $InputObject.$key
            if ($Map[$key] -eq 'Value' -or $v -isnot [string]) { $v = Format-Value $v }
            $o[$Map[$key]] = $v
        }
        [pscustomobject]$o
    }
}

#endregion

#region Veeam PowerShell
if (-not (Get-Command Get-VBRJob -ErrorAction SilentlyContinue)) {
    try {
        Import-Module Veeam.Backup.PowerShell -DisableNameChecking -WarningAction SilentlyContinue
    }
    catch {
        # VBR v10 and older
        Add-PSSnapin VeeamPSSnapIn
    }
}

$connectedByScript = $false
if ($Server) {
    $connectParams = @{ Server = $Server }
    if ($Credential) { $connectParams.Credential = $Credential }
    Connect-VBRServer @connectParams
    $connectedByScript = $true
}
#endregion

try {
    #region Collect VM job sessions (image-level jobs, session based)
    $since = (Get-Date).AddDays(-$Days)
    $raw   = New-Object System.Collections.Generic.List[object]

    $jobs = @(Get-VBRJob -WarningAction SilentlyContinue |
        Where-Object { $_.JobType -eq 'Backup' -and $_.Name -like $JobName })

    if ($jobs.Count -gt 0) {
        $jobIds = @($jobs | ForEach-Object { $_.Id })
        Write-Host "Reading backup sessions of $($jobs.Count) VM job(s) since $($since.ToString('yyyy-MM-dd HH:mm')) ..." -ForegroundColor Cyan

        $sessions = @(Get-VBRBackupSession |
            Where-Object {
                $jobIds -contains $_.JobId -and
                $_.CreationTime -ge $since -and
                "$($_.State)" -eq 'Stopped'
            } | Sort-Object CreationTime)

        $i = 0
        foreach ($s in $sessions) {
            $i++
            Write-Progress -Activity 'Reading task sessions' -Status "$($s.JobName) - $($s.CreationTime)" `
                -PercentComplete ([int](100 * $i / $sessions.Count))

            foreach ($t in @(Get-VBRTaskSession -Session $s)) {
                if (@('Success', 'Warning') -notcontains "$($t.Status)") { continue }

                $p = $t.Progress
                if (-not $p -or [double]$p.TotalUsedSize -le 0) { continue }

                $start = $s.CreationTime
                if ($p.StartTimeLocal -and $p.StartTimeLocal.Year -gt 2000) { $start = $p.StartTimeLocal }

                $raw.Add([pscustomobject]@{
                    Type             = 'VM'
                    Job              = $s.JobName
                    Object           = $t.Name
                    Start            = $start
                    FullSession      = [bool]$s.IsFullMode
                    UsedBytes        = [double]$p.TotalUsedSize
                    ReadBytes        = [double]$p.ReadSize
                    TransferredBytes = [double]$p.TransferedSize
                })
            }
        }
        Write-Progress -Activity 'Reading task sessions' -Completed
    }
    else {
        Write-Warning "No VM backup jobs found matching '$JobName'."
    }
    #endregion

    #region Collect NAS / file share sessions (unstructured data)
    $nasPrefix = if (Get-Command Get-VBRUnstructuredBackupSession -ErrorAction SilentlyContinue) { 'Unstructured' }
                 elseif (Get-Command Get-VBRNASBackupSession -ErrorAction SilentlyContinue) { 'NAS' }
                 else { $null }
    $nasSessionCount = 0
    $nasRawCount     = 0
    $nasSampleTask   = $null

    if ($nasPrefix) {
        Write-Host 'Reading NAS / file share sessions ...' -ForegroundColor Cyan
        $nasSessions = @()
        try {
            $nasSessions = @(& "Get-VBR$($nasPrefix)BackupSession" | Where-Object {
                $t0 = Get-FirstValue $_ 'CreationTime', 'StartTime', 'CreationTimeLocal'
                $jn = Get-FirstValue $_ 'JobName', 'Name'
                $t0 -and ([datetime]$t0) -ge $since -and "$jn" -like $JobName
            })
        }
        catch { Write-Warning "Could not read NAS sessions: $($_.Exception.Message)" }
        $nasSessionCount = $nasSessions.Count

        foreach ($s in $nasSessions) {
            $state = Get-FirstValue $s 'State'
            if ($state -and "$state" -ne 'Stopped') { continue }

            $sJob  = "$(Get-FirstValue $s 'JobName', 'Name')"
            $sTime = [datetime](Get-FirstValue $s 'CreationTime', 'StartTime', 'CreationTimeLocal')
            $sFull = [bool](Get-FirstValue $s 'IsFullMode', 'IsFull')

            $tasks = @()
            try { $tasks = @(& "Get-VBR$($nasPrefix)BackupTaskSession" -Session $s) }
            catch { Write-Verbose "No task sessions for $sJob ($sTime): $($_.Exception.Message)" }
            if ($tasks.Count -gt 0 -and -not $nasSampleTask) { $nasSampleTask = $tasks[0] }

            foreach ($t in $tasks) {
                $status = Get-FirstValue $t 'Status', 'Result'
                if ($status -and @('Success', 'Warning') -notcontains "$status") { continue }

                $used  = [double](Get-FirstValue $t 'TotalUsedSize', 'TotalSize', 'SourceSize', 'ProcessedUsedSize', 'ProcessedSize')
                $read  = Get-FirstValue $t 'ReadSize', 'ReadDataSize', 'ChangedSize', 'ChangedDataSize'
                $trans = Get-FirstValue $t 'TransferedSize', 'TransferredSize', 'TransferredDataSize'
                if ($used -le 0 -or $null -eq $read) { continue }

                $start = Get-FirstValue $t 'StartTimeLocal', 'StartTime', 'CreationTime'
                if (-not $start -or ([datetime]$start).Year -lt 2000) { $start = $sTime }

                $raw.Add([pscustomobject]@{
                    Type             = 'NAS'
                    Job              = $sJob
                    Object           = "$(Get-FirstValue $t 'Name', 'ObjectName', 'Path', 'SourcePath')"
                    Start            = [datetime]$start
                    FullSession      = $sFull
                    UsedBytes        = $used
                    ReadBytes        = [double]$read
                    TransferredBytes = [double]$trans
                })
                $nasRawCount++
            }
        }

        if ($nasSessionCount -gt 0 -and $nasRawCount -eq 0) {
            Write-Warning "Found $nasSessionCount NAS session(s), but could not read their statistics. Please send the following property list to adapt the script:"
            if ($nasSampleTask) {
                $nasSampleTask | Format-List * | Out-String | Write-Host
                if ($nasSampleTask.Progress) { $nasSampleTask.Progress | Format-List * | Out-String | Write-Host }
            }
            else { $nasSessions[0] | Format-List * | Out-String | Write-Host }
        }
    }
    #endregion

    #region Collect agent, plug-in and backup copy restore points (backup file based)
    # Agent policies (managed by agent), agent jobs (managed by server) and application plug-ins have
    # no usable per-object task statistics in VBR. Their restore points are read from the VBR
    # configuration database instead - works for block (XFS/ReFS) and object storage repositories.
    Write-Host 'Reading agent, plug-in and backup copy restore points ...' -ForegroundColor Cyan

    $allBackups    = @(Get-VBRBackup | Where-Object { $_.Name -like $JobName })
    $agentBackups  = @($allBackups | Where-Object { "$($_.JobType)" -match 'EpAgent|Endpoint' -and "$($_.JobType)" -notmatch 'Copy|Sync' })
    $pluginBackups = @($allBackups | Where-Object { "$($_.JobType)" -match 'Plugin|SapHana|Hana|Oracle|Sql|Db2' -and "$($_.JobType)" -notmatch 'Copy|Sync|LogBackup' })
    $copyBackups   = @($allBackups | Where-Object { "$($_.JobType)" -match 'Copy|Sync' })

    # Agents: incremental files (DataSize = changed data, uncompressed) vs. size of the full
    foreach ($b in $agentBackups) {
        $files = @(Get-BackupFile -Backup $b)
        foreach ($g in ($files | Group-Object Object)) {
            $fulls = @($g.Group | Where-Object { $_.IsFull } | Sort-Object Time)
            $used  = if ($fulls.Count -gt 0) { $fulls[-1].DataBytes } else { [double](($g.Group | Measure-Object DataBytes -Maximum).Maximum) }
            if ($used -le 0) { continue }

            foreach ($f in ($g.Group | Where-Object { $_.Time -ge $since })) {
                $raw.Add([pscustomobject]@{
                    Type             = 'Agent'
                    Job              = $b.Name
                    Object           = $g.Name
                    Start            = $f.Time
                    FullSession      = $f.IsFull
                    UsedBytes        = $used
                    ReadBytes        = $f.DataBytes
                    TransferredBytes = $f.BackupBytes
                })
            }
        }
    }

    if ($raw.Count -eq 0) { throw 'No successful VM / NAS task sessions or agent restore points found.' }

    $now = Get-Date

    # Application plug-ins (SAP HANA, Oracle RMAN, MS SQL, Db2): reported separately, the database
    # itself decides what is backed up (full / delta / log), so there is no CBT-based change rate.
    $plugins = @(foreach ($b in $pluginBackups) {
        $files = @(Get-BackupFile -Backup $b)
        foreach ($g in ($files | Group-Object Object)) {
            $all = @($g.Group | Sort-Object Time)
            $win = @($all | Where-Object { $_.Time -ge $since })

            $largest = if ($win.Count -gt 0) { [double](($win | Measure-Object DataBytes -Maximum).Maximum) } else { 0 }
            $fullF   = @($win | Where-Object { $_.IsFull -or ($largest -gt 0 -and $_.DataBytes -ge $FullReadThreshold * $largest) })
            $otherF  = @($win | Where-Object { $fullF -notcontains $_ })

            $span = $Days
            if ($win.Count -gt 0 -and $win[0].Time -gt $since.AddDays(2)) { $span = ($now - $win[0].Time).TotalDays }
            if ($span -lt 1) { $span = 1 }

            $dataAll  = [double](($win    | Measure-Object DataBytes   -Sum).Sum)
            $dataOth  = [double](($otherF | Measure-Object DataBytes   -Sum).Sum)
            $written  = [double](($win    | Measure-Object BackupBytes -Sum).Sum)
            $dbGB     = $largest / 1GB

            [pscustomobject]@{
                Job                = $b.Name
                Instance           = $g.Name
                PluginType         = "$($b.JobType)"
                FilesInPeriod      = $win.Count
                LastBackup         = if ($all.Count -gt 0) { $all[-1].Time } else { $null }
                DatabaseSizeGB     = Round-Num $dbGB
                FullDataBackups    = $fullF.Count
                DailyDeltaLogGB    = Round-Num ($dataOth / 1GB / $span)
                DailyDeltaLogPct   = if ($dbGB -gt 0) { Round-Num ($dataOth / 1GB / $span / $dbGB * 100) 2 } else { $null }
                DailyDataGB        = Round-Num ($dataAll / 1GB / $span)
                DailyWrittenGB     = Round-Num ($written / 1GB / $span)
                DataReduction      = if ($written -gt 0) { "{0:N1}x" -f ($dataAll / $written) } else { $null }
            }
        }
    })

    # Backup copies: no own changes, but additional space on the target repository
    $copies = @(foreach ($b in $copyBackups) {
        $win     = @(Get-BackupFile -Backup $b | Where-Object { $_.Time -ge $since })
        $written = [double](($win | Measure-Object BackupBytes -Sum).Sum)
        [pscustomobject]@{
            Job               = $b.Name
            CopyType          = "$($b.JobType)"
            FilesInPeriod     = $win.Count
            WrittenGB         = Round-Num ($written / 1GB)
            AvgDailyWrittenGB = Round-Num ($written / 1GB / $Days)
        }
    })
    #endregion

    #region Per-run analysis
    $runs = foreach ($grp in ($raw | Group-Object Job, Object)) {
        $prev = $null
        foreach ($r in ($grp.Group | Sort-Object Start)) {
            $ratio    = $r.ReadBytes / $r.UsedBytes
            $interval = if ($prev) { ($r.Start - $prev.Start).TotalHours } else { $null }

            $type =
                if ($r.FullSession)                     { 'Full' }
                elseif ($ratio -ge $FullReadThreshold)  { 'FullRead' }
                elseif ($null -eq $interval)            { 'NoPrevious' }
                elseif ($interval -lt $MinIntervalHours){ 'ShortInterval' }
                else                                    { 'Incremental' }

            $factor = if ($type -eq 'Incremental') { 24 / $interval } else { $null }

            [pscustomobject]@{
                Type               = $r.Type
                Job                = $r.Job
                Object             = $r.Object
                Start              = $r.Start
                RunType            = $type
                IntervalHours      = Round-Num $interval 1
                UsedGB             = Round-Num ($r.UsedBytes / 1GB)
                ReadGB             = Round-Num ($r.ReadBytes / 1GB) 3
                TransferredGB      = Round-Num ($r.TransferredBytes / 1GB) 3
                ReadPctOfUsed      = Round-Num ($ratio * 100) 3
                DailyChangePct     = if ($factor) { Round-Num ($ratio * 100 * $factor) 3 } else { $null }
                DailyChangeGB      = if ($factor) { Round-Num ($r.ReadBytes / 1GB * $factor) 3 } else { $null }
                DailyTransferredGB = if ($factor) { Round-Num ($r.TransferredBytes / 1GB * $factor) 3 } else { $null }
            }
            $prev = $r
        }
    }
    $runs = @($runs)
    $inc  = @($runs | Where-Object { $_.RunType -eq 'Incremental' })

    if ($inc.Count -eq 0) {
        throw 'No usable incremental runs found. Increase -Days or check -FullReadThreshold.'
    }
    #endregion

    #region Per-object summary
    $objects = @(foreach ($g in ($inc | Group-Object Job, Object)) {
        $grpRuns = @($g.Group | Sort-Object Start)
        $pct     = @($grpRuns | ForEach-Object { [double]$_.DailyChangePct })
        $gb      = @($grpRuns | ForEach-Object { [double]$_.DailyChangeGB })
        $tr      = @($grpRuns | ForEach-Object { [double]$_.DailyTransferredGB })

        [pscustomobject]@{
            Type                  = $grpRuns[0].Type
            Job                   = $grpRuns[0].Job
            Object                = $grpRuns[0].Object
            IncRuns               = $grpRuns.Count
            UsedGB                = $grpRuns[-1].UsedGB
            AvgDailyChangePct     = Round-Num (($pct | Measure-Object -Average).Average) 2
            MedianDailyChangePct  = Round-Num (Get-Median $pct) 2
            MaxDailyChangePct     = Round-Num (($pct | Measure-Object -Maximum).Maximum) 2
            AvgDailyChangeGB      = Round-Num (($gb | Measure-Object -Average).Average) 2
            AvgDailyTransferredGB = Round-Num (($tr | Measure-Object -Average).Average) 2
        }
    })
    #endregion

    #region Per-job and total summary
    $jobSummary = @(foreach ($g in ($objects | Group-Object Job)) {
        $used  = ($g.Group | Measure-Object UsedGB -Sum).Sum
        $chg   = ($g.Group | Measure-Object AvgDailyChangeGB -Sum).Sum
        $trans = ($g.Group | Measure-Object AvgDailyTransferredGB -Sum).Sum
        [pscustomobject]@{
            Type               = $g.Group[0].Type
            Job                = $g.Name
            Objects            = $g.Count
            UsedGB             = Round-Num $used
            DailyChangeGB      = Round-Num $chg
            DailyChangePct     = if ($used -gt 0) { Round-Num ($chg / $used * 100) 2 } else { $null }
            DailyTransferredGB = Round-Num $trans
        }
    })

    # Repository growth: everything that was actually written in the period, INCLUDING active fulls.
    # Synthetic fulls / GFS on ReFS/XFS (fast clone) do not show up here, because they create
    # no transferred data in the task sessions - which matches the real space consumption.
    $storage = @(foreach ($g in ($runs | Group-Object Job)) {
        $firstRun = ($g.Group | Sort-Object Start | Select-Object -First 1).Start
        # New jobs (first run clearly after the window start): use the real span
        $spanDays = if ($firstRun -gt $since.AddDays(2)) { ($now - $firstRun).TotalDays } else { $Days }
        if ($spanDays -lt 1) { $spanDays = 1 }

        $fullRuns = @($g.Group | Where-Object { $_.RunType -in 'Full', 'FullRead' })
        $fullGB   = ($fullRuns | Measure-Object TransferredGB -Sum).Sum
        $allGB    = ($g.Group  | Measure-Object TransferredGB -Sum).Sum
        if ($null -eq $fullGB) { $fullGB = 0 }
        $jobUsed  = ($jobSummary | Where-Object { $_.Job -eq $g.Name } | Select-Object -First 1).UsedGB
        $dailyGB  = $allGB / $spanDays

        [pscustomobject]@{
            Type                = $g.Group[0].Type
            Job                 = $g.Name
            DaysAnalysed        = Round-Num $spanDays 1
            UsedGB              = $jobUsed
            ActiveFullRuns      = @($fullRuns | Where-Object { $_.RunType -eq 'Full' }).Count
            FullReadRuns        = @($fullRuns | Where-Object { $_.RunType -eq 'FullRead' }).Count
            FullRuns            = $fullRuns.Count
            FullWrittenGB       = Round-Num $fullGB
            IncrementalWrittenGB= Round-Num ($allGB - $fullGB)
            TotalWrittenGB      = Round-Num $allGB
            AvgDailyWrittenGB   = Round-Num $dailyGB
            FullSharePct        = if ($allGB -gt 0) { Round-Num ($fullGB / $allGB * 100) 1 } else { $null }
        }
    })

    # NAS / file shares are reported separately (own change rate for the Veeam Sizer)
    $nasObjects = @($objects    | Where-Object { $_.Type -eq 'NAS' })
    $nasJobs    = @($jobSummary | Where-Object { $_.Type -eq 'NAS' })
    $objects    = @($objects    | Where-Object { $_.Type -ne 'NAS' })
    $jobSummary = @($jobSummary | Where-Object { $_.Type -ne 'NAS' })

    $nasUsedGB = [double](($nasObjects | Measure-Object UsedGB -Sum).Sum)
    $nasChgGB  = [double](($nasObjects | Measure-Object AvgDailyChangeGB -Sum).Sum)
    $nasPct    = if ($nasUsedGB -gt 0) { Round-Num ($nasChgGB / $nasUsedGB * 100) 2 } else { $null }

    $totUsed  = ($objects | Measure-Object UsedGB -Sum).Sum
    $totChg   = ($objects | Measure-Object AvgDailyChangeGB -Sum).Sum
    $totTrans = ($objects | Measure-Object AvgDailyTransferredGB -Sum).Sum

    $total = [pscustomobject]@{
        Period                   = "$($since.ToString('yyyy-MM-dd')) - $((Get-Date).ToString('yyyy-MM-dd'))"
        Jobs                     = $jobSummary.Count
        Objects                  = $objects.Count
        UsedTB                   = Round-Num ($totUsed / 1024) 3
        DailyChangeGB            = Round-Num $totChg
        DailyChangePct           = if ($totUsed -gt 0) { Round-Num ($totChg / $totUsed * 100) 2 } else { $null }
        MedianObjectChangePct    = Round-Num (Get-Median @($objects | ForEach-Object { [double]$_.AvgDailyChangePct })) 2
        DailyTransferredGB       = Round-Num $totTrans
        DataReductionOnTransfer  = if ($totTrans -gt 0) { "{0:N1}x" -f ($totChg / $totTrans) } else { $null }
        ActiveFullRuns           = ($storage | Measure-Object FullRuns -Sum).Sum
        RepoWrittenGB_InclFulls  = Round-Num ($storage | Measure-Object TotalWrittenGB -Sum).Sum
        RepoAvgDailyGB_InclFulls = Round-Num ($storage | Measure-Object AvgDailyWrittenGB -Sum).Sum
    }
    #endregion

    #region Summary (one row per metric: section / metric / value / unit / description)
    $totFullGB   = [double](($storage | Measure-Object FullWrittenGB -Sum).Sum)
    $totWritten  = [double](($storage | Measure-Object TotalWrittenGB -Sum).Sum)
    $totRepoDay  = [double](($storage | Measure-Object AvgDailyWrittenGB -Sum).Sum)
    $totFullRuns = [int](($storage | Measure-Object FullRuns -Sum).Sum)
    $totActFull  = [int](($storage | Measure-Object ActiveFullRuns -Sum).Sum)
    $totFullRead = [int](($storage | Measure-Object FullReadRuns -Sum).Sum)
    $totIncDay   = [double](($storage | ForEach-Object { $_.IncrementalWrittenGB / $_.DaysAnalysed } | Measure-Object -Sum).Sum)
    $totFullDay  = $totRepoDay - $totIncDay
    $vmObj      = @($objects | Where-Object { $_.Type -eq 'VM' })
    $agObj      = @($objects | Where-Object { $_.Type -eq 'Agent' })
    $rateOf     = { param($o) $u = [double](($o | Measure-Object UsedGB -Sum).Sum); if ($u -gt 0) { Round-Num ([double](($o | Measure-Object AvgDailyChangeGB -Sum).Sum) / $u * 100) 2 } else { $null } }
    $plDbGB     = [double](($plugins | Measure-Object DatabaseSizeGB -Sum).Sum)
    $plDeltaGB  = [double](($plugins | Measure-Object DailyDeltaLogGB -Sum).Sum)
    $plWritten  = [double](($plugins | Measure-Object DailyWrittenGB -Sum).Sum)
    $cpWritten  = [double](($copies  | Measure-Object AvgDailyWrittenGB -Sum).Sum)

    # Daily change rate incl. plug-ins: VM/agent change + plug-in delta/log data, relative to
    # protected VM/agent data + plug-in database size
    $inclUsedGB = [double]$totUsed + $plDbGB
    $inclChgGB  = [double]$totChg + $plDeltaGB
    $inclPct    = if ($inclUsedGB -gt 0) { Round-Num ($inclChgGB / $inclUsedGB * 100) 2 } else { $null }
    $allUsedGB  = $inclUsedGB + $nasUsedGB
    $allChgGB   = $inclChgGB + $nasChgGB
    $plPct      = if ($plDbGB -gt 0) { Round-Num ($plDeltaGB / $plDbGB * 100) 2 } else { $null }

    # Data for the "combined change rates" calculator in the HTML report (GB, GB/day)
    $comboData = @(
        [ordered]@{ name = 'VMs';      used = [math]::Round([double](($vmObj | Measure-Object UsedGB -Sum).Sum), 3); change = [math]::Round([double](($vmObj | Measure-Object AvgDailyChangeGB -Sum).Sum), 3) }
        [ordered]@{ name = 'Agents';   used = [math]::Round([double](($agObj | Measure-Object UsedGB -Sum).Sum), 3); change = [math]::Round([double](($agObj | Measure-Object AvgDailyChangeGB -Sum).Sum), 3) }
        [ordered]@{ name = 'Plug-ins'; used = [math]::Round($plDbGB, 3);    change = [math]::Round($plDeltaGB, 3) }
        [ordered]@{ name = 'NAS';      used = [math]::Round($nasUsedGB, 3); change = [math]::Round($nasChgGB, 3) }
    )
    $allPct     = if ($allUsedGB -gt 0) { Round-Num (($inclChgGB + $nasChgGB) / $allUsedGB * 100) 2 } else { $null }
    $totFullPct  = if ($totWritten -gt 0) { Round-Num ($totFullGB / $totWritten * 100) 1 } else { 0 }

    $summary = @(
        New-SummaryRow 'Scope' 'Analysed period'            $total.Period '' 'Session history used for this report'
        New-SummaryRow 'Scope' 'Days analysed'              $Days 'days' ''
        New-SummaryRow 'Scope' 'Backup jobs'                $total.Jobs '' 'Image-level backup jobs with usable incremental runs'
        New-SummaryRow 'Scope' 'Protected workloads'        $total.Objects '' 'VMs and agent machines with at least one usable incremental run'
        New-SummaryRow 'Scope' '  thereof VMs / agents'     "$($vmObj.Count) / $($agObj.Count)" '' 'Application plug-ins are reported separately'
        New-SummaryRow 'Scope' 'Protected data total'       (Round-Num ($allUsedGB / 1024) 3) 'TB' 'VMs, agents, plug-in databases and NAS'
        New-SummaryRow 'Scope' 'Protected data VMs & agents' $total.UsedTB 'TB' 'Uncompressed used size of the source disks (latest run), counted per job / backup chain'

        New-SummaryRow 'Change rate (excl. fulls)' 'Daily change rate all workloads' $allPct '% / day' 'VEEAM SIZER INPUT: VMs, agents, plug-ins and NAS together, relative to all protected data'
        New-SummaryRow 'Change rate (excl. fulls)' 'Average daily change all workloads' (Round-Num $allChgGB) 'GB / day' "Basis: $(Format-Value (Round-Num ($allUsedGB / 1024) 3)) TB protected data"
        New-SummaryRow 'Change rate (excl. fulls)' 'Daily change rate VMs & agents' $total.DailyChangePct '% / day' 'VEEAM SIZER INPUT: changed data read from source (CBT/RCT, Veeam block size) / restore points'
        New-SummaryRow 'Change rate (excl. fulls)' '  thereof VMs'                   (& $rateOf $vmObj) '% / day' 'VM backup jobs (task sessions)'
        New-SummaryRow 'Change rate (excl. fulls)' '  thereof agents'                (& $rateOf $agObj) '% / day' 'Agent policies and jobs (restore points)'
        New-SummaryRow 'Change rate (excl. fulls)' 'Average daily change VMs & agents' $total.DailyChangeGB 'GB / day' ''
        New-SummaryRow 'Change rate (excl. fulls)' 'Daily change rate plug-ins'     $plPct '% / day' 'VEEAM SIZER INPUT: delta / log data relative to the database size'
        New-SummaryRow 'Change rate (excl. fulls)' 'Daily change rate NAS'          $nasPct '% / day' 'VEEAM SIZER INPUT for unstructured data'
        New-SummaryRow 'Change rate (excl. fulls)' 'Median change rate per workload' $total.MedianObjectChangePct '% / day' 'VMs & agents: typical workload, not skewed by a few very busy VMs'
        New-SummaryRow 'Change rate (excl. fulls)' 'Incremental data written'      $total.DailyTransferredGB 'GB / day' 'Daily change after compression and deduplication'
        New-SummaryRow 'Change rate (excl. fulls)' 'Data reduction'                $total.DataReductionOnTransfer '' 'Read vs. transferred for incremental runs'

        New-SummaryRow 'Repository growth (incl. active fulls)' 'Active full runs'               $totActFull '' 'Runs in active full mode in the period'
        New-SummaryRow 'Repository growth (incl. active fulls)' 'Full reads'                     $totFullRead '' 'Incremental runs that read most of the disk (CBT reset, new disk, VM added)'
        New-SummaryRow 'Repository growth (incl. active fulls)' 'Data written in period'         $totWritten 'GB' 'Everything written to the repositories, fulls included'
        New-SummaryRow 'Repository growth (incl. active fulls)' 'Average daily repository growth' $totRepoDay 'GB / day' 'Written data per day incl. active fulls (real repository consumption, compressed)'
        New-SummaryRow 'Repository growth (incl. active fulls)' '  thereof incrementals'          (Round-Num $totIncDay) 'GB / day' ''
        New-SummaryRow 'Repository growth (incl. active fulls)' '  thereof fulls'                 (Round-Num $totFullDay) 'GB / day' ''
        New-SummaryRow 'Repository growth (incl. active fulls)' 'Share of active fulls'          $totFullPct '%' 'Part of the written data caused by full runs'


        New-SummaryRow 'NAS / file shares' 'File shares'                $nasObjects.Count '' 'Shares / paths with at least one usable incremental run'
        New-SummaryRow 'NAS / file shares' 'Protected NAS data'         (Round-Num ($nasUsedGB / 1024) 3) 'TB' 'Size of the protected file shares (source)'
        New-SummaryRow 'NAS / file shares' 'Average daily change'       (Round-Num $nasChgGB) 'GB / day' 'Changed / new file data read per day'

        New-SummaryRow 'Application plug-ins' 'Database instances'          $plugins.Count '' 'SAP HANA, Oracle RMAN, MS SQL, Db2 plug-in backups'
        New-SummaryRow 'Application plug-ins' 'Database size'               (Round-Num $plDbGB) 'GB' 'Largest data backup in the period per instance (as delivered by the database, before Veeam compression)'
        New-SummaryRow 'Application plug-ins' 'Daily delta / log data'      (Round-Num $plDeltaGB) 'GB / day' 'Data written by the database excl. full data backups (uncompressed)'

        New-SummaryRow 'Repository growth (incl. active fulls)' 'Application plug-ins'      (Round-Num $plWritten) 'GB / day' 'Written data per day incl. full data backups (compressed)'
        New-SummaryRow 'Repository growth (incl. active fulls)' 'Backup copies'             (Round-Num $cpWritten) 'GB / day' 'Additional space on the copy targets'
    )
    #endregion

    #region Console output
    Write-Host ''
    Write-Host "Top $Top workloads by daily change (GB/day)" -ForegroundColor Cyan
    $objects | Sort-Object AvgDailyChangeGB -Descending | Select-Object -First $Top |
        Format-Table Job, Object, IncRuns, UsedGB, AvgDailyChangePct, MedianDailyChangePct, MaxDailyChangePct, AvgDailyChangeGB, AvgDailyTransferredGB -AutoSize

    Write-Host 'Per job' -ForegroundColor Cyan
    $jobSummary | Sort-Object DailyChangeGB -Descending | Format-Table -AutoSize

    Write-Host 'Repository growth per job (written data incl. active fulls)' -ForegroundColor Cyan
    $storage | Sort-Object AvgDailyWrittenGB -Descending | Format-Table -AutoSize

    if ($totFullRuns -eq 0) {
        Write-Warning "No active full found in the last $Days day(s). If the customer runs weekly/monthly active fulls, increase -Days so the window covers at least one full cycle (e.g. -Days 35 for monthly)."
    }

    if ($nasObjects.Count -gt 0) {
        Write-Host 'NAS / file shares' -ForegroundColor Cyan
        $nasObjects | Sort-Object AvgDailyChangeGB -Descending |
            Format-Table Job, Object, IncRuns, UsedGB, AvgDailyChangePct, MedianDailyChangePct, MaxDailyChangePct, AvgDailyChangeGB -AutoSize
    }
    if ($plugins.Count -gt 0) {
        Write-Host 'Application plug-ins' -ForegroundColor Cyan
        $plugins | Format-Table Job, Instance, FilesInPeriod, LastBackup, DatabaseSizeGB, FullDataBackups, DailyDeltaLogGB, DailyDeltaLogPct, DailyWrittenGB -AutoSize
    }
    if ($copies.Count -gt 0) {
        Write-Host 'Backup copies' -ForegroundColor Cyan
        $copies | Format-Table -AutoSize
    }

    Write-Host 'Runs by type (only "Incremental" is used for the change rate)' -ForegroundColor Cyan
    $runs | Group-Object RunType | Sort-Object Name | Format-Table Name, Count -AutoSize

    Write-Host 'SUMMARY' -ForegroundColor Green
    $summary | Format-Table Section, Metric, @{ n = 'Value'; e = { Format-Value $_.Value } ; Alignment = 'Right' }, Unit -AutoSize
    #endregion

    #region Export (CSV for Excel + HTML report)
    if (-not (Test-Path $ExportFolder)) { New-Item -ItemType Directory -Path $ExportFolder | Out-Null }
    $stamp = Get-Date -Format 'yyyyMMdd_HHmm'
    $csv   = @{ NoTypeInformation = $true; Encoding = 'UTF8'; Delimiter = (Get-Culture).TextInfo.ListSeparator }

    $mapRuns = [ordered]@{
        Type = 'Type'; Job = 'Job'; Object = 'Workload'; Start = 'Start'; RunType = 'Run type'; IntervalHours = 'Interval (h)'
        UsedGB = 'Used (GB)'; ReadGB = 'Read (GB)'; TransferredGB = 'Transferred (GB)'; ReadPctOfUsed = 'Read of used (%)'
        DailyChangePct = 'Daily change (%)'; DailyChangeGB = 'Daily change (GB)'; DailyTransferredGB = 'Daily transferred (GB)'
    }
    $mapObjects = [ordered]@{
        Type = 'Type'; Job = 'Job'; Object = 'Workload'; IncRuns = 'Incremental runs'; UsedGB = 'Used (GB)'
        AvgDailyChangeGB = 'Avg daily change (GB)'; AvgDailyChangePct = 'Avg daily change (%)'
        MedianDailyChangePct = 'Median daily change (%)'; MaxDailyChangePct = 'Max daily change (%)'
        AvgDailyTransferredGB = 'Avg daily transferred (GB)'
    }
    $mapJobs = [ordered]@{
        Type = 'Type'; Job = 'Job'; Objects = 'Workloads'; UsedGB = 'Used (GB)'; DailyChangeGB = 'Daily change (GB)'
        DailyChangePct = 'Daily change (%)'; DailyTransferredGB = 'Daily transferred (GB)'
    }
    $mapStorage = [ordered]@{
        Type = 'Type'; Job = 'Job'; DaysAnalysed = 'Days analysed'; UsedGB = 'Used (GB)'
        ActiveFullRuns = 'Active full runs'; FullReadRuns = 'Full reads'
        FullWrittenGB = 'Written by fulls (GB)'; IncrementalWrittenGB = 'Written by incrementals (GB)'
        TotalWrittenGB = 'Written total (GB)'; AvgDailyWrittenGB = 'Avg repository growth (GB/day)'
        FullSharePct = 'Share of fulls (%)'
    }
    $mapPlugins = [ordered]@{
        Job = 'Job'; Instance = 'Instance'; FilesInPeriod = 'Backup files'; LastBackup = 'Last backup'
        DatabaseSizeGB = 'Database size (GB)'; FullDataBackups = 'Full data backups'
        DailyDeltaLogGB = 'Delta / log data (GB/day)'; DailyDeltaLogPct = 'Delta / log rate (%/day)'
        DailyDataGB = 'All data incl. fulls (GB/day)'; DailyWrittenGB = 'Written to repository (GB/day)'; DataReduction = 'Data reduction'
    }
    $mapCopies = [ordered]@{
        Job = 'Job'; CopyType = 'Type'; FilesInPeriod = 'Backup files'; WrittenGB = 'Written in period (GB)'; AvgDailyWrittenGB = 'Avg written (GB/day)'
    }
    $mapSummary = [ordered]@{ Section = 'Section'; Metric = 'Metric'; Value = 'Value'; Unit = 'Unit'; Description = 'Description' }

    $xSummary = @($summary | ConvertTo-ExportObject -Map $mapSummary)
    $xJobs    = @($jobSummary | Sort-Object DailyChangeGB -Descending | ConvertTo-ExportObject -Map $mapJobs)
    $xStorage = @($storage | Sort-Object AvgDailyWrittenGB -Descending | ConvertTo-ExportObject -Map $mapStorage)
    $xObjects = @($objects | Sort-Object AvgDailyChangeGB -Descending | ConvertTo-ExportObject -Map $mapObjects)
    $xPlugins = @($plugins | Sort-Object DailyWrittenGB -Descending | ConvertTo-ExportObject -Map $mapPlugins)
    $xCopies  = @($copies  | ConvertTo-ExportObject -Map $mapCopies)
    $xNas     = @($nasObjects | Sort-Object AvgDailyChangeGB -Descending | ConvertTo-ExportObject -Map $mapObjects)
    $xRuns    = @($runs | Sort-Object Job, Object, Start | ConvertTo-ExportObject -Map $mapRuns)

    $xSummary | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_1_Summary_$stamp.csv")
    $xJobs    | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_2_Jobs_$stamp.csv")
    $xStorage | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_3_RepoGrowth_$stamp.csv")
    $xObjects | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_4_Workloads_$stamp.csv")
    $xRuns    | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_5_Runs_$stamp.csv")
    if ($xPlugins.Count -gt 0) { $xPlugins | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_6_Plugins_$stamp.csv") }
    if ($xNas.Count     -gt 0) { $xNas     | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_8_NAS_$stamp.csv") }
    if ($xCopies.Count  -gt 0) { $xCopies  | Export-Csv @csv -Path (Join-Path $ExportFolder "ChangeRate_7_BackupCopies_$stamp.csv") }

    # --- HTML report ---
    $enc = { param($t) [System.Net.WebUtility]::HtmlEncode("$t") }
    $kpis = @(
        @{ C = 'kpi main'; L = 'Protected data total';              V = (Format-Value (Round-Num ($allUsedGB / 1024) 3)); U = 'TB'; S = 'VMs, agents, plug-ins &amp; NAS' }
        @{ C = 'kpi';      L = 'Protected data VMs & agents';      V = (Format-Value $total.UsedTB);         U = 'TB';       S = "used size, uncompressed &middot; $($total.Objects) workloads" }
        @{ C = 'kpi';      L = 'Protected data plug-ins';           V = (Format-Value (Round-Num ($plDbGB / 1024) 3)); U = 'TB'; S = "database size before Veeam compression &middot; $($plugins.Count) instances" }
        @{ C = 'kpi';      L = 'Protected data NAS';                     V = (Format-Value (Round-Num ($nasUsedGB / 1024) 3)); U = 'TB'; S = "file shares &middot; $($nasObjects.Count) shares" }
    )
    $na = [string][char]0x2013
    $kpis2 = @(
        @{ C = 'kpi main'; L = 'Daily change rate all workloads';   V = $(if ($allUsedGB -gt 0) { Format-Value $allPct } else { $na }); U = '% / day'; S = "Veeam Sizer input &middot; VMs, agents, plug-ins &amp; NAS" }
        @{ C = 'kpi';      L = 'Average daily change';              V = (Format-Value (Round-Num $allChgGB)); U = 'GB / day'; S = "all workloads &middot; basis $(Format-Value (Round-Num ($allUsedGB / 1024) 3)) TB" }
    )
    $kpis3 = @(
        @{ C = 'kpi';      L = 'VMs & agents';  V = $(if ($objects.Count -gt 0)    { Format-Value $total.DailyChangePct } else { $na }); U = '% / day'; S = $(if ($objects.Count -gt 0)    { "$(Format-Value $total.DailyChangeGB) GB / day" } else { 'no VM / agent backups found' }) }
        @{ C = 'kpi';      L = 'Plug-ins';      V = $(if ($plDbGB -gt 0)           { Format-Value $plPct }                else { $na }); U = '% / day'; S = $(if ($plDbGB -gt 0)           { "$(Format-Value (Round-Num $plDeltaGB)) GB / day delta / log" } else { 'no plug-in backups in the period' }) }
        @{ C = 'kpi';      L = 'NAS';           V = $(if ($nasObjects.Count -gt 0) { Format-Value $nasPct }               else { $na }); U = '% / day'; S = $(if ($nasObjects.Count -gt 0) { "$(Format-Value (Round-Num $nasChgGB)) GB / day" } else { 'no NAS / file share backups found' }) }
    )
    $kpiHtml3 = ($kpis3 | ForEach-Object {
        "<div class='$($_.C)'><div class='l'>$(& $enc $_.L)</div><div class='v'>$(& $enc $_.V) <span>$(& $enc $_.U)</span></div><div class='s'>$($_.S)</div></div>"
    }) -join "`n"
    $comboJson = ConvertTo-Json -InputObject $comboData -Compress
    $locale    = (Get-Culture).Name
    $kpiHtml2 = ($kpis2 | ForEach-Object {
        "<div class='$($_.C)'><div class='l'>$(& $enc $_.L)</div><div class='v'>$(& $enc $_.V) <span>$(& $enc $_.U)</span></div><div class='s'>$($_.S)</div></div>"
    }) -join "`n"
    $kpiHtml = ($kpis | ForEach-Object {
        "<div class='$($_.C)'><div class='l'>$(& $enc $_.L)</div><div class='v'>$(& $enc $_.V) <span>$(& $enc $_.U)</span></div><div class='s'>$($_.S)</div></div>"
    }) -join "`n"

    $summaryHtml = ($xSummary | Where-Object { $_.Section -notlike 'Repository*' -and $_.Section -notin 'Application plug-ins', 'NAS / file shares' } | ConvertTo-Html -Fragment) -join "`n"
    $pluginHtml  = if ($xPlugins.Count -gt 0) { ($xPlugins | ConvertTo-Html -Fragment) -join "`n" } else { '<p class="hint">No application plug-in backups found.</p>' }
    $nasHtml     = if ($xNas.Count -gt 0) { ($xNas | ConvertTo-Html -Fragment) -join "`n" } elseif ($nasSessionCount -gt 0) { '<p class="hint">NAS sessions found, but their statistics could not be read - see console output.</p>' } else { '<p class="hint">No NAS / file share backups found in the period.</p>' }
    $copiesHtml  = if ($xCopies.Count  -gt 0) { ($xCopies  | ConvertTo-Html -Fragment) -join "`n" } else { '<p class="hint">No backup copies found.</p>' }

    $repoTiles = @(
        @{ L = 'Average repository growth'; V = (Format-Value $totRepoDay); U = 'GB / day'; S = 'written data incl. active fulls, compressed' }
        @{ L = 'thereof incrementals';      V = (Format-Value (Round-Num $totIncDay)); U = 'GB / day'; S = "data reduction $($total.DataReductionOnTransfer)" }
        @{ L = 'thereof fulls';             V = (Format-Value (Round-Num $totFullDay)); U = 'GB / day'; S = "$(Format-Value $totFullPct) % of the written data" }
        @{ L = 'Data written in period';    V = (Format-Value $totWritten); U = 'GB'; S = "$Days days" }
        @{ L = 'Full runs';                 V = $totFullRuns; U = ''; S = "$totActFull active fulls &middot; $totFullRead full reads" }
        @{ L = 'Application plug-ins';      V = (Format-Value (Round-Num $plWritten)); U = 'GB / day'; S = 'written incl. full data backups' }
        @{ L = 'Backup copies';             V = (Format-Value (Round-Num $cpWritten)); U = 'GB / day'; S = 'additional space on copy targets' }
    )
    $repoTileHtml = ($repoTiles | ForEach-Object {
        "<div class='kpi alt'><div class='l'>$(& $enc $_.L)</div><div class='v'>$(& $enc $_.V) <span>$(& $enc $_.U)</span></div><div class='s'>$($_.S)</div></div>"
    }) -join "`n"
    $jobsHtml    = ($xJobs    | ConvertTo-Html -Fragment) -join "`n"
    $storageHtml = ($xStorage | ConvertTo-Html -Fragment) -join "`n"
    $objectsHtml = ($xObjects | Select-Object -First $Top | ConvertTo-Html -Fragment) -join "`n"

    $html = @"
<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Veeam daily change rate</title>
<style>
 body{font-family:Segoe UI,Arial,sans-serif;color:#1f2933;margin:32px;background:#f7f9fa}
 h1{margin:0 0 4px;font-size:24px} h2{font-size:17px;margin:32px 0 8px;color:#00733b}
 .meta{color:#6b7780;margin-bottom:24px}
 .kpis{display:flex;gap:16px;flex-wrap:wrap}
 .kpi{background:#fff;border-radius:8px;padding:16px 20px;min-width:200px;box-shadow:0 1px 3px rgba(0,0,0,.08);border-top:4px solid #00b336}
 .kpi.main{border-top-color:#005f4b;background:#eef8f2} .kpi.main .v{color:#005f4b}
 .kpi.alt{border-top-color:#9aa5ad}
 .kpi .l{font-size:13px;color:#6b7780} .kpi .v{font-size:28px;font-weight:600;margin:4px 0}
 .kpi .v span{font-size:14px;font-weight:400;color:#6b7780} .kpi .s{font-size:12px;color:#6b7780}
 table{border-collapse:collapse;background:#fff;font-size:13px;box-shadow:0 1px 3px rgba(0,0,0,.08)}
 th{background:#e9f5ee;text-align:left;padding:6px 10px;border-bottom:1px solid #cfe3d6}
 td{padding:5px 10px;border-bottom:1px solid #eef1f3}
 tr:hover td{background:#f4faf6}
 .plug{margin-top:40px}
 .combo{display:flex;gap:16px;flex-wrap:wrap;align-items:stretch}
 .checks{background:#fff;border-radius:8px;padding:14px 20px;box-shadow:0 1px 3px rgba(0,0,0,.08);display:flex;flex-direction:column;gap:8px;justify-content:center;min-width:280px;font-size:14px}
 .checks label{cursor:pointer} .checks label.off{color:#9aa5ad;cursor:default}
 .checks input{accent-color:#00733b;margin-right:4px}
 .rowlabel{font-size:12px;text-transform:uppercase;letter-spacing:.06em;color:#6b7780;margin:20px 0 8px}
 .repo{margin-top:40px;padding:4px 24px 24px;background:#eef1f3;border-radius:10px}
 .repo h2{color:#4a5560} .repo h3{font-size:14px;margin:24px 0 8px;color:#4a5560}
 .repo th{background:#e3e7ea;border-bottom-color:#cfd5d9}
 .hint{font-size:13px;color:#4a5560;max-width:900px;margin:0 0 16px}
 .note{font-size:12px;color:#6b7780;max-width:900px;margin-top:32px;line-height:1.5}
</style></head><body>
<h1>Veeam Backup &amp; Replication - daily change rate</h1>
<div class="meta">$(& $enc $total.Period) &middot; $($total.Jobs) jobs &middot; $($total.Objects) workloads &middot; created $(Get-Date -Format 'yyyy-MM-dd HH:mm') on $(& $enc $env:COMPUTERNAME)</div>
<div class="rowlabel">Protected data</div>
<div class="kpis">
$kpiHtml
</div>
<div class="rowlabel">Daily change rate (excl. fulls)</div>
<div class="kpis">
$kpiHtml2
</div>
<div class="rowlabel">Daily change rates separated</div>
<div class="kpis">
$kpiHtml3
</div>
<div class="rowlabel">Combined change rates</div>
<div class="combo">
  <div class="checks" id="comboChecks"></div>
  <div class="kpi main"><div class="l">Combined daily change rate</div><div class="v"><span id="comboValue" class="big"></span> <span>% / day</span></div><div class="s" id="comboSub"></div></div>
</div>
<script>
(function () {
  var data = $comboJson;
  var loc = '$locale';
  function f(v, d) { return v.toLocaleString(loc, { minimumFractionDigits: 0, maximumFractionDigits: d }); }
  var box = document.getElementById('comboChecks');
  function calc() {
    var used = 0, chg = 0, names = [];
    var boxes = box.querySelectorAll('input');
    for (var i = 0; i < boxes.length; i++) {
      if (boxes[i].checked) { var c = data[boxes[i].getAttribute('data-i')]; used += c.used; chg += c.change; names.push(c.name); }
    }
    document.getElementById('comboValue').textContent = used > 0 ? f(chg / used * 100, 2) : '\u2013';
    document.getElementById('comboSub').textContent = used > 0
      ? f(chg, 2) + ' GB / day \u00b7 basis ' + f(used / 1024, 3) + ' TB \u00b7 ' + names.join(' + ')
      : 'Select at least one workload type';
  }
  for (var i = 0; i < data.length; i++) {
    var c = data[i];
    var l = document.createElement('label');
    var cb = document.createElement('input');
    cb.type = 'checkbox'; cb.setAttribute('data-i', i);
    cb.checked = c.used > 0; cb.disabled = !(c.used > 0);
    cb.addEventListener('change', calc);
    l.appendChild(cb);
    l.appendChild(document.createTextNode(' ' + c.name + (c.used > 0 ? ' (' + f(c.used / 1024, 3) + ' TB, ' + f(c.change / c.used * 100, 2) + ' %)' : ' (none)')));
    if (!(c.used > 0)) { l.className = 'off'; }
    box.appendChild(l);
  }
  calc();
})();
</script>
<h2>Summary</h2>
$summaryHtml
<h2>Change rate per job (excl. fulls)</h2>
$jobsHtml
<h2>Top $Top workloads by daily change</h2>
$objectsHtml
<div class="plug">
<h2>NAS / file shares</h2>
<p class="hint">Change rate = changed and new file data read per incremental run, normalised to 24 h, relative to the size of the share.
The first run and runs that read most of the share are excluded. Use the <b>daily change rate NAS</b> for unstructured data in the Veeam Sizer.</p>
$nasHtml
</div>
<div class="plug">
<h2>Application plug-ins (SAP HANA, Oracle, MS SQL, Db2)</h2>
<p class="hint">Included only in the &quot;daily change rate incl. plug-ins&quot; (delta / log data vs. database size). The database decides what is backed up (full, delta, log), so there is no CBT-based change rate.
For the Veeam Sizer use the <b>database size</b> and the <b>delta / log rate</b>. Backups &ge; $([int]($FullReadThreshold*100)) % of the largest backup in the period are treated as full data backups.</p>
$pluginHtml
</div>
<div class="repo">
<h2>Repository information (incl. active fulls)</h2>
<p class="hint">Actual space consumed on the repositories, after compression and deduplication. For checking the result of the sizing only &ndash; <b>not an input for the Veeam Sizer</b>, which calculates fulls from the retention and full schedule itself.</p>
<div class="kpis">
$repoTileHtml
</div>
<h3>VM and agent jobs</h3>
$storageHtml
<h3>Backup copies</h3>
$copiesHtml
</div>
<div class="note">
<b>Daily change rate</b> (input for the Veeam Sizer) = changed data per day relative to the protected data, normalised to 24 h.
VMs: data read from source in incremental runs (CBT/RCT, Veeam block size). Agents: uncompressed data of the incremental restore points vs. the full.
Active fulls, full reads (CBT reset, new disks) and the first run per workload are excluded. A workload in several jobs is counted per job (separate backup chains).<br>
<b>Repository growth</b> = all data written (after compression/dedup) incl. active fulls, divided by the analysed days.
Synthetic fulls of VM jobs on ReFS/XFS (fast clone) consume almost no space and are not counted. For agents and backup copies the size comes from the restore points, fast-cloned fulls are counted with their logical size.
The analysed period should cover at least one full cycle (e.g. 35 days for monthly active fulls).
</div>
</body></html>
"@
    $htmlPath = Join-Path $ExportFolder "ChangeRate_Report_$stamp.html"
    Set-Content -Path $htmlPath -Value $html -Encoding UTF8

    Write-Host "Report: $htmlPath" -ForegroundColor Green
    Write-Host "CSV files (open with Excel) written to $ExportFolder" -ForegroundColor Cyan
    #endregion
}
finally {
    if ($connectedByScript) { Disconnect-VBRServer }
}
