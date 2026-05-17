<#
.SYNOPSIS
    Find and quarantine byte-identical duplicate photos/videos in the Camera Roll.

.DESCRIPTION
    Runs a 3-gate analysis to find true duplicates:
      Gate 1: group files by normalized base name (strips -N and (N) suffixes), per folder
      Gate 2: within each name-group, sub-group by file size
      Gate 3: within each size-group, sub-group by MD5 hash

    For each group of byte-identical duplicates, picks an "original" to keep
    (cleanest name, then oldest LastWriteTime) and moves the rest to a
    timestamped quarantine folder, preserving the relative subfolder structure.

    Defaults to dry-run. Pass -Execute to actually move files.

.EXAMPLE
    C:\Scripts\Remove-DuplicatePhotosAndVideos.ps1
    Dry-run over the default Camera Roll. Writes a CSV report to $env:TEMP.

.EXAMPLE
    C:\Scripts\Remove-DuplicatePhotosAndVideos.ps1 -RootFolder "D:\Users\Rob\Pictures\Camera Roll\2016-06-07" -Execute
    Move duplicates from one folder into the quarantine.

.EXAMPLE
    C:\Scripts\Remove-DuplicatePhotosAndVideos.ps1 -IgnoreFileNames
    Skip Gate 1 entirely; group only by parent folder, then size, then hash.
    Catches byte-identical duplicates that share no normalized name (e.g.
    "2020-03-27 12.51.00.jpeg" and "2020-03-028.jpeg" in the same folder).
    Intended as a second pass after a normal run.
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param (
    [string]   $RootFolder        = (Join-Path ([Environment]::GetFolderPath('MyPictures')) 'Camera Roll'),
    [string]   $QuarantineRoot    = (Join-Path ([Environment]::GetFolderPath('MyPictures')) 'Duplicates'),
    [string]   $HashAlgorithm     = "MD5",
    [string[]] $IncludeExtensions = @(".jpg",".jpeg",".png",".mp4",".3gp",".mov",".heic"),
    [switch]   $Execute,
    [switch]   $IgnoreFileNames
)

$ErrorActionPreference = "Stop"

function Get-NormalizedName {
    param([string]$Name)
    $ext  = [IO.Path]::GetExtension($Name).ToLowerInvariant()
    $stem = [IO.Path]::GetFileNameWithoutExtension($Name)
    while ($true) {
        $new = $stem -replace '\s*\(\d+\)$', '' -replace '-\d+$', ''
        if ($new -eq $stem) { break }
        $stem = $new
    }
    "$stem$ext"
}

function Select-Original {
    param($Group)
    $Group `
        | Sort-Object `
            @{ Expression = { if ($_.Name -ieq (Get-NormalizedName $_.Name)) { 0 } else { 1 } } }, `
            LastWriteTime, `
            @{ Expression = { $_.FullName.Length } }, `
            FullName `
        | Select-Object -First 1
}

function Format-Bytes {
    param([long]$Bytes)
    if     ($Bytes -ge 1GB) { "{0:N2} GB" -f ($Bytes / 1GB) }
    elseif ($Bytes -ge 1MB) { "{0:N2} MB" -f ($Bytes / 1MB) }
    elseif ($Bytes -ge 1KB) { "{0:N2} KB" -f ($Bytes / 1KB) }
    else                    { "$Bytes B" }
}

if (-not (Test-Path -LiteralPath $RootFolder)) {
    throw "RootFolder does not exist: $RootFolder"
}

$sessionStamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
$sessionDir   = Join-Path $QuarantineRoot $sessionStamp
$mode         = if ($Execute) { "EXECUTE" } else { "DRY-RUN" }
if ($IgnoreFileNames) { $mode += " (-IgnoreFileNames)" }
$started      = Get-Date
$lowerExts    = $IncludeExtensions | ForEach-Object { $_.ToLowerInvariant() }

Write-Host ""
Write-Host "===== Remove-DuplicatePhotosAndVideos =====" -ForegroundColor Cyan
Write-Host "Mode           : $mode"
Write-Host "RootFolder     : $RootFolder"
Write-Host "QuarantineRoot : $QuarantineRoot"
Write-Host "Session stamp  : $sessionStamp"
Write-Host "Hash algorithm : $HashAlgorithm"
Write-Host "Extensions     : $($lowerExts -join ', ')"
Write-Host ""

Write-Host "Enumerating files..." -ForegroundColor DarkGray
$files = Get-ChildItem -LiteralPath $RootFolder -File -Recurse -Force -ErrorAction SilentlyContinue |
    Where-Object { $_.DirectoryName -notmatch '\\\.Picasa3Temp' } |
    Where-Object { $lowerExts -contains $_.Extension.ToLowerInvariant() }

$scannedCount = ($files | Measure-Object).Count
Write-Host "  $scannedCount files in scope."
Write-Host ""

# GATE 1 — group by (folder + normalized name), keep groups of 2+.
# -IgnoreFileNames replaces this with folder-only grouping so size+hash
# can catch byte-identical files that share no normalized base name.
if ($IgnoreFileNames) {
    $gate1Groups = $files | Group-Object DirectoryName | Where-Object { $_.Count -ge 2 }
} else {
    $gate1Groups = $files |
        ForEach-Object {
            $_ | Add-Member -NotePropertyName NormKey `
                            -NotePropertyValue ("{0}|{1}" -f $_.DirectoryName, (Get-NormalizedName $_.Name)) `
                            -Force -PassThru
        } |
        Group-Object NormKey |
        Where-Object { $_.Count -ge 2 }
}

$gate1Count = ($gate1Groups | Measure-Object).Count
$gate1Label = if ($IgnoreFileNames) { "folder" } else { "name" }
Write-Host "Gate 1 ($gate1Label) : $gate1Count groups with 2+ members." -ForegroundColor DarkGray

# GATE 2 — within each gate-1 group, sub-group by Length
$gate2Subgroups = foreach ($g1 in $gate1Groups) {
    $g1.Group | Group-Object Length | Where-Object { $_.Count -ge 2 }
}

$gate2Count = ($gate2Subgroups | Measure-Object).Count
Write-Host "Gate 2 (size) : $gate2Count sub-groups with size match." -ForegroundColor DarkGray

# GATE 3 — hash only files that survived gates 1+2
$toHash = $gate2Subgroups | ForEach-Object { $_.Group } | Sort-Object FullName -Unique
$hashTotal = ($toHash | Measure-Object).Count
$hashCount = 0
$hashed = New-Object 'System.Collections.Generic.Dictionary[string,string]'

foreach ($f in $toHash) {
    $hashCount++
    Write-Progress -Activity "Hashing ($HashAlgorithm)" `
                   -Status "$hashCount / $hashTotal : $($f.Name)" `
                   -PercentComplete ([int](100 * $hashCount / [Math]::Max($hashTotal,1)))
    try {
        $h = (Get-FileHash -LiteralPath $f.FullName -Algorithm $HashAlgorithm -ErrorAction Stop).Hash
        $hashed[$f.FullName] = $h
    } catch {
        Write-Warning "Hash failed for $($f.FullName): $($_.Exception.Message)"
    }
}
Write-Progress -Activity "Hashing ($HashAlgorithm)" -Completed

# Build final duplicate sets
$finalGroups = foreach ($sg in $gate2Subgroups) {
    $sg.Group |
        Where-Object { $hashed.ContainsKey($_.FullName) } |
        ForEach-Object {
            $_ | Add-Member -NotePropertyName Hash -NotePropertyValue $hashed[$_.FullName] -Force -PassThru
        } |
        Group-Object Hash |
        Where-Object { $_.Count -ge 2 }
}

$finalCount = ($finalGroups | Measure-Object).Count
Write-Host "Gate 3 (hash) : $finalCount groups of byte-identical duplicates." -ForegroundColor DarkGray
Write-Host ""

# Process duplicates
$report = New-Object System.Collections.Generic.List[object]
$sessionDirCreated = $false
$bytesReclaimed = [long]0
$moveErrors = 0

foreach ($g in $finalGroups) {
    $keep  = Select-Original -Group $g.Group
    $dupes = $g.Group | Where-Object { $_.FullName -ne $keep.FullName }

    $normName  = if ($IgnoreFileNames) { $keep.Name } else { Get-NormalizedName $keep.Name }
    $groupLbl  = if ($IgnoreFileNames) { "{0}\{1}" -f (Split-Path $keep.DirectoryName -Leaf), $keep.Name } else { $normName }
    Write-Host ("GROUP: {0}   hash {1}  size {2}" -f $groupLbl, $g.Name.Substring(0,[Math]::Min(8,$g.Name.Length)), (Format-Bytes $keep.Length)) -ForegroundColor Yellow
    Write-Host ("  KEEP  {0}" -f $keep.FullName) -ForegroundColor Green

    foreach ($d in $dupes) {
        $relative = $d.FullName.Substring($RootFolder.TrimEnd('\').Length + 1)
        $destPath = Join-Path $sessionDir $relative
        $action   = if ($Execute) { "Moved" } else { "WouldMove" }

        if ($Execute) {
            if (-not $sessionDirCreated) {
                New-Item -ItemType Directory -Force -Path $sessionDir -ErrorAction Stop | Out-Null
                $sessionDirCreated = $true
            }
            $destParent = Split-Path $destPath -Parent
            if (-not (Test-Path -LiteralPath $destParent)) {
                New-Item -ItemType Directory -Force -Path $destParent -ErrorAction Stop | Out-Null
            }
            if ($PSCmdlet.ShouldProcess($d.FullName, "Move to $destPath")) {
                try {
                    Move-Item -LiteralPath $d.FullName -Destination $destPath -ErrorAction Stop
                    Write-Host ("  MOVE  {0}" -f $d.FullName) -ForegroundColor DarkYellow
                    Write-Host ("     -> {0}" -f $destPath)         -ForegroundColor DarkGray
                    $bytesReclaimed += $d.Length
                } catch {
                    $action = "Error: $($_.Exception.Message)"
                    $moveErrors++
                    Write-Warning "Move failed: $($d.FullName) -> $destPath : $($_.Exception.Message)"
                }
            } else {
                $action = "Skipped (ShouldProcess)"
            }
        } else {
            Write-Host ("  DUPE  {0}" -f $d.FullName) -ForegroundColor DarkYellow
            Write-Host ("     -> {0}" -f $destPath)   -ForegroundColor DarkGray
            $bytesReclaimed += $d.Length
        }

        $report.Add([pscustomobject]@{
            SessionStamp   = $sessionStamp
            GroupKey       = $g.Name
            NormalizedName = $normName
            Size           = $d.Length
            Hash           = $d.Hash
            KeptFile       = $keep.FullName
            DuplicateFile  = $d.FullName
            Destination    = $destPath
            Action         = $action
        })
    }
    Write-Host ""
}

# Write CSV report
if ($Execute) {
    if ($report.Count -gt 0) {
        if (-not $sessionDirCreated) {
            New-Item -ItemType Directory -Force -Path $sessionDir -ErrorAction Stop | Out-Null
            $sessionDirCreated = $true
        }
        $csvPath = Join-Path $sessionDir "_report.csv"
    } else {
        $csvPath = $null
    }
} else {
    $csvPath = Join-Path $env:TEMP ("Remove-DuplicatePhotosAndVideos-DryRun-{0}.csv" -f $sessionStamp)
}

if ($csvPath) {
    # Prepend "sep=," directive so Excel parses the file without invoking the Text Import Wizard,
    # regardless of locale or how the file is opened.
    $csvLines = @("sep=,") + ($report | ConvertTo-Csv -NoTypeInformation)
    $csvLines | Out-File -LiteralPath $csvPath -Encoding UTF8
}

# Summary
$elapsed = (Get-Date) - $started
$dupeCount = $report.Count

Write-Host "===== Summary =====" -ForegroundColor Cyan
Write-Host "Files scanned        : $scannedCount"
Write-Host "Duplicate groups     : $finalCount"
Write-Host ("Duplicate files      : {0} ({1})" -f $dupeCount, $(if($Execute){"execute"}else{"dry-run"}))
Write-Host ("Bytes {0} : {1}" -f $(if($Execute){"reclaimed       "}else{"would reclaim   "}), (Format-Bytes $bytesReclaimed))
if ($Execute) {
    Write-Host "Move errors          : $moveErrors"
    if ($sessionDirCreated) { Write-Host "Quarantine folder    : $sessionDir" }
}
if ($csvPath) {
    Write-Host "CSV report           : $csvPath"
}
Write-Host ("Elapsed              : {0:hh\:mm\:ss}" -f $elapsed)
Write-Host ""
if (-not $Execute -and $dupeCount -gt 0) {
    Write-Host "Re-run with -Execute to move duplicates to quarantine." -ForegroundColor Cyan
}

# Open the CSV (dry-run) or the quarantine folder (execute) so the user can
# review immediately. Skip if there's nothing to look at.
if ($Execute -and $sessionDirCreated) {
    Invoke-Item -LiteralPath $sessionDir
} elseif (-not $Execute -and $dupeCount -gt 0 -and $csvPath) {
    Invoke-Item -LiteralPath $csvPath
}
