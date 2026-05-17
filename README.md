# Remove-DuplicatePhotosAndVideos

A PowerShell script that finds and quarantines byte-identical duplicate photos and videos in a folder tree (e.g. your Windows Camera Roll), using a three-gate analysis: **filename similarity → file size → MD5 hash**.

Duplicates are never deleted — they are *moved* to a timestamped quarantine folder so you can review and recover them.

## Why three gates?

A photo library accumulates duplicates in many shapes. Naive "find files with similar names" approaches over-match (different content with similar names) and under-match (identical content with different names). The pipeline prunes aggressively at each step:

1. **Gate 1 — Name normalization (per folder).** Strips duplicate suffixes from filenames so variants get grouped together. Handles:
   - Numeric suffixes: `IMG_0526.jpg` ↔ `IMG_0526-1.jpg` ↔ `IMG_0526-2.jpg`
   - Parenthetical suffixes: `2015-04-14 10.53.33.jpg` ↔ `2015-04-14 10.53.33 (1).jpg`
   - Mixed suffixes: `2016-06-07 20.29.50-1 (2).mp4`
   - Zero-padded variants: `DSC_0600-002.jpg`
   - Mixed-case extensions: `DSC_0600.JPG` ↔ `DSC_0600.jpg`
2. **Gate 2 — File size.** Same name family but different sizes are *ignored entirely* (different content). This is the right call when, e.g., one file is a 2 MB original and another is an 80 KB thumbnail.
3. **Gate 3 — MD5 hash.** Only files that survived gates 1 and 2 are hashed, so the I/O cost stays bounded. Files with matching hashes are true byte-identical duplicates.

For each duplicate group, the script picks an "original" to keep and moves the rest to quarantine.

### Optional: content-only mode

Pass `-IgnoreFileNames` to skip Gate 1 entirely. The script then compares every file in each folder by size and hash, catching duplicates that share no naming pattern at all — e.g. `2020-03-27 12.51.00.jpeg` and `2020-03-028.jpeg` in the same folder. Best used as a second pass after a normal run.

## Safety

- **Default is dry-run.** Nothing is touched on disk unless you pass `-Execute`.
- **Duplicates are moved, not deleted.** The quarantine folder structure mirrors the source paths, so you can `Move-Item` files back if a pick was wrong.
- **A CSV report is written every run** so you can review every action — kept file, duplicate file, hash, size, destination — before or after acting.

## Requirements

- Windows
- PowerShell 5.1+ (built into Windows 10/11) or PowerShell 7+

## Quick start

```powershell
# Dry-run over the default RootFolder (your Pictures\Camera Roll)
.\Remove-DuplicatePhotosAndVideos.ps1

# Dry-run over a specific folder
.\Remove-DuplicatePhotosAndVideos.ps1 -RootFolder "D:\Photos\2024"

# Execute: actually move duplicates to quarantine
.\Remove-DuplicatePhotosAndVideos.ps1 -Execute

# Second pass: catch content-identical files with unrelated names
.\Remove-DuplicatePhotosAndVideos.ps1 -IgnoreFileNames -Execute
```

When a dry-run finds duplicates, the CSV report opens automatically in your default `.csv` app (typically Excel) so you can preview what would be moved. When `-Execute` finishes, the quarantine folder opens automatically in Windows Explorer so you can review what was moved alongside the `_report.csv`.

## Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-RootFolder` | string | `<MyPictures>\Camera Roll` | Folder to scan, recursively. Defaults to the current user's redirected Pictures folder. |
| `-QuarantineRoot` | string | `<MyPictures>\Duplicates` | Where to move duplicates. A timestamped subfolder (`yyyy-MM-dd_HH-mm-ss`) is created per run. |
| `-HashAlgorithm` | string | `MD5` | Any algorithm accepted by `Get-FileHash` (`MD5`, `SHA1`, `SHA256`, ...). MD5 is sufficient since this is not adversarial — just byte-identity. |
| `-IncludeExtensions` | string[] | `.jpg .jpeg .png .mp4 .3gp .mov .heic` | File extensions to scan (case-insensitive). |
| `-Execute` | switch | off | Actually move files. Without this, the script only previews. |
| `-IgnoreFileNames` | switch | off | Skip Gate 1; group only by parent folder, then size + hash. |
| `-WhatIf` / `-Confirm` | switch | — | Standard PowerShell `SupportsShouldProcess`. Honored on the move step. |

## How the "original" is picked

When a group of byte-identical duplicates is found, one file is kept and the rest are quarantined. The keeper is chosen by sorting the group on:

1. **Suffix-free name wins.** Files whose name has no duplicate suffix (`-N`, `(N)`) are preferred.
2. **Oldest `LastWriteTime`** breaks ties.
3. **Shortest path**, then **alphabetical** — deterministic final tiebreakers.

In `-IgnoreFileNames` mode the suffix rule rarely fires (the duplicates usually both have "clean" names), so mtime is the practical decider. The CSV's `KeptFile` column lets you spot any bad picks before re-running with `-Execute`.

## Quarantine layout

After `.\Remove-DuplicatePhotosAndVideos.ps1 -Execute` finishes, the quarantine looks like:

```
<MyPictures>\Duplicates\
  2026-05-17_14-30-22\
    _report.csv
    2020-03-27\
      2020-03-028.jpeg
    2019-03-10\
      20190310_093941.jpg
      20190310_094349.jpg
      ...
```

The relative folder structure from `RootFolder` is preserved so each quarantined file can be traced back to where it came from.

## CSV report

Every run writes a CSV with these columns:

| Column | Notes |
|---|---|
| `SessionStamp` | The session subfolder name (`yyyy-MM-dd_HH-mm-ss`). |
| `GroupKey` | MD5 hash that identifies the duplicate set. |
| `NormalizedName` | The group label (normalized name in default mode; kept filename in `-IgnoreFileNames` mode). |
| `Size` | File size in bytes. |
| `Hash` | MD5 of the duplicate file. |
| `KeptFile` | Full path of the file that was kept. |
| `DuplicateFile` | Full path of the file that was/would be moved. |
| `Destination` | Full path where the duplicate was/would be moved. |
| `Action` | `WouldMove` in dry-run, `Moved` on success, `Error: …` on failure. |

The first line is `sep=,` so Excel opens the file directly without invoking the Text Import Wizard.

In dry-run mode the CSV is written to `%TEMP%\Remove-DuplicatePhotosAndVideos-DryRun-<stamp>.csv`. In `-Execute` mode it lives next to the quarantined files at `<QuarantineRoot>\<stamp>\_report.csv`.

## Recommended workflow

1. Dry-run with no flags; review the CSV in Excel and check a few `KeptFile` picks.
2. Trial `-Execute` on one folder you trust to verify the quarantine behaves as expected.
3. `-Execute` over the full tree.
4. (Optional) Dry-run with `-IgnoreFileNames` to find content-identical files with unrelated names; review; `-Execute`.
5. After a week or two of confidence, manually empty old quarantine session folders.

## License

[MIT](LICENSE)
