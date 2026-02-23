<#
.SYNOPSIS
    Consolidates and deduplicates media files from multiple sources into organized destinations.

.DESCRIPTION
    Hashes all media files across source and destination directories to identify duplicates.
    Copies only unique files from sources into destinations, categorized by file type.
    Supports dry-run mode, database persistence, and basic querying of saved databases.

.PARAMETER Sources
    Array of source directory paths to scan for new files.

.PARAMETER Destinations
    Array of destination directory paths (master directories).

.PARAMETER File
    Path to a JSON config file. Exclusive with other source/dest arguments.

.PARAMETER Categories
    Optional 1-to-1 category labels matching each destination (e.g., "images", "videos").
    When provided, files are routed to the destination whose category matches their type.

.PARAMETER DryRun
    Preview all operations without copying files.

.PARAMETER SaveDatabases
    Persist hash databases to disk after the run.

.PARAMETER LoadDatabases
    Load previously saved databases by tag and enter interactive query mode.

.PARAMETER RunFromDatabases
    Execute the real copy of unique files using a previously saved database tag (e.g. from a dry run).
    Skips all hashing/scanning and copies directly from the unique files database.

.EXAMPLE
    .\organizer.ps1 -RunFromDatabases "20260223_014118"

.EXAMPLE
    .\organizer.ps1 -Sources ".\takeout_226" -Destinations ".\organized\Images\new" ".\organized\Videos\new" -Categories images videos -DryRun

.EXAMPLE
    .\organizer.ps1 -File .\organizer-config.json

.EXAMPLE
    .\organizer.ps1 -LoadDatabases "20260223_143000"
#>

[CmdletBinding()]
param(
    [string[]]$Sources,
    [string[]]$Destinations,
    [string]$File,
    [string[]]$Categories,
    [switch]$DryRun,
    [switch]$SaveDatabases,
    [string]$LoadDatabases,
    [string]$RunFromDatabases
)

#region Configuration

$MediaTypes = @{
    images = @('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.tif', '.webp',
               '.heic', '.heif', '.raw', '.cr2', '.nef', '.arw', '.dng', '.svg', '.ico')
    videos = @('.mp4', '.mov', '.avi', '.mkv', '.wmv', '.flv', '.webm', '.m4v',
               '.mpg', '.mpeg', '.3gp', '.ogv', '.mts', '.m2ts')
}

$AllMediaExtensions = $MediaTypes.Values | ForEach-Object { $_ } | Sort-Object -Unique
$HashAlgorithm = 'SHA256'
$DatabaseRoot = Join-Path $PSScriptRoot "databases"
$ReportDir = Join-Path $PSScriptRoot "reports"
$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"

#endregion

#region Helper Functions

function Write-Status {
    param(
        [string]$Message,
        [string]$Level = "INFO",
        [string]$LogPath
    )
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Level] $Message"

    switch ($Level) {
        "ERROR"   { Write-Host $line -ForegroundColor Red }
        "WARN"    { Write-Host $line -ForegroundColor Yellow }
        "SUCCESS" { Write-Host $line -ForegroundColor Green }
        "HEADER"  { Write-Host $line -ForegroundColor Cyan }
        default   { Write-Host $line }
    }

    if ($LogPath) {
        Add-Content -Path $LogPath -Value $line
    }
}

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return "{0:N2} GB" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N2} MB" -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return "{0:N2} KB" -f ($Bytes / 1KB) }
    return "$Bytes bytes"
}

function ConvertTo-Hashtable {
    param([Parameter(ValueFromPipeline)] $InputObject)
    process {
        if ($null -eq $InputObject) { return $null }

        if ($InputObject -is [System.Collections.IEnumerable] -and $InputObject -isnot [string]) {
            $collection = @(foreach ($item in $InputObject) { ConvertTo-Hashtable $item })
            Write-Output -NoEnumerate $collection
        }
        elseif ($InputObject -is [PSObject]) {
            $ht = @{}
            foreach ($prop in $InputObject.PSObject.Properties) {
                $ht[$prop.Name] = ConvertTo-Hashtable $prop.Value
            }
            $ht
        }
        else {
            $InputObject
        }
    }
}

function Get-MediaCategory {
    param([string]$Extension)
    $ext = $Extension.ToLower()
    foreach ($cat in $MediaTypes.Keys) {
        if ($MediaTypes[$cat] -contains $ext) {
            return $cat
        }
    }
    return $null
}

function Get-SanitizedName {
    param([string]$Path)
    return ((Split-Path $Path -Leaf) -replace '[^a-zA-Z0-9_-]', '_')
}

function Build-HashDatabase {
    param(
        [string]$Path,
        [string]$Label,
        [string]$LogPath
    )

    Write-Status "Hashing files in: $Path" -Level "HEADER" -LogPath $LogPath

    $files = Get-ChildItem -Path $Path -Recurse -File -ErrorAction SilentlyContinue |
        Where-Object { $AllMediaExtensions -contains $_.Extension.ToLower() }

    $db = @{}
    $fileCount = 0
    $total = @($files).Count
    $totalSize = [long]0

    Write-Status "  Found $total media files to hash" -LogPath $LogPath

    foreach ($file in $files) {
        $fileCount++
        if ($fileCount % 50 -eq 0 -or $fileCount -eq $total) {
            $pct = if ($total -gt 0) { [math]::Round(($fileCount / $total) * 100, 1) } else { 100 }
            Write-Progress -Activity "Hashing [$Label]" `
                -Status "$fileCount / $total ($pct%)" `
                -PercentComplete $pct `
                -CurrentOperation $file.Name
        }

        try {
            $hash = (Get-FileHash -Path $file.FullName -Algorithm $HashAlgorithm -ErrorAction Stop).Hash
            $category = Get-MediaCategory -Extension $file.Extension

            if (-not $db.ContainsKey($hash)) {
                $db[$hash] = @()
            }
            $db[$hash] += @{
                Path     = $file.FullName
                Size     = $file.Length
                Name     = $file.Name
                Category = $category
            }
            $totalSize += $file.Length
        }
        catch {
            Write-Status "  Could not hash: $($file.FullName) - $_" -Level "WARN" -LogPath $LogPath
        }
    }

    Write-Progress -Activity "Hashing [$Label]" -Completed
    Write-Status "  Hashed $fileCount files ($($db.Keys.Count) unique, $(Format-Size $totalSize))" -Level "SUCCESS" -LogPath $LogPath

    return @{
        Label       = $Label
        Path        = $Path
        Database    = $db
        FileCount   = $fileCount
        UniqueCount = $db.Keys.Count
        TotalSize   = $totalSize
    }
}

function Save-DatabaseSet {
    param(
        [string]$Tag,
        [hashtable]$DestData,
        [hashtable]$SourceResults,
        [hashtable]$DuplicateDb,
        [hashtable]$UniqueDb,
        [hashtable]$Metadata
    )

    $tagDir = Join-Path $DatabaseRoot $Tag
    if (-not (Test-Path $tagDir)) {
        New-Item -Path $tagDir -ItemType Directory -Force | Out-Null
    }

    @{
        label   = $DestData.Label
        path    = $DestData.Path
        entries = $DestData.Database
    } | ConvertTo-Json -Depth 10 -Compress |
        Set-Content (Join-Path $tagDir "destination.json") -Encoding UTF8

    foreach ($srcPath in $SourceResults.Keys) {
        $srcResult = $SourceResults[$srcPath]
        $safeName = Get-SanitizedName $srcPath
        @{
            label   = $srcResult.Label
            path    = $srcResult.Path
            entries = $srcResult.Database
        } | ConvertTo-Json -Depth 10 -Compress |
            Set-Content (Join-Path $tagDir "source_$safeName.json") -Encoding UTF8
    }

    $DuplicateDb | ConvertTo-Json -Depth 10 -Compress |
        Set-Content (Join-Path $tagDir "duplicates.json") -Encoding UTF8

    $UniqueDb | ConvertTo-Json -Depth 10 -Compress |
        Set-Content (Join-Path $tagDir "unique.json") -Encoding UTF8

    $Metadata | ConvertTo-Json -Depth 5 |
        Set-Content (Join-Path $tagDir "metadata.json") -Encoding UTF8

    return $tagDir
}

#endregion

#region Query Mode

function Enter-QueryMode {
    param([string]$Tag)

    $tagDir = Join-Path $DatabaseRoot $Tag
    if (-not (Test-Path $tagDir)) {
        Write-Host "Database tag '$Tag' not found at $tagDir" -ForegroundColor Red
        return
    }

    Write-Host "`n================================================================" -ForegroundColor Cyan
    Write-Host "  Database Query Mode  [$Tag]" -ForegroundColor Cyan
    Write-Host "================================================================`n" -ForegroundColor Cyan

    $metaFile = Join-Path $tagDir "metadata.json"
    $metadata = if (Test-Path $metaFile) {
        Get-Content $metaFile -Raw | ConvertFrom-Json
    } else { $null }

    $destFile = Join-Path $tagDir "destination.json"
    $destData = if (Test-Path $destFile) {
        Get-Content $destFile -Raw | ConvertFrom-Json | ConvertTo-Hashtable
    } else { $null }

    $dupFile = Join-Path $tagDir "duplicates.json"
    $dupData = if (Test-Path $dupFile) {
        Get-Content $dupFile -Raw | ConvertFrom-Json | ConvertTo-Hashtable
    } else { @{} }

    $uniqFile = Join-Path $tagDir "unique.json"
    $uniqData = if (Test-Path $uniqFile) {
        Get-Content $uniqFile -Raw | ConvertFrom-Json | ConvertTo-Hashtable
    } else { @{} }

    $sourceFiles = Get-ChildItem -Path $tagDir -Filter "source_*.json" -ErrorAction SilentlyContinue
    $sourceDbs = @{}
    foreach ($sf in $sourceFiles) {
        $data = Get-Content $sf.FullName -Raw | ConvertFrom-Json | ConvertTo-Hashtable
        $sourceDbs[$data.label] = $data
    }

    Write-Host "Loaded databases. Type 'help' for available commands.`n" -ForegroundColor Green

    while ($true) {
        Write-Host "query> " -NoNewline -ForegroundColor Yellow
        $cmd = Read-Host

        switch -Regex ($cmd.Trim()) {
            '^help$' {
                Write-Host ""
                Write-Host "  help                  Show this help"
                Write-Host "  stats                 Overall run statistics"
                Write-Host "  sources               List source directories and file counts"
                Write-Host "  destinations          List destination info"
                Write-Host "  duplicates            Duplicate summary"
                Write-Host "  duplicates detail     Show duplicate entries (first 50)"
                Write-Host "  unique                Unique (new) files summary"
                Write-Host "  unique detail         Show unique file entries (first 50)"
                Write-Host "  find <name>           Search for a file by name across all databases"
                Write-Host "  count [category]      Count files by category (images/videos)"
                Write-Host "  copy                  Copy all unique files to destinations (real run)"
                Write-Host "  exit                  Exit query mode"
                Write-Host ""
            }
            '^stats$' {
                if ($metadata) {
                    Write-Host ""
                    Write-Host "  Run Timestamp : $($metadata.timestamp)"
                    Write-Host "  Elapsed       : $($metadata.elapsed)"
                    Write-Host "  Sources       : $($metadata.sourceCount)"
                    Write-Host "  Destinations  : $($metadata.destCount)"
                    Write-Host "  Dry Run       : $($metadata.dryRun)"
                    Write-Host "  Duplicates    : $($metadata.totalDuplicates) hashes"
                    Write-Host "  Dupe Size     : $($metadata.duplicateSize)"
                    Write-Host "  Unique Files  : $($metadata.uniqueFiles) hashes"
                    Write-Host "  Unique Size   : $($metadata.uniqueSize)"
                    Write-Host "  Files Copied  : $($metadata.filesCopied)"
                    Write-Host "  Size Added    : $($metadata.sizeAdded)"
                    Write-Host ""
                } else {
                    Write-Host "  No metadata found." -ForegroundColor Yellow
                }
            }
            '^sources$' {
                Write-Host ""
                foreach ($label in $sourceDbs.Keys) {
                    $sd = $sourceDbs[$label]
                    $hashCount = if ($sd.entries) { $sd.entries.Keys.Count } else { 0 }
                    Write-Host "  [$label]"
                    Write-Host "    Path:          $($sd.path)"
                    Write-Host "    Unique hashes: $hashCount"
                }
                Write-Host ""
            }
            '^destinations$' {
                if ($destData) {
                    $hashCount = if ($destData.entries) { $destData.entries.Keys.Count } else { 0 }
                    Write-Host ""
                    Write-Host "  Path:          $($destData.path)"
                    Write-Host "  Unique hashes: $hashCount"
                    Write-Host ""
                }
            }
            '^duplicates detail$' {
                $i = 0
                Write-Host ""
                foreach ($hash in $dupData.Keys) {
                    $i++
                    $entry = $dupData[$hash]
                    $shortHash = if ($hash.Length -ge 16) { $hash.Substring(0, 16) + "..." } else { $hash }
                    Write-Host "  [$i] Hash: $shortHash"
                    Write-Host "      Dest: $($entry.DestPath)"
                    Write-Host "      Size: $(Format-Size $entry.Size)"
                    Write-Host "      Sources: $($entry.FoundInSources -join ', ')"
                    if ($i -ge 50) {
                        Write-Host "  ... (showing first 50 of $($dupData.Keys.Count))" -ForegroundColor Yellow
                        break
                    }
                }
                Write-Host ""
            }
            '^duplicates$' {
                $dupCount = $dupData.Keys.Count
                Write-Host ""
                Write-Host "  Total duplicate hashes: $dupCount"
                if ($dupCount -gt 0) {
                    $totalDupSz = [long]0
                    foreach ($hash in $dupData.Keys) {
                        $entry = $dupData[$hash]
                        if ($entry.Size) { $totalDupSz += $entry.Size }
                    }
                    Write-Host "  Total duplicate size:   $(Format-Size $totalDupSz)"
                }
                Write-Host ""
            }
            '^unique detail$' {
                $i = 0
                Write-Host ""
                foreach ($hash in $uniqData.Keys) {
                    $i++
                    $entry = $uniqData[$hash]
                    $shortHash = if ($hash.Length -ge 16) { $hash.Substring(0, 16) + "..." } else { $hash }
                    Write-Host "  [$i] Hash: $shortHash"
                    Write-Host "      Name:     $($entry.Name)"
                    Write-Host "      Source:   $($entry.SourcePath)"
                    Write-Host "      Category: $($entry.Category)"
                    Write-Host "      Size:     $(Format-Size $entry.Size)"
                    if ($entry.CopiedTo) {
                        Write-Host "      Copied:   $($entry.CopiedTo)" -ForegroundColor Green
                    }
                    if ($i -ge 50) {
                        Write-Host "  ... (showing first 50 of $($uniqData.Keys.Count))" -ForegroundColor Yellow
                        break
                    }
                }
                Write-Host ""
            }
            '^unique$' {
                $uniqCount = $uniqData.Keys.Count
                Write-Host ""
                Write-Host "  Total unique (new) hashes: $uniqCount"
                if ($uniqCount -gt 0) {
                    $totalUniqSz = [long]0
                    $catCounts = @{}
                    foreach ($hash in $uniqData.Keys) {
                        $entry = $uniqData[$hash]
                        if ($entry.Size) { $totalUniqSz += $entry.Size }
                        $cat = if ($entry.Category) { $entry.Category } else { "unknown" }
                        if (-not $catCounts.ContainsKey($cat)) { $catCounts[$cat] = 0 }
                        $catCounts[$cat]++
                    }
                    Write-Host "  Total unique size:         $(Format-Size $totalUniqSz)"
                    Write-Host "  By category:"
                    foreach ($c in $catCounts.Keys | Sort-Object) {
                        Write-Host "    $c : $($catCounts[$c])"
                    }
                }
                Write-Host ""
            }
            '^find (.+)$' {
                $searchTerm = $Matches[1].Trim()
                Write-Host ""
                Write-Host "  Searching for '$searchTerm'..." -ForegroundColor Cyan
                $found = $false

                if ($destData -and $destData.entries) {
                    foreach ($hash in $destData.entries.Keys) {
                        foreach ($f in $destData.entries[$hash]) {
                            if ($f.Name -like "*$searchTerm*" -or $f.Path -like "*$searchTerm*") {
                                Write-Host "  [DEST] $($f.Path)  ($(Format-Size $f.Size))" -ForegroundColor Green
                                $found = $true
                            }
                        }
                    }
                }

                foreach ($hash in $uniqData.Keys) {
                    $entry = $uniqData[$hash]
                    if ($entry.Name -like "*$searchTerm*" -or $entry.SourcePath -like "*$searchTerm*") {
                        Write-Host "  [UNIQUE] $($entry.SourcePath)  ($(Format-Size $entry.Size))" -ForegroundColor Magenta
                        $found = $true
                    }
                }

                foreach ($hash in $dupData.Keys) {
                    $entry = $dupData[$hash]
                    if ($entry.DestName -like "*$searchTerm*" -or $entry.DestPath -like "*$searchTerm*") {
                        Write-Host "  [DUPE] $($entry.DestPath)  ($(Format-Size $entry.Size))" -ForegroundColor Yellow
                        $found = $true
                    }
                }

                foreach ($label in $sourceDbs.Keys) {
                    $sd = $sourceDbs[$label]
                    if ($sd.entries) {
                        foreach ($hash in $sd.entries.Keys) {
                            foreach ($f in $sd.entries[$hash]) {
                                if ($f.Name -like "*$searchTerm*" -or $f.Path -like "*$searchTerm*") {
                                    Write-Host "  [SRC:$label] $($f.Path)  ($(Format-Size $f.Size))" -ForegroundColor DarkYellow
                                    $found = $true
                                }
                            }
                        }
                    }
                }

                if (-not $found) {
                    Write-Host "  No results found." -ForegroundColor Gray
                }
                Write-Host ""
            }
            '^count\s*(.*)$' {
                $catFilter = $Matches[1].Trim().ToLower()
                Write-Host ""

                if ($destData -and $destData.entries) {
                    $counts = @{}
                    foreach ($hash in $destData.entries.Keys) {
                        foreach ($f in $destData.entries[$hash]) {
                            $cat = if ($f.Category) { $f.Category } else { "unknown" }
                            if (-not $catFilter -or $cat -eq $catFilter) {
                                if (-not $counts.ContainsKey($cat)) { $counts[$cat] = 0 }
                                $counts[$cat]++
                            }
                        }
                    }
                    Write-Host "  Destination:"
                    foreach ($c in $counts.Keys | Sort-Object) {
                        Write-Host "    $c : $($counts[$c])"
                    }
                }

                if ($uniqData.Keys.Count -gt 0) {
                    $counts = @{}
                    foreach ($hash in $uniqData.Keys) {
                        $entry = $uniqData[$hash]
                        $cat = if ($entry.Category) { $entry.Category } else { "unknown" }
                        if (-not $catFilter -or $cat -eq $catFilter) {
                            if (-not $counts.ContainsKey($cat)) { $counts[$cat] = 0 }
                            $counts[$cat]++
                        }
                    }
                    Write-Host "  Unique (new):"
                    foreach ($c in $counts.Keys | Sort-Object) {
                        Write-Host "    $c : $($counts[$c])"
                    }
                }

                foreach ($label in $sourceDbs.Keys) {
                    $sd = $sourceDbs[$label]
                    if ($sd.entries) {
                        $counts = @{}
                        foreach ($hash in $sd.entries.Keys) {
                            foreach ($f in $sd.entries[$hash]) {
                                $cat = if ($f.Category) { $f.Category } else { "unknown" }
                                if (-not $catFilter -or $cat -eq $catFilter) {
                                    if (-not $counts.ContainsKey($cat)) { $counts[$cat] = 0 }
                                    $counts[$cat]++
                                }
                            }
                        }
                        Write-Host "  Source [$label]:"
                        foreach ($c in $counts.Keys | Sort-Object) {
                            Write-Host "    $c : $($counts[$c])"
                        }
                    }
                }
                Write-Host ""
            }
            '^copy$' {
                if ($uniqData.Keys.Count -eq 0) {
                    Write-Host "  No unique files to copy." -ForegroundColor Yellow
                    Write-Host ""
                    break
                }

                # Build category map from metadata
                $cpDests = @($metadata.destinations)
                $cpCats  = @($metadata.categories)
                $cpCatMap = @{}
                if ($cpCats) {
                    for ($ci = 0; $ci -lt $cpCats.Count; $ci++) {
                        $cpCatMap[$cpCats[$ci].ToLower()] = $cpDests[$ci]
                    }
                }

                foreach ($d in $cpDests) {
                    if (-not (Test-Path $d -PathType Container)) {
                        New-Item -Path $d -ItemType Directory -Force | Out-Null
                    }
                }

                $pending = @($uniqData.Keys | Where-Object {
                    $e = $uniqData[$_]
                    -not $e.CopiedTo -or -not (Test-Path $e.CopiedTo)
                })

                Write-Host ""
                Write-Host "  Ready to copy $($pending.Count) files to:" -ForegroundColor Cyan
                foreach ($d in $cpDests) { Write-Host "    $d" }
                Write-Host ""
                Write-Host "  Proceed? (y/n) " -NoNewline -ForegroundColor Yellow
                $confirm = Read-Host
                if ($confirm -notmatch '^y(es)?$') {
                    Write-Host "  Cancelled." -ForegroundColor Yellow
                    Write-Host ""
                    break
                }

                $cpCopied = 0
                $cpSize   = [long]0
                $cpErrors = 0
                $cpSkipped = 0
                $cpTotal  = $pending.Count
                $cpIdx    = 0

                foreach ($hash in $pending) {
                    $entry = $uniqData[$hash]
                    $cpIdx++

                    if ($cpIdx % 20 -eq 0 -or $cpIdx -eq $cpTotal) {
                        $pct = [math]::Round(($cpIdx / [math]::Max($cpTotal, 1)) * 100, 1)
                        Write-Progress -Activity "Copying unique files" -Status "$cpIdx / $cpTotal ($pct%)" -PercentComplete $pct -CurrentOperation $entry.Name
                    }

                    if (-not (Test-Path $entry.SourcePath)) {
                        Write-Host "  SKIP (source missing): $($entry.SourcePath)" -ForegroundColor Yellow
                        $cpSkipped++
                        continue
                    }

                    $cpTarget = $null
                    if ($cpCatMap.Count -gt 0) {
                        if ($entry.Category -and $cpCatMap.ContainsKey($entry.Category)) {
                            $cpTarget = $cpCatMap[$entry.Category]
                        } else {
                            $cpSkipped++
                            continue
                        }
                    } else {
                        $cpTarget = $cpDests[0]
                    }

                    $cpDest = Join-Path $cpTarget $entry.Name
                    $cpFinal = $cpDest
                    $cpCounter = 1
                    while (Test-Path $cpFinal) {
                        $bn = [System.IO.Path]::GetFileNameWithoutExtension($entry.Name)
                        $ex = [System.IO.Path]::GetExtension($entry.Name)
                        $cpFinal = Join-Path $cpTarget "${bn}_$cpCounter$ex"
                        $cpCounter++
                    }

                    try {
                        $cpDir = Split-Path $cpFinal -Parent
                        if (-not (Test-Path $cpDir)) {
                            New-Item -Path $cpDir -ItemType Directory -Force | Out-Null
                        }
                        Copy-Item -Path $entry.SourcePath -Destination $cpFinal -Force -ErrorAction Stop

                        $cpHash = (Get-FileHash -Path $cpFinal -Algorithm SHA256).Hash
                        if ($cpHash -ne $hash) {
                            Write-Host "  ERROR (hash mismatch): $($entry.Name)" -ForegroundColor Red
                            Remove-Item $cpFinal -Force -ErrorAction SilentlyContinue
                            $cpErrors++
                            continue
                        }

                        $uniqData[$hash].CopiedTo = $cpFinal

                        if ($destData -and $destData.entries) {
                            if (-not $destData.entries.ContainsKey($hash)) {
                                $destData.entries[$hash] = @()
                            }
                            $destData.entries[$hash] += @{
                                Path     = $cpFinal
                                Size     = $entry.Size
                                Name     = (Split-Path $cpFinal -Leaf)
                                Category = $entry.Category
                            }
                        }

                        $cpCopied++
                        $cpSize += $entry.Size
                    }
                    catch {
                        Write-Host "  ERROR: $($entry.Name) - $_" -ForegroundColor Red
                        $cpErrors++
                    }
                }

                Write-Progress -Activity "Copying unique files" -Completed

                # Save updated databases back to disk
                $uniqData | ConvertTo-Json -Depth 10 -Compress |
                    Set-Content (Join-Path $tagDir "unique.json") -Encoding UTF8
                if ($destData) {
                    $destData | ConvertTo-Json -Depth 10 -Compress |
                        Set-Content (Join-Path $tagDir "destination.json") -Encoding UTF8
                }

                Write-Host ""
                Write-Host "  Copy complete." -ForegroundColor Green
                Write-Host "    Copied:  $cpCopied files ($(Format-Size $cpSize))"
                if ($cpErrors -gt 0)  { Write-Host "    Errors:  $cpErrors" -ForegroundColor Red }
                if ($cpSkipped -gt 0) { Write-Host "    Skipped: $cpSkipped" -ForegroundColor Yellow }
                Write-Host "    Databases updated in: $tagDir"
                Write-Host ""
            }
            '^(exit|quit|q)$' {
                Write-Host "Exiting query mode." -ForegroundColor Cyan
                return
            }
            default {
                Write-Host "  Unknown command. Type 'help' for options." -ForegroundColor Yellow
            }
        }
    }
}

#endregion

#region Main Script

# ---- Query mode ----
if ($LoadDatabases) {
    Enter-QueryMode -Tag $LoadDatabases
    return
}

# ---- Copy from saved databases (post dry-run) ----
if ($RunFromDatabases) {
    $tagDir = Join-Path $DatabaseRoot $RunFromDatabases
    if (-not (Test-Path $tagDir)) {
        Write-Error "Database tag '$RunFromDatabases' not found at $tagDir"
        exit 1
    }

    $rfLogFile = Join-Path $PSScriptRoot "organizer-log_$Timestamp.txt"

    Write-Host ""
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host "  Copy from Saved Databases  [$RunFromDatabases]" -ForegroundColor Cyan
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host ""

    $metaFile = Join-Path $tagDir "metadata.json"
    if (-not (Test-Path $metaFile)) {
        Write-Error "No metadata found in database tag '$RunFromDatabases'"
        exit 1
    }
    $meta = Get-Content $metaFile -Raw | ConvertFrom-Json

    $rfDests = @($meta.destinations)
    $rfCats  = @($meta.categories)

    $rfCatMap = @{}
    if ($rfCats) {
        for ($i = 0; $i -lt $rfCats.Count; $i++) {
            $rfCatMap[$rfCats[$i].ToLower()] = $rfDests[$i]
        }
    }

    foreach ($d in $rfDests) {
        if (-not (Test-Path $d -PathType Container)) {
            Write-Host "  Creating destination: $d" -ForegroundColor Yellow
            New-Item -Path $d -ItemType Directory -Force | Out-Null
        }
    }

    $uniqFile = Join-Path $tagDir "unique.json"
    if (-not (Test-Path $uniqFile)) {
        Write-Error "No unique files database found in tag '$RunFromDatabases'"
        exit 1
    }
    $rfUniqDb = Get-Content $uniqFile -Raw | ConvertFrom-Json | ConvertTo-Hashtable

    $destFile = Join-Path $tagDir "destination.json"
    $rfDestData = if (Test-Path $destFile) {
        Get-Content $destFile -Raw | ConvertFrom-Json | ConvertTo-Hashtable
    } else { @{ label = "destinations"; path = ($rfDests -join "; "); entries = @{} } }
    if (-not $rfDestData.entries) { $rfDestData.entries = @{} }

    # Filter to files not yet copied (or whose copy target no longer exists)
    $pending = @($rfUniqDb.Keys | Where-Object {
        $e = $rfUniqDb[$_]
        -not $e.CopiedTo -or -not (Test-Path $e.CopiedTo)
    })

    Write-Host "  Destinations:" -ForegroundColor White
    for ($i = 0; $i -lt $rfDests.Count; $i++) {
        $catLabel = if ($rfCats) { " [$($rfCats[$i])]" } else { "" }
        Write-Host "    $($rfDests[$i])$catLabel"
    }
    Write-Host "  Unique files in DB:   $($rfUniqDb.Keys.Count)"
    Write-Host "  Pending copy:         $($pending.Count)"
    Write-Host ""

    if ($pending.Count -eq 0) {
        Write-Host "  Nothing to copy - all unique files already copied." -ForegroundColor Green
        Write-Host ""
        return
    }

    $rfStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $rfCopied  = 0
    $rfSize    = [long]0
    $rfErrors  = 0
    $rfSkipped = 0
    $rfTotal   = $pending.Count
    $rfIdx     = 0

    foreach ($hash in $pending) {
        $entry = $rfUniqDb[$hash]
        $rfIdx++

        if ($rfIdx % 20 -eq 0 -or $rfIdx -eq $rfTotal) {
            $pct = [math]::Round(($rfIdx / [math]::Max($rfTotal, 1)) * 100, 1)
            Write-Progress -Activity "Copying unique files" -Status "$rfIdx / $rfTotal ($pct%)" -PercentComplete $pct -CurrentOperation $entry.Name
        }

        if (-not (Test-Path $entry.SourcePath)) {
            Write-Status "  Source missing, skipped: $($entry.SourcePath)" -Level "WARN" -LogPath $rfLogFile
            $rfSkipped++
            continue
        }

        $targetDest = $null
        if ($rfCatMap.Count -gt 0) {
            if ($entry.Category -and $rfCatMap.ContainsKey($entry.Category)) {
                $targetDest = $rfCatMap[$entry.Category]
            } else {
                Write-Status "  Skipped (no matching category '$($entry.Category)'): $($entry.SourcePath)" -Level "WARN" -LogPath $rfLogFile
                $rfSkipped++
                continue
            }
        } else {
            $targetDest = $rfDests[0]
        }

        $destPath = Join-Path $targetDest $entry.Name
        $finalDest = $destPath
        $counter = 1
        while (Test-Path $finalDest) {
            $baseName = [System.IO.Path]::GetFileNameWithoutExtension($entry.Name)
            $ext = [System.IO.Path]::GetExtension($entry.Name)
            $finalDest = Join-Path $targetDest "${baseName}_$counter$ext"
            $counter++
        }

        try {
            $destDir = Split-Path $finalDest -Parent
            if (-not (Test-Path $destDir)) {
                New-Item -Path $destDir -ItemType Directory -Force | Out-Null
            }

            Copy-Item -Path $entry.SourcePath -Destination $finalDest -Force -ErrorAction Stop

            $copyHash = (Get-FileHash -Path $finalDest -Algorithm $HashAlgorithm).Hash
            if ($copyHash -ne $hash) {
                Write-Status "  Hash mismatch: $($entry.SourcePath)" -Level "ERROR" -LogPath $rfLogFile
                Remove-Item $finalDest -Force -ErrorAction SilentlyContinue
                $rfErrors++
                continue
            }

            $rfUniqDb[$hash].CopiedTo = $finalDest

            if (-not $rfDestData.entries.ContainsKey($hash)) {
                $rfDestData.entries[$hash] = @()
            }
            $rfDestData.entries[$hash] += @{
                Path     = $finalDest
                Size     = $entry.Size
                Name     = (Split-Path $finalDest -Leaf)
                Category = $entry.Category
            }

            $rfCopied++
            $rfSize += $entry.Size
            Write-Status "  Copied: $($entry.Name) -> $finalDest" -LogPath $rfLogFile
        }
        catch {
            Write-Status "  Failed: $($entry.SourcePath) - $_" -Level "ERROR" -LogPath $rfLogFile
            $rfErrors++
        }
    }

    Write-Progress -Activity "Copying unique files" -Completed
    $rfStopwatch.Stop()
    $rfElapsed = $rfStopwatch.Elapsed

    # Save updated databases back in-place
    Write-Status "`nSaving updated databases..." -Level "HEADER" -LogPath $rfLogFile

    $rfUniqDb | ConvertTo-Json -Depth 10 -Compress |
        Set-Content $uniqFile -Encoding UTF8

    $rfDestData | ConvertTo-Json -Depth 10 -Compress |
        Set-Content $destFile -Encoding UTF8

    $meta | Add-Member -NotePropertyName "copyRunTimestamp" -NotePropertyValue (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force
    $meta | Add-Member -NotePropertyName "copyRunElapsed" -NotePropertyValue $rfElapsed.ToString('hh\:mm\:ss') -Force
    $meta | Add-Member -NotePropertyName "copyRunFilesCopied" -NotePropertyValue $rfCopied -Force
    $meta | Add-Member -NotePropertyName "copyRunSizeAdded" -NotePropertyValue (Format-Size $rfSize) -Force
    $meta | Add-Member -NotePropertyName "copyRunErrors" -NotePropertyValue $rfErrors -Force
    $meta | ConvertTo-Json -Depth 5 |
        Set-Content $metaFile -Encoding UTF8

    Write-Status "Databases updated in: $tagDir" -Level "SUCCESS" -LogPath $rfLogFile

    # Generate copy-run report
    if (-not (Test-Path $ReportDir)) {
        New-Item -Path $ReportDir -ItemType Directory -Force | Out-Null
    }
    $rfReportFile = Join-Path $ReportDir "copy-run-report_$Timestamp.txt"
    $rfReport = @()
    $rfReport += "=" * 80
    $rfReport += "COPY FROM DATABASE REPORT"
    $rfReport += "Database Tag:    $RunFromDatabases"
    $rfReport += "Generated:       $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    $rfReport += "Elapsed:         $($rfElapsed.ToString('hh\:mm\:ss'))"
    $rfReport += "=" * 80
    $rfReport += ""
    $rfReport += "Files copied:    $rfCopied"
    $rfReport += "Size copied:     $(Format-Size $rfSize)"
    $rfReport += "Errors:          $rfErrors"
    $rfReport += "Skipped:         $rfSkipped"
    $rfReport += ""
    $rfReport += "-" * 80
    $rfReport += "COPY LISTING"
    $rfReport += "-" * 80
    $rfReport += ""
    foreach ($hash in ($rfUniqDb.Keys | Sort-Object)) {
        $e = $rfUniqDb[$hash]
        if ($e.CopiedTo) {
            $rfReport += "$($e.SourcePath) -> $($e.CopiedTo)  [$(Format-Size $e.Size)]"
        }
    }
    $rfReport += ""
    $rfReport += "=" * 80
    $rfReport += "END OF REPORT"
    $rfReport += "=" * 80
    $rfReport | Out-File -FilePath $rfReportFile -Encoding UTF8

    Write-Host ""
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host "  Copy Run Complete" -ForegroundColor Cyan
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  Elapsed:      $($rfElapsed.ToString('hh\:mm\:ss'))"
    Write-Host "  Copied:       $rfCopied files ($(Format-Size $rfSize))"
    if ($rfErrors -gt 0)  { Write-Host "  Errors:       $rfErrors" -ForegroundColor Red }
    if ($rfSkipped -gt 0) { Write-Host "  Skipped:      $rfSkipped" -ForegroundColor Yellow }
    Write-Host "  Report:       $rfReportFile"
    Write-Host "  DBs updated:  $tagDir"
    Write-Host ""
    return
}

# ---- Load config file ----
if ($File) {
    if (-not (Test-Path $File)) {
        Write-Error "Config file not found: $File"
        exit 1
    }
    $cfg = Get-Content $File -Raw | ConvertFrom-Json
    $Sources      = @($cfg.sources)
    $Destinations = @($cfg.destinations)
    if ($cfg.categories)              { $Categories    = @($cfg.categories) }
    if ($cfg.dryRun -eq $true)        { $DryRun        = [switch]::new($true) }
    if ($cfg.saveDatabases -eq $true) { $SaveDatabases = [switch]::new($true) }
}

# ---- Validate ----
if (-not $Sources -or $Sources.Count -eq 0) {
    Write-Error "No source directories specified. Use -Sources or -File."
    exit 1
}

if (-not $Destinations -or $Destinations.Count -eq 0) {
    Write-Error "No destination directories specified. Use -Destinations or -File."
    exit 1
}

if ($Categories -and $Categories.Count -ne $Destinations.Count) {
    Write-Error "Categories count ($($Categories.Count)) must match destinations count ($($Destinations.Count))."
    exit 1
}

foreach ($src in $Sources) {
    if (-not (Test-Path $src -PathType Container)) {
        Write-Error "Source directory does not exist: $src"
        exit 1
    }
}

foreach ($dest in $Destinations) {
    if (-not (Test-Path $dest -PathType Container)) {
        Write-Host "Creating destination directory: $dest" -ForegroundColor Yellow
        New-Item -Path $dest -ItemType Directory -Force | Out-Null
    }
}

# Category-to-destination map
$CategoryDestMap = @{}
if ($Categories) {
    for ($i = 0; $i -lt $Categories.Count; $i++) {
        $CategoryDestMap[$Categories[$i].ToLower()] = $Destinations[$i]
    }
}

# ---- Banner ----
$LogFile = Join-Path $PSScriptRoot "organizer-log_$Timestamp.txt"

Write-Host ""
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "  Media Organizer & Deduplicator" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan
if ($DryRun) {
    Write-Host "  [DRY RUN - no files will be copied]" -ForegroundColor Yellow
}
Write-Host ""
Write-Host "  Sources:" -ForegroundColor White
foreach ($s in $Sources) { Write-Host "    $s" }
Write-Host "  Destinations:" -ForegroundColor White
for ($i = 0; $i -lt $Destinations.Count; $i++) {
    $catLabel = if ($Categories) { " [$($Categories[$i])]" } else { "" }
    Write-Host "    $($Destinations[$i])$catLabel"
}
Write-Host ""

$stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

# ==================================================================
# STEP 1 - Hash destination directories
# ==================================================================
Write-Status "STEP 1: Building destination hash database" -Level "HEADER" -LogPath $LogFile

$destDb = @{}
$destFileCount = 0
$destTotalSize = [long]0

foreach ($dest in $Destinations) {
    $result = Build-HashDatabase -Path $dest -Label (Split-Path $dest -Leaf) -LogPath $LogFile
    foreach ($hash in $result.Database.Keys) {
        if (-not $destDb.ContainsKey($hash)) {
            $destDb[$hash] = @()
        }
        $destDb[$hash] += $result.Database[$hash]
    }
    $destFileCount += $result.FileCount
    $destTotalSize += $result.TotalSize
}

$destUniqueCount = $destDb.Keys.Count
Write-Status "Destination total: $destFileCount files, $destUniqueCount unique hashes ($(Format-Size $destTotalSize))" -Level "SUCCESS" -LogPath $LogFile

# ==================================================================
# STEP 2 - Hash source directories (one DB per source)
# ==================================================================
Write-Status "`nSTEP 2: Building source hash databases" -Level "HEADER" -LogPath $LogFile

$sourceResults = @{}
foreach ($src in $Sources) {
    $label = Get-SanitizedName $src
    $result = Build-HashDatabase -Path $src -Label $label -LogPath $LogFile
    $sourceResults[$src] = $result
}

# ==================================================================
# STEP 3 - Deduplication scan (source vs destination)
# ==================================================================
Write-Status "`nSTEP 3: Scanning for duplicates" -Level "HEADER" -LogPath $LogFile

$duplicateDb = @{}
$totalDupCount = 0
$totalDupSize = [long]0

foreach ($src in $Sources) {
    $srcResult = $sourceResults[$src]
    $srcDb = $srcResult.Database
    $srcLabel = $srcResult.Label
    $hashesToRemove = @()

    foreach ($hash in @($srcDb.Keys)) {
        if ($destDb.ContainsKey($hash)) {
            $destEntry = $destDb[$hash][0]

            if (-not $duplicateDb.ContainsKey($hash)) {
                $duplicateDb[$hash] = @{
                    DestPath       = $destEntry.Path
                    DestName       = $destEntry.Name
                    Size           = $destEntry.Size
                    FoundInSources = @()
                    SourceFiles    = @()
                }
            }

            $duplicateDb[$hash].FoundInSources += $srcLabel
            $duplicateDb[$hash].SourceFiles += $srcDb[$hash]
            $totalDupCount += @($srcDb[$hash]).Count
            foreach ($f in $srcDb[$hash]) { $totalDupSize += $f.Size }
            $hashesToRemove += $hash
        }
    }

    foreach ($hash in $hashesToRemove) {
        $srcDb.Remove($hash)
    }

    $remaining = $srcDb.Keys.Count
    $removed = $hashesToRemove.Count
    Write-Status "  [$srcLabel] $removed duplicate hashes pruned, $remaining unique remain" -LogPath $LogFile
}

Write-Status "Total duplicates: $($duplicateDb.Keys.Count) unique hashes ($totalDupCount files, $(Format-Size $totalDupSize))" -Level "SUCCESS" -LogPath $LogFile

# Cross-source dedup: if the same new file exists in multiple sources, copy only once
$globalNewHashes = @{}
foreach ($src in $Sources) {
    $srcDb = $sourceResults[$src].Database
    $crossDupes = @()
    foreach ($hash in @($srcDb.Keys)) {
        if ($globalNewHashes.ContainsKey($hash)) {
            $crossDupes += $hash
        } else {
            $globalNewHashes[$hash] = $src
        }
    }
    foreach ($hash in $crossDupes) {
        $srcDb.Remove($hash)
    }
    if ($crossDupes.Count -gt 0) {
        Write-Status "  [$($sourceResults[$src].Label)] $($crossDupes.Count) cross-source duplicates removed" -LogPath $LogFile
    }
}

# Build unique files database from what remains in source DBs
$uniqueDb = @{}
$totalUniqueCount = 0
$totalUniqueSize = [long]0

foreach ($src in $Sources) {
    $srcDb = $sourceResults[$src].Database
    $srcLabel = $sourceResults[$src].Label
    foreach ($hash in $srcDb.Keys) {
        $fileEntry = $srcDb[$hash][0]
        $uniqueDb[$hash] = @{
            SourcePath = $fileEntry.Path
            Name       = $fileEntry.Name
            Size       = $fileEntry.Size
            Category   = $fileEntry.Category
            Source     = $srcLabel
            CopiedTo   = $null
        }
        $totalUniqueCount++
        $totalUniqueSize += $fileEntry.Size
    }
}

Write-Status "Unique new files: $totalUniqueCount hashes ($(Format-Size $totalUniqueSize))" -Level "SUCCESS" -LogPath $LogFile

# ==================================================================
# STEP 4 - Copy unique files to destinations
# ==================================================================
Write-Status "`nSTEP 4: Copying unique files to destinations" -Level "HEADER" -LogPath $LogFile

$copiedCount = 0
$copiedSize = [long]0
$copyErrors = 0
$skippedNoCategory = 0

foreach ($src in $Sources) {
    $srcDb = $sourceResults[$src].Database
    $srcLabel = $sourceResults[$src].Label

    foreach ($hash in @($srcDb.Keys)) {
        $fileEntry = $srcDb[$hash][0]
        $category = $fileEntry.Category

        $targetDest = $null
        if ($CategoryDestMap.Count -gt 0) {
            if ($category -and $CategoryDestMap.ContainsKey($category)) {
                $targetDest = $CategoryDestMap[$category]
            } else {
                $skippedNoCategory++
                Write-Status "  Skipped (no matching category '$category'): $($fileEntry.Path)" -Level "WARN" -LogPath $LogFile
                continue
            }
        } else {
            $targetDest = $Destinations[0]
        }

        $destPath = Join-Path $targetDest $fileEntry.Name

        # Handle name collisions
        $finalDest = $destPath
        $counter = 1
        while (Test-Path $finalDest) {
            $baseName = [System.IO.Path]::GetFileNameWithoutExtension($fileEntry.Name)
            $ext = [System.IO.Path]::GetExtension($fileEntry.Name)
            $finalDest = Join-Path $targetDest "${baseName}_$counter$ext"
            $counter++
        }

        if ($DryRun) {
            Write-Status "  DRY RUN: $($fileEntry.Path) -> $finalDest" -LogPath $LogFile
            if ($uniqueDb.ContainsKey($hash)) {
                $uniqueDb[$hash].CopiedTo = $finalDest
            }
        } else {
            try {
                $destDir = Split-Path $finalDest -Parent
                if (-not (Test-Path $destDir)) {
                    New-Item -Path $destDir -ItemType Directory -Force | Out-Null
                }

                Copy-Item -Path $fileEntry.Path -Destination $finalDest -Force -ErrorAction Stop

                $copyHash = (Get-FileHash -Path $finalDest -Algorithm $HashAlgorithm).Hash
                if ($copyHash -ne $hash) {
                    Write-Status "  Hash mismatch after copy: $($fileEntry.Path)" -Level "ERROR" -LogPath $LogFile
                    Remove-Item $finalDest -Force -ErrorAction SilentlyContinue
                    $copyErrors++
                    continue
                }

                if (-not $destDb.ContainsKey($hash)) {
                    $destDb[$hash] = @()
                }
                $destDb[$hash] += @{
                    Path     = $finalDest
                    Size     = $fileEntry.Size
                    Name     = (Split-Path $finalDest -Leaf)
                    Category = $category
                }

                if ($uniqueDb.ContainsKey($hash)) {
                    $uniqueDb[$hash].CopiedTo = $finalDest
                }

                Write-Status "  Copied: $($fileEntry.Name) -> $finalDest" -LogPath $LogFile
            }
            catch {
                Write-Status "  Failed to copy $($fileEntry.Path): $_" -Level "ERROR" -LogPath $LogFile
                $copyErrors++
                continue
            }
        }

        $copiedCount++
        $copiedSize += $fileEntry.Size
    }
}

$actionWord = if ($DryRun) { "Would copy" } else { "Copied" }
Write-Status "$actionWord $copiedCount files ($(Format-Size $copiedSize))" -Level "SUCCESS" -LogPath $LogFile
if ($copyErrors -gt 0)      { Write-Status "$copyErrors copy errors occurred" -Level "WARN" -LogPath $LogFile }
if ($skippedNoCategory -gt 0) { Write-Status "$skippedNoCategory files skipped (no matching category)" -Level "WARN" -LogPath $LogFile }

$stopwatch.Stop()
$elapsed = $stopwatch.Elapsed

# ==================================================================
# STEP 5 - Generate reports
# ==================================================================
Write-Status "`nSTEP 5: Generating reports" -Level "HEADER" -LogPath $LogFile

if (-not (Test-Path $ReportDir)) {
    New-Item -Path $ReportDir -ItemType Directory -Force | Out-Null
}

# ---- Report 1: Destination inventory ----
$destReportFile = Join-Path $ReportDir "destination-inventory_$Timestamp.txt"
$destReport = @()
$destReport += "=" * 80
$destReport += "DESTINATION INVENTORY REPORT"
$destReport += "Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
$destReport += "Elapsed:   $($elapsed.ToString('hh\:mm\:ss'))"
$destReport += "=" * 80
$destReport += ""
$destReport += "Total unique hashes:   $($destDb.Keys.Count)"

$newDestFileCount = 0
$newDestSize = [long]0
foreach ($hash in $destDb.Keys) {
    foreach ($f in $destDb[$hash]) {
        $newDestFileCount++
        $newDestSize += $f.Size
    }
}

$destReport += "Total files:           $newDestFileCount"
$destReport += "Total size:            $(Format-Size $newDestSize)"
$destReport += "Files added this run:  $copiedCount"
$destReport += "Size added this run:   $(Format-Size $copiedSize)"
if ($DryRun) { $destReport += ""; $destReport += "[DRY RUN - no files were actually copied]" }
$destReport += ""
$destReport += "-" * 80
$destReport += "FILE LISTING"
$destReport += "-" * 80
$destReport += ""

foreach ($hash in ($destDb.Keys | Sort-Object)) {
    foreach ($f in $destDb[$hash]) {
        $destReport += "$($f.Path)  [$(Format-Size $f.Size)]  $($hash.Substring(0,16))..."
    }
}

$destReport += ""
$destReport += "=" * 80
$destReport += "END OF REPORT"
$destReport += "=" * 80

$destReport | Out-File -FilePath $destReportFile -Encoding UTF8

# ---- Report 2: Duplicates ----
$dupReportFile = Join-Path $ReportDir "duplicates-report_$Timestamp.txt"
$dupReport = @()
$dupReport += "=" * 80
$dupReport += "DUPLICATES REPORT"
$dupReport += "Generated:       $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
$dupReport += "Elapsed:         $($elapsed.ToString('hh\:mm\:ss'))"
$dupReport += "=" * 80
$dupReport += ""
$dupReport += "Total duplicate hashes: $($duplicateDb.Keys.Count)"
$dupReport += "Total duplicate files:  $totalDupCount"
$dupReport += "Total duplicate size:   $(Format-Size $totalDupSize)"
$dupReport += ""
if ($DryRun) { $dupReport += "[DRY RUN]"; $dupReport += "" }
$dupReport += "-" * 80
$dupReport += "DUPLICATE LISTING"
$dupReport += "-" * 80
$dupReport += ""

$dupNum = 0
foreach ($hash in ($duplicateDb.Keys | Sort-Object)) {
    $dupNum++
    $entry = $duplicateDb[$hash]
    $dupReport += "Duplicate #$dupNum"
    $dupReport += "  Hash:    $hash"
    $dupReport += "  Size:    $(Format-Size $entry.Size)"
    $dupReport += "  Dest:    $($entry.DestPath)"
    $dupReport += "  Found in: $($entry.FoundInSources -join ', ')"
    foreach ($sf in $entry.SourceFiles) {
        $dupReport += "    Source: $($sf.Path)"
    }
    $dupReport += ""
}

$dupReport += "=" * 80
$dupReport += "END OF REPORT"
$dupReport += "=" * 80

$dupReport | Out-File -FilePath $dupReportFile -Encoding UTF8

# ---- Report 3: Unique files ----
$uniqReportFile = Join-Path $ReportDir "unique-files-report_$Timestamp.txt"
$uniqReport = @()
$uniqReport += "=" * 80
$uniqReport += "UNIQUE (NEW) FILES REPORT"
$uniqReport += "Generated:       $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
$uniqReport += "Elapsed:         $($elapsed.ToString('hh\:mm\:ss'))"
$uniqReport += "=" * 80
$uniqReport += ""
$uniqReport += "Total unique hashes: $totalUniqueCount"
$uniqReport += "Total unique size:   $(Format-Size $totalUniqueSize)"
$uniqReport += ""
if ($DryRun) { $uniqReport += "[DRY RUN]"; $uniqReport += "" }
$uniqReport += "-" * 80
$uniqReport += "UNIQUE FILE LISTING"
$uniqReport += "-" * 80
$uniqReport += ""

$uniqNum = 0
foreach ($hash in ($uniqueDb.Keys | Sort-Object)) {
    $uniqNum++
    $entry = $uniqueDb[$hash]
    $copiedLabel = if ($entry.CopiedTo) { " -> $($entry.CopiedTo)" } else { "" }
    $uniqReport += "#$uniqNum  $($entry.Name)  [$(Format-Size $entry.Size)]  ($($entry.Category))  src:$($entry.Source)$copiedLabel"
}

$uniqReport += ""
$uniqReport += "=" * 80
$uniqReport += "END OF REPORT"
$uniqReport += "=" * 80

$uniqReport | Out-File -FilePath $uniqReportFile -Encoding UTF8

Write-Status "Destination report: $destReportFile" -LogPath $LogFile
Write-Status "Duplicates report:  $dupReportFile" -LogPath $LogFile
Write-Status "Unique files report: $uniqReportFile" -LogPath $LogFile

# ==================================================================
# STEP 6 - Save databases (optional)
# ==================================================================
if ($SaveDatabases) {
    $dbTag = $Timestamp

    $destDataForSave = @{
        Label    = "destinations"
        Path     = ($Destinations -join "; ")
        Database = $destDb
    }

    $metadataForSave = @{
        timestamp       = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        elapsed         = $elapsed.ToString('hh\:mm\:ss')
        dryRun          = [bool]$DryRun
        sources         = $Sources
        destinations    = $Destinations
        categories      = $Categories
        sourceCount     = $Sources.Count
        destCount       = $Destinations.Count
        totalDuplicates = $duplicateDb.Keys.Count
        duplicateFiles  = $totalDupCount
        duplicateSize   = (Format-Size $totalDupSize)
        uniqueFiles     = $totalUniqueCount
        uniqueSize      = (Format-Size $totalUniqueSize)
        filesCopied     = $copiedCount
        sizeAdded       = (Format-Size $copiedSize)
    }

    $savedPath = Save-DatabaseSet -Tag $dbTag `
        -DestData $destDataForSave `
        -SourceResults $sourceResults `
        -DuplicateDb $duplicateDb `
        -UniqueDb $uniqueDb `
        -Metadata $metadataForSave

    Write-Status "Databases saved to: $savedPath" -Level "SUCCESS" -LogPath $LogFile
    Write-Status "Reload with:  .\organizer.ps1 -LoadDatabases `"$dbTag`"" -LogPath $LogFile
}

# ==================================================================
# Final summary
# ==================================================================
Write-Host ""
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "  Run Complete" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Elapsed time:       $($elapsed.ToString('hh\:mm\:ss'))"
Write-Host "  Sources scanned:    $($Sources.Count)"
Write-Host "  Dest files (pre):   $destFileCount  ($(Format-Size $destTotalSize))"
Write-Host "  Duplicates found:   $($duplicateDb.Keys.Count) hashes ($totalDupCount files, $(Format-Size $totalDupSize))"
Write-Host "  Unique new files:   $totalUniqueCount  ($(Format-Size $totalUniqueSize))"
Write-Host "  Copied/queued:      $copiedCount  ($(Format-Size $copiedSize))"
if ($copyErrors -gt 0)        { Write-Host "  Copy errors:        $copyErrors" -ForegroundColor Red }
if ($skippedNoCategory -gt 0) { Write-Host "  Skipped (no cat):   $skippedNoCategory" -ForegroundColor Yellow }
if ($DryRun)                  { Write-Host "  [DRY RUN - no files were copied]" -ForegroundColor Yellow }
Write-Host ""

#endregion
