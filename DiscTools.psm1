#Requires -Version 5.1
<#
    Shared disc-ripping helpers for Rip-Disc.ps1, Import-Episodes.ps1 and Import-Movie.ps1.
    Wraps MakeMKV's command-line tool (makemkvcon), picks episode / main-feature titles,
    rips into a temporary folder and moves finished files into place.
#>

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:VideoExtensions = '.mkv', '.mp4', '.m4v', '.avi'

#region Names and formatting --------------------------------------------------

function Get-VideoExtensions { $script:VideoExtensions }

function Get-SafeName {
    <# Removes characters Windows doesn't allow in file names and tidies spaces. #>
    param([Parameter(Mandatory)][string]$Text)
    $invalid = [IO.Path]::GetInvalidFileNameChars()
    $clean = -join ($Text.ToCharArray() | ForEach-Object { if ($invalid -contains $_) { ' ' } else { $_ } })
    $clean = ($clean -replace '\s+', ' ').Trim().TrimEnd('.').Trim()
    if (-not $clean) { throw "Name '$Text' has no usable characters." }
    return $clean
}

function Format-Length {
    param([Nullable[TimeSpan]]$Length)
    if ($null -eq $Length) { return '?' }
    return '{0:hh\:mm\:ss}' -f $Length
}

function Get-VideoLength {
    <# Best effort via the Windows shell property system; $null if Windows can't read it. #>
    param([Parameter(Mandatory)][IO.FileInfo]$File)
    try {
        $shell = New-Object -ComObject Shell.Application
        $item = $shell.Namespace($File.DirectoryName).ParseName($File.Name)
        $ticks = $item.ExtendedProperty('System.Media.Duration')
        if ($ticks) { return [TimeSpan]::FromTicks([long]$ticks) }
    } catch { }
    return $null
}

function ConvertFrom-DiscLabel {
    <#
        Guesses a name, season and disc number from a disc label such as "BLUEY_S1_D1",
        "THE_OFFICE_SEASON_2_DISC_3" or "FINDING_NEMO". Any part it can't find is $null.
    #>
    param([string]$Label)
    $result = [pscustomobject]@{ Name = $null; Season = $null; Disc = $null }
    if (-not $Label -or -not $Label.Trim()) { return $result }

    # "Bluey - Season 1 - First Half": the title is the first " - " part; the rest is packaging.
    $firstPart = $null
    if ($Label -match '\s-\s') { $firstPart = ($Label -split '\s-\s')[0].Trim() }

    $text = ' ' + ($Label -replace '[_.\-]+', ' ') + ' '
    $patterns = @{
        Season = '(?i)\s(?:S|SEASON\s?|SERIES\s?)(\d{1,2})(?=\s|D\d)'
        Disc   = '(?i)(?:\s|(?<=S\d{1,2}))(?:D|DISC\s?|DISK\s?|DVD\s?)(\d{1,2})\s'
    }
    foreach ($part in 'Season', 'Disc') {
        $m = [regex]::Match($text, $patterns[$part])
        if ($m.Success) {
            $result.$part = [int]$m.Groups[1].Value
            $text = $text.Remove($m.Index, $m.Length).Insert($m.Index, ' ')
        }
    }
    # Drop packaging words that aren't part of the title.
    $text = $text -replace '(?i)\s(?:BLU\s?RAY|BD|DVD|WS|FS|WIDESCREEN|FULLSCREEN|VOL(?:UME)?\s?\d+|V\d+|NTSC|PAL|R\d)(?=\s)', ' '
    $text = ($text -replace '\s+', ' ').Trim()
    if ($firstPart -and $firstPart -notmatch '^(?i)(?:S|SEASON|DISC|DVD)\s?\d+$') { $text = $firstPart }
    if ($text -and $text -notmatch '^(?i)(?:DISC|DVD|VIDEO|DVD VIDEO|LOGICAL VOLUME ID)?\s*\d*$') {
        # Labels in capitals get title case; labels already in mixed case are kept as written.
        $result.Name = if ($text -ceq $text.ToUpperInvariant()) { (Get-Culture).TextInfo.ToTitleCase($text.ToLowerInvariant()) } else { $text }
    }
    return $result
}

function Get-NameFromFileName {
    <# Suggests a name from a ripped file name, e.g. "FINDING_NEMO_t00.mkv" -> "Finding Nemo". #>
    param([Parameter(Mandatory)][string]$FileName)
    $base = [IO.Path]::GetFileNameWithoutExtension($FileName)
    $base = $base -replace '(?i)[_ ]t\d{1,3}$', '' -replace '\s*\(\d{4}\)\s*$', ''
    return (ConvertFrom-DiscLabel $base).Name
}

function Read-SuggestedNumber {
    <#
        Shows a suggested number: Enter accepts it, "i" lets you type a different one.
        Typing the number straight away also works. With no suggestion, asks for one.
    #>
    param([Nullable[int]]$Suggestion, [string]$What = 'number', [int]$Min = 0, [int]$Max = 999)
    $typing = $null -eq $Suggestion
    while ($true) {
        $prompt = if ($typing) { "Type the $What" } else { "Suggested $What`: $Suggestion. Press Enter to accept, or I to type a different number" }
        $answer = Read-Host $prompt
        if (-not $typing -and [string]::IsNullOrWhiteSpace($answer)) { return [int]$Suggestion }
        if (-not $typing -and "$answer".Trim() -match '^(?i)i$') { $typing = $true; continue }
        $n = 0
        if ([int]::TryParse("$answer".Trim(), [ref]$n) -and $n -ge $Min -and $n -le $Max) { return $n }
        Write-Host "  Please type a number from $Min to $Max." -ForegroundColor Yellow
    }
}

function Read-SuggestedName {
    <#
        Shows a suggested name: Enter accepts it, "i" lets you type a different one.
        Typing a full name straight away also works. With no suggestion, asks for a name.
    #>
    param([string]$Suggestion, [string]$What = 'name')
    while ($true) {
        if ($Suggestion) {
            $answer = Read-Host "Suggested $What`: '$Suggestion'. Press Enter to accept, or I to type a different one"
            if ([string]::IsNullOrWhiteSpace($answer)) { return $Suggestion }
            $answer = $answer.Trim()
            if ($answer -notmatch '^(?i)i$') {
                try { [void](Get-SafeName $answer); return $answer } catch { Write-Host "  $($_.Exception.Message)" -ForegroundColor Yellow; continue }
            }
        }
        $typed = Read-Host "Type the $What"
        if ([string]::IsNullOrWhiteSpace($typed)) { Write-Host "  Please type a $What." -ForegroundColor Yellow; continue }
        try { [void](Get-SafeName $typed); return $typed.Trim() } catch { Write-Host "  $($_.Exception.Message)" -ForegroundColor Yellow }
    }
}

#endregion

#region MakeMKV ---------------------------------------------------------------

function Find-MakeMkvCon {
    param([string]$ExplicitPath)
    if ($ExplicitPath) {
        if (-not (Test-Path -LiteralPath $ExplicitPath -PathType Leaf)) { throw "MakeMKV not found at: $ExplicitPath" }
        return $ExplicitPath
    }
    foreach ($exe in 'makemkvcon64', 'makemkvcon') {
        $cmd = Get-Command $exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($cmd) { return $cmd.Source }
    }
    $default = Join-Path ${env:ProgramFiles(x86)} 'MakeMKV\makemkvcon64.exe'
    if (Test-Path -LiteralPath $default -PathType Leaf) { return $default }
    throw "MakeMKV's command-line tool (makemkvcon64.exe) wasn't found. Open a new PowerShell window if you just added it to PATH, or pass -MakeMkvPath."
}

function Get-MakeMkvMessages {
    <# MSG:code,flags,count,"message",...  ->  message text #>
    param([string[]]$Lines)
    foreach ($line in $Lines) {
        if ($line -match '^MSG:\d+,\d+,\d+,"((?:[^"]|"")*)"') { $Matches[1] -replace '""', '"' }
    }
}

function ConvertFrom-MakeMkvInfo {
    <# Parses `makemkvcon -r info` output into the disc label and its titles. #>
    param([string[]]$Lines, [int]$DriveIndex = 0)
    $cinfo = @{}
    $byId = @{}
    $driveLabel = ''
    $driveLetter = ''
    foreach ($line in $Lines) {
        if ($line -match "^DRV:$DriveIndex,\d+,\d+,\d+,`"(?:[^`"]|`"`")*`",`"((?:[^`"]|`"`")*)`",`"((?:[^`"]|`"`")*)`"") {
            $driveLabel = $Matches[1] -replace '""', '"'
            $driveLetter = $Matches[2]
        } elseif ($line -match '^CINFO:(\d+),\d+,"((?:[^"]|"")*)"$') {
            $cinfo[[int]$Matches[1]] = $Matches[2] -replace '""', '"'
        } elseif ($line -match '^TINFO:(\d+),(\d+),\d+,"((?:[^"]|"")*)"$') {
            $id = [int]$Matches[1]; $attr = [int]$Matches[2]; $value = $Matches[3] -replace '""', '"'
            if (-not $byId.ContainsKey($id)) {
                $byId[$id] = [pscustomobject]@{ Id = $id; Length = $null; Bytes = [long]0; Size = ''; Chapters = 0; Segments = ''; Rip = $false; Note = '' }
            }
            $t = $byId[$id]
            switch ($attr) {
                8  { $t.Chapters = [int]$value }
                9  { $t.Length = [TimeSpan]::Parse($value) }
                10 { $t.Size = $value }
                11 { $t.Bytes = [long]$value }
                26 { $t.Segments = $value }
            }
        }
    }
    # On DVDs the segment map lists cell numbers *within* each title ("1,2" for every episode on the
    # Bluey S1 disc), so it can't be compared across titles. Only Blu-ray segment maps identify content.
    if ($cinfo.ContainsKey(1) -and $cinfo[1] -match '(?i)\bDVD\b') {
        foreach ($t in $byId.Values) { $t.Segments = '' }
    }

    # 32 = volume label (e.g. BLUEY_S1_D1); 2 = disc name (a real title on many Blu-rays).
    $label = if ($cinfo.ContainsKey(32) -and $cinfo[32]) { $cinfo[32] } elseif ($driveLabel) { $driveLabel } elseif ($cinfo.ContainsKey(2)) { $cinfo[2] } else { '' }
    $name = if ($cinfo.ContainsKey(2)) { $cinfo[2] } else { '' }
    return [pscustomobject]@{ Label = $label; Name = $name; DriveLetter = $driveLetter; Titles = @($byId.Values | Sort-Object Id) }
}

function Get-WindowsVolumeLabel {
    <# The disc name Windows shows for a drive letter (e.g. "Bluey - Season 1 - First Half"), or ''. #>
    param([string]$DriveLetter)
    if (-not $DriveLetter) { return '' }
    try {
        $drive = Get-CimInstance Win32_CDROMDrive -ErrorAction Stop | Where-Object Drive -eq $DriveLetter.TrimEnd('\') | Select-Object -First 1
        if ($drive -and $drive.VolumeName) { return [string]$drive.VolumeName }
    } catch { }
    return ''
}

function Get-DiscInfo {
    <# Reads the disc with makemkvcon. Throws a helpful error if nothing can be read. #>
    param([Parameter(Mandatory)][string]$MakeMkv, [int]$DriveIndex = 0)
    Write-Host "Reading disc in drive $DriveIndex (this can take a minute)..." -ForegroundColor Cyan
    $lines = @(& $MakeMkv -r --noscan info "disc:$DriveIndex")
    $exit = $LASTEXITCODE
    $disc = ConvertFrom-MakeMkvInfo -Lines $lines -DriveIndex $DriveIndex
    if (-not $disc.Label) { $disc.Label = Get-WindowsVolumeLabel $disc.DriveLetter }
    if ($disc.Titles.Count -eq 0) {
        if ($lines -match 'REGION CODE IS MISMATCHED|RPC protection') {
            throw ("Region mismatch: this disc's region doesn't match the drive's region, so MakeMKV can't read it.`n" +
                   "  Check the region on the disc case, then set the drive to it in Device Manager -> DVD/CD-ROM drives -> (drive) -> Properties -> DVD Region.`n" +
                   "  The drive allows only a few region changes and the last one is permanent.")
        }
        $why = (Get-MakeMkvMessages $lines | Select-Object -Last 3) -join ' / '
        throw ("No titles found on the disc (MakeMKV exit code ${exit}: $why).`n" +
               "  - Is the disc in, label side up, and has it finished spinning up?`n" +
               "  - A Blu-ray needs a Blu-ray drive; a DVD-only drive shows it as empty.`n" +
               "  - For Blu-rays, enter MakeMKV's beta key once in the MakeMKV app.")
    }
    return $disc
}

function Reset-TitleSelection {
    param($Titles)
    foreach ($t in $Titles) { $t.Rip = $false; $t.Note = '' }
}

function Select-EpisodeTitles {
    <#
        Marks and returns the episode titles: between MinMinutes and MaxMinutes, not a duplicate,
        and not a "Play All" title (one made of other episodes, or as long as several in a row).
    #>
    param($Titles, [int]$MinMinutes = 5, [int]$MaxMinutes = 75)
    $candidates = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($t in $Titles) {
        if ($null -eq $t.Length) { $t.Note = 'unknown length'; continue }
        if ($t.Length.TotalMinutes -lt $MinMinutes) { $t.Note = "under $MinMinutes min (menu/extra)"; continue }
        if ($t.Length.TotalMinutes -gt $MaxMinutes) { $t.Note = "over $MaxMinutes min (Play All/movie)"; continue }
        $key = "len:$([int]$t.Length.TotalSeconds)|bytes:$($t.Bytes)|seg:$($t.Segments)"   # duplicates match on all three
        if ($seen.ContainsKey($key)) { $t.Note = "duplicate of title $($seen[$key])"; continue }
        $seen[$key] = $t.Id
        $candidates.Add($t)
    }

    # A compilation title is as long as a run of 2+ other candidates (within 2%), or is built from their segments.
    $list = $candidates.ToArray()
    $compilations = @()
    foreach ($t in $list) {
        $others = @($list | Where-Object { $_ -ne $t })
        $segParts = @($t.Segments -split ',' | Where-Object { $_ })
        if ($segParts.Count -ge 2) {
            $otherSegs = @($others | ForEach-Object { $_.Segments })
            if (@($segParts | Where-Object { $otherSegs -notcontains $_ }).Count -eq 0) { $compilations += $t; continue }
        }
        $target = $t.Length.TotalSeconds
        for ($i = 0; $i -lt $others.Count -and $compilations -notcontains $t; $i++) {
            $sum = 0.0
            for ($j = $i; $j -lt $others.Count; $j++) {
                $sum += $others[$j].Length.TotalSeconds
                if ($j -gt $i -and [math]::Abs($sum - $target) -le 0.02 * $target) { $compilations += $t; break }
                if ($sum -gt $target * 1.02) { break }
            }
        }
    }
    foreach ($t in $compilations) { $t.Note = 'same as several episodes together (Play All)'; [void]$candidates.Remove($t) }
    foreach ($t in $candidates) { $t.Rip = $true; $t.Note = 'episode' }
    return $candidates.ToArray()   # callers wrap in @() so 0 or 1 results are still an array
}

function Select-MainFeature {
    <#
        Marks and returns the main feature (longest non-duplicate title of at least MinMinutes),
        or $null when several different titles are within DecoyWindowSeconds of the longest
        (copy-protection decoys) or nothing is long enough. Notes on each title say why.
    #>
    param($Titles, [int]$MinMinutes = 45, [int]$DecoyWindowSeconds = 120)
    $candidates = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($t in $Titles) {
        if ($null -eq $t.Length) { $t.Note = 'unknown length'; continue }
        if ($t.Length.TotalMinutes -lt $MinMinutes) { $t.Note = "under $MinMinutes min (extra)"; continue }
        $key = "len:$([int]$t.Length.TotalSeconds)|bytes:$($t.Bytes)|seg:$($t.Segments)"   # duplicates match on all three
        if ($seen.ContainsKey($key)) { $t.Note = "duplicate of title $($seen[$key])"; continue }
        $seen[$key] = $t.Id
        $candidates.Add($t)
    }
    if ($candidates.Count -eq 0) { return $null }

    $list = $candidates.ToArray()
    $longest = $list | Sort-Object { $_.Length.TotalSeconds } -Descending | Select-Object -First 1
    $close = @($list | Where-Object { $longest.Length.TotalSeconds - $_.Length.TotalSeconds -le $DecoyWindowSeconds })
    foreach ($t in $list) { if ($close -notcontains $t) { $t.Note = 'shorter (other cut or bonus feature)' } }
    if ($close.Count -gt 1) {
        foreach ($t in $close) { $t.Note = 'possible main feature: too close to call' }
        return $null
    }
    $longest.Rip = $true
    $longest.Note = 'main feature'
    return $longest
}

function Get-DiscKind {
    <#
        Suggests 'TV' or 'Movie' from the title layout. TV: 2+ episode titles and no long title
        except a Play All. Movie: a long main title. $null if neither fits.
    #>
    param($Titles, [int]$EpisodeMinMinutes = 5, [int]$EpisodeMaxMinutes = 75)
    $episodes = @(Select-EpisodeTitles -Titles $Titles -MinMinutes $EpisodeMinMinutes -MaxMinutes $EpisodeMaxMinutes)
    $episodeSeconds = ($episodes | ForEach-Object { $_.Length.TotalSeconds } | Measure-Object -Sum).Sum
    $long = @($Titles | Where-Object { $_.Length -and $_.Length.TotalMinutes -gt $EpisodeMaxMinutes })
    Reset-TitleSelection $Titles

    if ($episodes.Count -ge 2) {
        # Long titles on a TV disc are Play All compilations: no longer than the episodes combined.
        $notPlayAll = @($long | Where-Object { $_.Length.TotalSeconds -gt 1.05 * $episodeSeconds })
        if ($notPlayAll.Count -eq 0) { return 'TV' }
    }
    if ($long.Count -gt 0) { return 'Movie' }
    if ($episodes.Count -ge 1) { return 'TV' }
    return $null
}

function Invoke-TitleRip {
    <# Rips one disc title into OutDir with a progress bar; returns the .mkv file. #>
    param([string]$MakeMkv, [int]$DriveIndex, $Title, [string]$OutDir, [string]$Label)
    New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
    $messages = New-Object System.Collections.Generic.List[string]
    & $MakeMkv -r --noscan --progress=-same mkv "disc:$DriveIndex" $Title.Id $OutDir | ForEach-Object {
        if ($_ -match '^PRGV:\d+,(\d+),(\d+)$' -and [long]$Matches[2] -gt 0) {
            $pct = [math]::Min(100, [int](100 * [long]$Matches[1] / [long]$Matches[2]))
            Write-Progress -Activity "Ripping $Label" -Status "Disc title $($Title.Id): $pct%" -PercentComplete $pct
        } elseif ($_ -like 'MSG:*') {
            $messages.Add($_)
        }
    }
    $exit = $LASTEXITCODE
    Write-Progress -Activity "Ripping $Label" -Completed
    $file = Get-ChildItem -LiteralPath $OutDir -File -Filter '*.mkv' | Sort-Object Length -Descending | Select-Object -First 1
    if ($exit -ne 0 -or -not $file -or $file.Length -eq 0) {
        throw "Ripping disc title $($Title.Id) failed (exit code $exit):`n  " + ((Get-MakeMkvMessages $messages | Select-Object -Last 5) -join "`n  ")
    }
    return $file
}

#endregion

#region Plans -----------------------------------------------------------------

function New-EpisodePlan {
    <# One row per source item: S01E07 code, target file name/path. Items need Length, Bytes, Extension, Label. #>
    param($Items, [string]$ShowFolder, [int]$Season, [int]$StartEpisode, [string]$TargetDir)
    $items = @($Items)
    $last = $StartEpisode + $items.Count - 1
    if ($last -gt 999) { throw 'Episode numbers would exceed 999.' }
    $digits = if ($last -gt 99) { 3 } else { 2 }
    for ($i = 0; $i -lt $items.Count; $i++) {
        $src = $items[$i]
        $code = 'S{0:D2}E{1}' -f $Season, ($StartEpisode + $i).ToString().PadLeft($digits, '0')
        $name = "$ShowFolder $code$($src.Extension)"
        [pscustomobject]@{
            Episode    = $code
            Length     = Format-Length $src.Length
            SizeGB     = [math]::Round($src.Bytes / 1GB, 2)
            Source     = $src.Label
            Target     = $name
            TargetPath = Join-Path $TargetDir $name
            Item       = $src
        }
    }
}

function Assert-FreeSpace {
    param([string]$Path, [long]$Bytes)
    if ($Bytes -le 0) { return }
    $root = [IO.Path]::GetPathRoot([IO.Path]::GetFullPath($Path))
    $free = (New-Object IO.DriveInfo $root).AvailableFreeSpace
    if ($free -lt $Bytes * 1.1) {
        throw ('Not enough free space on {0}: need about {1:N1} GB, {2:N1} GB free.' -f $root, ($Bytes / 1GB), ($free / 1GB))
    }
}

function Invoke-RipPlan {
    <#
        Rips each plan row's disc title (row.Item.Title) into a temporary folder under StagingRoot,
        then moves every file to row.TargetPath and deletes the temporary folder.
        If a rip fails, nothing is moved and the partial rips are deleted. If a move fails,
        the unmoved rips are kept and their folder is reported.
    #>
    param([string]$MakeMkv, [int]$DriveIndex, $Plan, [string]$StagingRoot)
    $Plan = @($Plan)
    New-Item -ItemType Directory -Force -Path $StagingRoot | Out-Null
    $staging = Join-Path $StagingRoot ('.rip-{0:yyyyMMdd-HHmmss}' -f (Get-Date))
    $phase = 'rip'
    try {
        $ripped = @{}
        for ($i = 0; $i -lt $Plan.Count; $i++) {
            $row = $Plan[$i]
            $label = if ($row.PSObject.Properties['Episode']) { $row.Episode } else { $row.Target }
            Write-Host ('[{0}/{1}] Ripping disc title {2} as {3}...' -f ($i + 1), $Plan.Count, $row.Item.Title.Id, $label)
            $ripped[$i] = Invoke-TitleRip -MakeMkv $MakeMkv -DriveIndex $DriveIndex -Title $row.Item.Title -OutDir (Join-Path $staging "t$($row.Item.Title.Id)") -Label $label
        }
        $phase = 'move'
        for ($i = 0; $i -lt $Plan.Count; $i++) {
            New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Plan[$i].TargetPath) | Out-Null
            Move-Item -LiteralPath $ripped[$i].FullName -Destination $Plan[$i].TargetPath
        }
        $phase = 'done'
    }
    finally {
        if ($phase -eq 'move') {
            Write-Warning "Moving files failed partway. Ripped files not yet moved are in: $staging"
        } elseif (Test-Path -LiteralPath $staging) {
            Remove-Item -LiteralPath $staging -Recurse -Force
        }
    }
}

#endregion

#region Library lookups -------------------------------------------------------

function Find-ShowFolder {
    <#
        Finds existing folders for a show (named "Show" or "Show (Year)") under each search root.
        Returns objects with Path, FolderName and Year, most recently changed first.
    #>
    param([Parameter(Mandatory)][string]$ShowName, [string[]]$SearchRoots)
    $safe = Get-SafeName $ShowName
    $pattern = '^' + [regex]::Escape($safe) + '(?: \((\d{4})\))?$'
    $found = foreach ($root in $SearchRoots) {
        if (-not (Test-Path -LiteralPath $root -PathType Container)) { continue }
        Get-ChildItem -LiteralPath $root -Directory | Where-Object { $_.Name -match $pattern } | ForEach-Object {
            $year = if ($_.Name -match $pattern -and $Matches[1]) { [int]$Matches[1] } else { $null }
            [pscustomobject]@{ Path = $_.FullName; FolderName = $_.Name; Year = $year; Root = $root; Changed = $_.LastWriteTime }
        }
    }
    return @($found | Sort-Object Changed -Descending)
}

function Get-ExistingEpisodes {
    <# Episode numbers already present for a show/season across the given show folders. #>
    param($ShowFolders, [int]$Season)
    $regex = '(?i)S0*' + $Season + 'E(\d{1,3})'
    $numbers = foreach ($folder in @($ShowFolders)) {
        Get-ChildItem -LiteralPath $folder.Path -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object { $script:VideoExtensions -contains $_.Extension.ToLowerInvariant() } |
            ForEach-Object { foreach ($m in [regex]::Matches($_.Name, $regex)) { [int]$m.Groups[1].Value } }
    }
    return @($numbers | Sort-Object -Unique)
}

function Format-EpisodeRanges {
    <# 1,2,3,5,6 -> "E01-E03, E05-E06" #>
    param([int[]]$Numbers)
    $parts = @(); $start = $null; $prev = $null
    foreach ($n in ($Numbers | Sort-Object -Unique)) {
        if ($null -eq $start) { $start = $n }
        elseif ($n -ne $prev + 1) { $parts += $(if ($start -eq $prev) { 'E{0:D2}' -f $start } else { 'E{0:D2}-E{1:D2}' -f $start, $prev }); $start = $n }
        $prev = $n
    }
    if ($null -ne $start) { $parts += $(if ($start -eq $prev) { 'E{0:D2}' -f $start } else { 'E{0:D2}-E{1:D2}' -f $start, $prev }) }
    return $parts -join ', '
}

function Get-NextEpisode {
    <# Suggested starting episode: one after the highest episode already present for this show/season, else 1. #>
    param([Parameter(Mandatory)][string]$ShowName, [int]$Season, [string[]]$SearchRoots)
    $folders = @(Find-ShowFolder -ShowName $ShowName -SearchRoots $SearchRoots)
    $have = @(Get-ExistingEpisodes -ShowFolders $folders -Season $Season)
    $next = 1
    foreach ($n in $have) { if ($n -ge $next) { $next = $n + 1 } }
    $where = @($folders | Where-Object { @(Get-ExistingEpisodes -ShowFolders $_ -Season $Season).Count -gt 0 } | ForEach-Object { $_.Path })
    return [pscustomobject]@{ Next = $next; Existing = $have; Where = $where }
}

#endregion

Export-ModuleMember -Function *
