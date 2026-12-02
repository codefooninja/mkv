#Requires -Version 5.1
<#
.SYNOPSIS
    Rips TV episodes from a disc (or takes already-ripped files), renames them into Jellyfin's
    "Show (Year)\Season 01\Show (Year) S01E01.mkv" layout, and drops them in the inbox C:\Media\raw\TV.
    For the interactive version that asks the questions for you, use .\Rip-Disc.ps1.

.DESCRIPTION
    Disc mode (-Rip): reads the disc with MakeMKV's command-line tool (makemkvcon), picks the
    episode-length titles (skipping menus/extras, duplicate titles and "Play All" titles),
    shows the plan, and asks once. It rips into a temporary folder in the inbox, moves the
    renamed episodes into place and deletes the temporary folder, so only one copy remains.

    Folder mode (-SourcePath): takes video files already ripped into a folder, in natural name
    order (title_t2 before title_t10), and moves them into place renamed.

    Episodes are numbered from -StartEpisode upward. Without it you are asked, with a suggestion
    that continues after the episodes you already have in the inbox, Shows or Nugget Shows (or 1
    if there are none): Enter accepts, I to type a different number. Existing files are never overwritten.
    Moving the show from the inbox into Shows or Nugget Shows is up to you.

.EXAMPLE
    # No arguments: reads the disc and suggests the show name and season from its label
    .\Import-Episodes.ps1

.EXAMPLE
    .\Import-Episodes.ps1 -ShowName "Bluey" -Year 2018 -Season 1

.EXAMPLE
    # Disc 2 of the same season continues at episode 7
    .\Import-Episodes.ps1 -Rip -ShowName "Bluey" -Year 2018 -Season 1 -StartEpisode 7

.EXAMPLE
    # Choose the disc titles yourself, in episode order (title numbers come from the preview table)
    .\Import-Episodes.ps1 -Rip -ShowName "Show" -Season 1 -Titles 3,1,2

.EXAMPLE
    # Preview only: read the disc and show the plan, rip and change nothing
    .\Import-Episodes.ps1 -Rip -ShowName "Show" -Season 1 -WhatIf

.EXAMPLE
    # Files already ripped into a folder; file 3 is really episode 1, then file 1, then file 2
    .\Import-Episodes.ps1 -SourcePath C:\Rips\Show-D1 -ShowName "Show" -Season 1 -Order 3,1,2
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium', DefaultParameterSetName = 'Disc')]
param(
    # Optional: reading the disc is the default whenever -SourcePath isn't given.
    [Parameter(ParameterSetName = 'Disc')]
    [switch]$Rip,

    # MakeMKV drive number (0 = first disc drive).
    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(0, 15)]
    [int]$Drive = 0,

    # Disc title numbers to rip, in episode order. Overrides the automatic pick.
    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(0, 999)]
    [int[]]$Titles,

    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(1, 600)]
    [int]$MinMinutes = 5,

    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(1, 600)]
    [int]$MaxMinutes = 75,

    # Full path to makemkvcon64.exe if it isn't on PATH.
    [Parameter(ParameterSetName = 'Disc')]
    [string]$MakeMkvPath,

    [Parameter(Mandatory = $true, ParameterSetName = 'Folder')]
    [string]$SourcePath,

    # 1-based positions of the source files as listed, in episode order.
    [Parameter(ParameterSetName = 'Folder')]
    [int[]]$Order,

    # Copy instead of move (keeps the original rips).
    [Parameter(ParameterSetName = 'Folder')]
    [switch]$Copy,

    # Leave out to get a suggestion (from the disc label or folder name): Enter accepts, I to type your own.
    [ValidateNotNullOrEmpty()]
    [string]$ShowName,

    [ValidateRange(1880, 2100)]
    [int]$Year,

    # Leave out to get a suggestion from the disc label (e.g. "Season 1"), or to be asked.
    [ValidateRange(0, 99)]          # 0 = Specials
    [Nullable[int]]$Season,

    # Leave out to be asked. The suggestion continues after episodes you already have
    # (in the inbox, Shows or Nugget Shows), or 1 if there are none.
    [ValidateRange(1, 999)]
    [int]$StartEpisode,

    # Inbox: episodes go to <MediaRoot>\TV\<Show>\Season NN.
    [string]$MediaRoot = 'C:\Media\raw',

    # Where Shows and Nugget Shows live; searched for episodes you already have.
    [string]$LibraryRoot = 'C:\Media',

    # Skip the confirmation prompt.
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$fromDisc = $PSCmdlet.ParameterSetName -eq 'Disc'
Import-Module (Join-Path $PSScriptRoot 'DiscTools.psm1') -Force

if ($fromDisc) {
    $makeMkv = Find-MakeMkvCon $MakeMkvPath
    $disc = Get-DiscInfo -MakeMkv $makeMkv -DriveIndex $Drive
    $selected = @(Select-EpisodeTitles -Titles $disc.Titles -MinMinutes $MinMinutes -MaxMinutes $MaxMinutes)

    if ($Titles) {
        $dupe = $Titles | Group-Object | Where-Object Count -gt 1 | Select-Object -First 1
        if ($dupe) { throw "-Titles lists title $($dupe.Name) more than once." }
        Reset-TitleSelection $disc.Titles
        $selected = @(foreach ($id in $Titles) {
            $t = $disc.Titles | Where-Object Id -eq $id
            if (-not $t) { throw "Disc has no title $id. Titles on this disc: $(($disc.Titles.Id) -join ', ')" }
            $t.Rip = $true; $t.Note = 'chosen with -Titles'; $t
        })
    }

    Write-Host ''
    Write-Host "Disc reads: $($disc.Label)" -ForegroundColor Cyan
    $disc.Titles | Format-Table @{ n = 'Title'; e = { $_.Id } }, @{ n = 'Length'; e = { Format-Length $_.Length } }, Size, Chapters,
        @{ n = 'Rip'; e = { if ($_.Rip) { 'yes' } else { '' } } }, Note -AutoSize | Out-String | Write-Host

    if ($selected.Count -eq 0) {
        throw 'No episode-length titles found. Pick them yourself with -Titles (e.g. -Titles 1,2,3), or adjust -MinMinutes / -MaxMinutes.'
    }
    $items = foreach ($t in $selected) { [pscustomobject]@{ Label = "disc title $($t.Id)"; Length = $t.Length; Bytes = $t.Bytes; Extension = '.mkv'; Title = $t } }
    $guess = ConvertFrom-DiscLabel $disc.Label
    if (-not $guess.Name -and $disc.Name) { $guess = ConvertFrom-DiscLabel $disc.Name }
} else {
    if (-not (Test-Path -LiteralPath $SourcePath -PathType Container)) { throw "Source folder not found: $SourcePath" }
    $files = @(Get-ChildItem -LiteralPath $SourcePath -File |
        Where-Object { (Get-VideoExtensions) -contains $_.Extension.ToLowerInvariant() } |
        Sort-Object { [regex]::Replace($_.Name, '\d+', { $args[0].Value.PadLeft(10, '0') }) })
    if ($files.Count -eq 0) { throw "No video files ($((Get-VideoExtensions) -join ', ')) found in $SourcePath" }

    if ($Order) {
        if ($Order.Count -ne $files.Count -or (Compare-Object ($Order | Sort-Object) (1..$files.Count))) {
            throw "-Order must list each position 1..$($files.Count) exactly once (got: $($Order -join ','))."
        }
        $files = @($Order | ForEach-Object { $files[$_ - 1] })
    }
    $items = foreach ($f in $files) {
        [pscustomobject]@{ Label = $f.Name; Length = (Get-VideoLength $f); Bytes = $f.Length; Extension = $f.Extension.ToLowerInvariant(); File = $f }
    }
    $guess = ConvertFrom-DiscLabel (Split-Path -Leaf ((Resolve-Path -LiteralPath $SourcePath).ProviderPath.TrimEnd('\')))
}

# Fill in anything not given on the command line from the label / folder name, asking unless -Force.
if (-not $ShowName) {
    if ($Force) {
        if (-not $guess.Name) { throw 'No -ShowName given and no name could be suggested. Pass -ShowName.' }
        $ShowName = $guess.Name
        Write-Host "Using suggested show name: $ShowName"
    } else {
        $ShowName = Read-SuggestedName -Suggestion $guess.Name -What 'show name'
    }
}
if ($null -eq $Season) {
    if ($Force) {
        if ($null -eq $guess.Season) { throw 'No -Season given and the label has no season in it. Pass -Season.' }
        $Season = $guess.Season
        Write-Host "Using season from the label: $Season"
    } else {
        $Season = Read-SuggestedNumber -Suggestion $guess.Season -What 'season' -Min 0 -Max 99
    }
}

if (-not $StartEpisode) {
    $showRoots = (Join-Path $MediaRoot 'TV'), (Join-Path $LibraryRoot 'Shows'), (Join-Path $LibraryRoot 'Nugget Shows')
    $found = Get-NextEpisode -ShowName $ShowName -Season $Season -SearchRoots $showRoots
    if ($found.Existing.Count -gt 0) {
        Write-Host ("You already have season {0}: {1} (in {2})" -f $Season, (Format-EpisodeRanges $found.Existing), ($found.Where -join ', '))
    }
    if ($Force) {
        $StartEpisode = $found.Next
        Write-Host "Starting at episode $StartEpisode"
    } else {
        $StartEpisode = Read-SuggestedNumber -Suggestion $found.Next -What 'starting episode' -Min 1 -Max 999
    }
}

$showFolder = Get-SafeName $ShowName
if ($Year) { $showFolder = "$showFolder ($Year)" }
$targetDir = Join-Path (Join-Path (Join-Path $MediaRoot 'TV') $showFolder) ('Season {0:D2}' -f $Season)

$plan = @(New-EpisodePlan -Items $items -ShowFolder $showFolder -Season $Season -StartEpisode $StartEpisode -TargetDir $targetDir)

Write-Host "Destination: $targetDir" -ForegroundColor Cyan
$plan | Format-Table Episode, Length, SizeGB, Source, Target -AutoSize | Out-String | Write-Host
Write-Host 'Check the order against the episode list (e.g. themoviedb.org) before continuing.' -ForegroundColor Yellow

$conflicts = @($plan | Where-Object { Test-Path -LiteralPath $_.TargetPath })
if ($conflicts.Count -gt 0) {
    throw "These episodes already exist, nothing was changed:`n  " + (($conflicts.TargetPath) -join "`n  ")
}
if ($fromDisc) {
    $bytes = [long]0; foreach ($row in $plan) { $bytes += $row.Item.Bytes }
    Assert-FreeSpace -Path $MediaRoot -Bytes $bytes
}

$verb = if ($fromDisc) { 'Rip' } elseif ($Copy) { 'Copy' } else { 'Move' }
if (-not $WhatIfPreference -and -not $Force) {
    if (-not $PSCmdlet.ShouldContinue("$verb $($plan.Count) episode(s) into '$targetDir'?", 'Import episodes')) {
        Write-Host 'Cancelled. Nothing was changed.'
        return
    }
}

if ($fromDisc) {
    if (-not $PSCmdlet.ShouldProcess("$($plan.Count) disc title(s) -> $targetDir", 'Rip and import')) { return }
    Invoke-RipPlan -MakeMkv $makeMkv -DriveIndex $Drive -Plan $plan -StagingRoot $MediaRoot
    Write-Host "Ripped $($plan.Count) episode(s) into $targetDir" -ForegroundColor Green
} else {
    if ($PSCmdlet.ShouldProcess($targetDir, 'Create folder')) { New-Item -ItemType Directory -Force -Path $targetDir | Out-Null }
    $done = 0
    foreach ($row in $plan) {
        if ($PSCmdlet.ShouldProcess("$($row.Source) -> $($row.TargetPath)", $verb)) {
            if ($Copy) { Copy-Item -LiteralPath $row.Item.File.FullName -Destination $row.TargetPath }
            else { Move-Item -LiteralPath $row.Item.File.FullName -Destination $row.TargetPath }
            $done++
        }
    }
    if ($WhatIfPreference) { return }
    Write-Host "$verb completed for $done file(s) into $targetDir" -ForegroundColor Green
}
Write-Host 'Move the show from the inbox into Shows or Nugget Shows, then in Jellyfin: Dashboard -> Libraries -> Scan All Libraries.' -ForegroundColor Green
