#Requires -Version 5.1
<#
.SYNOPSIS
    Rips a movie from a disc (or takes an already-ripped file), names it the way Jellyfin expects,
    "Movie Name (Year)\Movie Name (Year).mkv", and drops it in the inbox C:\Media\raw\Movies.
    For the interactive version that asks the questions for you, use .\Rip-Disc.ps1.

.DESCRIPTION
    Disc mode (-Rip): reads the disc with MakeMKV's command-line tool (makemkvcon), picks the
    main feature (the longest title, ignoring duplicates and extras), shows the plan and asks once.
    It rips into a temporary folder in the inbox, moves the movie into place and deletes the
    temporary folder, so only one copy remains.

    If the disc has several different titles of about the same length (copy-protection decoys on
    some Blu-rays), the script stops and lists them instead of guessing; choose one with -Title.

    File mode (-SourceFile): takes a video file you already ripped and moves it into place renamed.
    Existing files are never overwritten. Moving the movie into Movies or Nugget Movies is up to you.

.EXAMPLE
    .\Import-Movie.ps1 -Rip -Name "Finding Nemo" -Year 2003

.EXAMPLE
    # No arguments: reads the disc and suggests a name from its label. Enter accepts, I to type a different one.
    .\Import-Movie.ps1

.EXAMPLE
    # Choose the disc title yourself (title numbers come from the preview table)
    .\Import-Movie.ps1 -Rip -Name "Heat" -Year 1995 -Title 3

.EXAMPLE
    # Preview only: read the disc and show the plan, rip and change nothing
    .\Import-Movie.ps1 -Rip -Name "Heat" -Year 1995 -WhatIf

.EXAMPLE
    .\Import-Movie.ps1 -SourceFile C:\Rips\HEAT_t00.mkv -Name "Heat" -Year 1995
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium', DefaultParameterSetName = 'Disc')]
param(
    # Optional: reading the disc is the default whenever -SourceFile isn't given.
    [Parameter(ParameterSetName = 'Disc')]
    [switch]$Rip,

    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(0, 15)]
    [int]$Drive = 0,

    # Disc title number to rip. Overrides the automatic pick.
    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(0, 999)]
    [Nullable[int]]$Title,

    # Titles shorter than this aren't considered the main feature.
    [Parameter(ParameterSetName = 'Disc')]
    [ValidateRange(1, 600)]
    [int]$MinMinutes = 45,

    [Parameter(ParameterSetName = 'Disc')]
    [string]$MakeMkvPath,

    [Parameter(Mandatory = $true, ParameterSetName = 'File')]
    [string]$SourceFile,

    [Parameter(ParameterSetName = 'File')]
    [switch]$Copy,

    # Leave out to get a suggestion (from the disc label or file name): Enter accepts, I to type your own.
    [ValidateNotNullOrEmpty()]
    [string]$Name,

    # Strongly recommended: helps Jellyfin match the right movie (remakes share names).
    [ValidateRange(1880, 2100)]
    [int]$Year,

    # Inbox: the movie goes to <MediaRoot>\Movies\<Name (Year)>\.
    [string]$MediaRoot = 'C:\Media\raw',

    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$fromDisc = $PSCmdlet.ParameterSetName -eq 'Disc'
Import-Module (Join-Path $PSScriptRoot 'DiscTools.psm1') -Force

if ($fromDisc) {
    $makeMkv = Find-MakeMkvCon $MakeMkvPath
    $disc = Get-DiscInfo -MakeMkv $makeMkv -DriveIndex $Drive
    $chosen = Select-MainFeature -Titles $disc.Titles -MinMinutes $MinMinutes
    if ($null -ne $Title) {
        foreach ($t in $disc.Titles) { $t.Rip = $false; if ($t.Note -eq 'main feature') { $t.Note = '' } }
        $chosen = $disc.Titles | Where-Object Id -eq $Title
        if (-not $chosen) { throw "Disc has no title $Title. Titles on this disc: $(($disc.Titles.Id) -join ', ')" }
        $chosen.Rip = $true; $chosen.Note = 'chosen with -Title'
    }

    Write-Host ''
    Write-Host "Disc reads: $($disc.Label)" -ForegroundColor Cyan
    $disc.Titles | Format-Table @{ n = 'Title'; e = { $_.Id } }, @{ n = 'Length'; e = { Format-Length $_.Length } }, Size, Chapters,
        @{ n = 'Rip'; e = { if ($_.Rip) { 'yes' } else { '' } } }, Note -AutoSize | Out-String | Write-Host

    if (-not $chosen) {
        $close = @($disc.Titles | Where-Object Note -like 'possible main feature*')
        if ($close.Count -gt 1) {
            throw ("Several different titles could be the movie: $(($close.Id) -join ', '). This is usually copy protection, and only one plays " +
                   "in the right order. Open the disc in the MakeMKV app (or search '<movie> Blu-ray playlist') to find the right one, then re-run with -Title <number>.")
        }
        throw "No title of $MinMinutes minutes or longer on this disc. Pick one yourself with -Title, or lower -MinMinutes."
    }
    $length = $chosen.Length; $bytes = $chosen.Bytes; $sourceLabel = "disc title $($chosen.Id)"; $extension = '.mkv'
    $suggestion = (ConvertFrom-DiscLabel $disc.Label).Name
    if (-not $suggestion -and $disc.Name) { $suggestion = (ConvertFrom-DiscLabel $disc.Name).Name }
} else {
    if (-not (Test-Path -LiteralPath $SourceFile -PathType Leaf)) { throw "File not found: $SourceFile" }
    $file = Get-Item -LiteralPath $SourceFile
    $extension = $file.Extension.ToLowerInvariant()
    if ((Get-VideoExtensions) -notcontains $extension) { throw "Not a video file ($((Get-VideoExtensions) -join ', ')): $SourceFile" }
    $length = Get-VideoLength $file; $bytes = $file.Length; $sourceLabel = $file.Name
    $suggestion = Get-NameFromFileName $file.Name
}

if (-not $Name) {
    if ($Force) {
        # -Force means no questions: take the suggestion if there is one.
        if (-not $suggestion) { throw 'No -Name given and no name could be suggested. Pass -Name.' }
        $Name = $suggestion
        Write-Host "Using suggested name: $Name"
    } else {
        $Name = Read-SuggestedName -Suggestion $suggestion -What 'movie name'
    }
}

if (-not $Year) { Write-Warning 'No -Year given. Adding the year helps Jellyfin pick the right movie, e.g. -Year 2003.' }
$movieName = Get-SafeName $Name
if ($Year) { $movieName = "$movieName ($Year)" }
$targetDir = Join-Path (Join-Path $MediaRoot 'Movies') $movieName

$targetPath = Join-Path $targetDir "$movieName$extension"
Write-Host "Destination: $targetDir" -ForegroundColor Cyan
[pscustomobject]@{ Length = (Format-Length $length); SizeGB = [math]::Round($bytes / 1GB, 2); Source = $sourceLabel; Target = "$movieName$extension" } |
    Format-Table -AutoSize | Out-String | Write-Host

$existing = @(Get-ChildItem -LiteralPath $targetDir -File -ErrorAction SilentlyContinue |
    Where-Object { (Get-VideoExtensions) -contains $_.Extension.ToLowerInvariant() })
if ($existing.Count -gt 0) {
    throw "This movie already has a video file, nothing was changed:`n  " + (($existing.FullName) -join "`n  ")
}
if ($fromDisc) { Assert-FreeSpace -Path $MediaRoot -Bytes $bytes }

$verb = if ($fromDisc) { 'Rip' } elseif ($Copy) { 'Copy' } else { 'Move' }
if (-not $WhatIfPreference -and -not $Force) {
    if (-not $PSCmdlet.ShouldContinue("$verb '$sourceLabel' to '$targetPath'?", 'Import movie')) {
        Write-Host 'Cancelled. Nothing was changed.'
        return
    }
}
if (-not $PSCmdlet.ShouldProcess("$sourceLabel -> $targetPath", $verb)) { return }

if ($fromDisc) {
    $plan = @([pscustomobject]@{ Target = "$movieName.mkv"; TargetPath = $targetPath; Item = [pscustomobject]@{ Title = $chosen; Bytes = $bytes } })
    Invoke-RipPlan -MakeMkv $makeMkv -DriveIndex $Drive -Plan $plan -StagingRoot $MediaRoot
    Write-Host "Ripped: $targetPath" -ForegroundColor Green
} else {
    New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
    if ($Copy) { Copy-Item -LiteralPath $file.FullName -Destination $targetPath }
    else { Move-Item -LiteralPath $file.FullName -Destination $targetPath }
    Write-Host "$verb completed: $targetPath" -ForegroundColor Green
}
Write-Host 'Move the movie from the inbox into Movies or Nugget Movies, then in Jellyfin: Dashboard -> Libraries -> Scan All Libraries.' -ForegroundColor Green
