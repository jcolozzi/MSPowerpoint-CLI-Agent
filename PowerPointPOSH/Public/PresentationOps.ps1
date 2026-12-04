# Public/PresentationOps.ps1 — Presentation lifecycle: open, new, save, close, info, copy, convert, repair

function Open-PowerPointPresentation {
    <#
    .SYNOPSIS
        Open a PowerPoint presentation and establish a COM session.
    .PARAMETER PresentationPath
        Path to the .pptx/.pptm/.ppt file.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Open-PowerPointPresentation -PresentationPath "C:\deck.pptx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$PresentationPath,
        [switch]$ReadOnly,
        [switch]$EnableMacros,
        [switch]$AsJson
    )

    $PresentationPath = [System.IO.Path]::GetFullPath($PresentationPath)
    $app  = Connect-PowerPointPresentation -PresentationPath $PresentationPath -ReadOnly:$ReadOnly -EnableMacros:$EnableMacros
    $pres = Get-PowerPointPresentationObject -PresentationPath $PresentationPath

    $activeSlide = $null
    try { $activeSlide = $app.ActiveWindow.View.Slide.SlideIndex } catch {}

    $result = [ordered]@{
        status      = 'ok'
        name        = $pres.Name
        path        = $pres.FullName
        slideCount  = $pres.Slides.Count
        slideWidth  = $pres.PageSetup.SlideWidth
        slideHeight = $pres.PageSetup.SlideHeight
        activeSlide = $activeSlide
        readOnly    = [bool]$pres.ReadOnly
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function New-PowerPointPresentation {
    <#
    .SYNOPSIS
        Create a new blank PowerPoint presentation at the specified path.
    .PARAMETER PresentationPath
        Full path for the new presentation file.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-PowerPointPresentation -PresentationPath "C:\decks\new.pptx"
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$PresentationPath,
        [switch]$AsJson
    )

    $resolved = [System.IO.Path]::GetFullPath($PresentationPath)
    if (Test-Path -LiteralPath $resolved) {
        throw "File already exists: $resolved"
    }

    $dir = [System.IO.Path]::GetDirectoryName($resolved)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    # Launch PowerPoint if needed
    Initialize-PowerPointSessionApp

    $app  = $script:PowerPointSession.App
    $pres = $app.Presentations.Add()

    # Determine file format from extension
    $ext = [System.IO.Path]::GetExtension($resolved).ToLower().TrimStart('.')
    $fmt = if ($script:PPT_FILE_FORMAT.ContainsKey($ext)) {
        $script:PPT_FILE_FORMAT[$ext]
    } else {
        $script:PPT_FILE_FORMAT['pptx']
    }

    $pres.SaveAs($resolved, $fmt)
    $script:PowerPointSession.PresentationPath = $resolved
    [void]$script:PowerPointSession.OwnedPaths.Add($resolved)

    $result = [ordered]@{
        status     = 'ok'
        path       = $pres.FullName
        slideCount = $pres.Slides.Count
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function Save-PowerPointPresentation {
    <#
    .SYNOPSIS
        Save the current presentation.
    .PARAMETER PresentationPath
        Path to presentation. Falls back to current session presentation.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Save-PowerPointPresentation -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$PresentationPath,
        [switch]$AsJson
    )

    $PresentationPath = Resolve-SessionPresentationPath -PresentationPath $PresentationPath -CallerName 'Save-PowerPointPresentation'
    $app  = Connect-PowerPointPresentation -PresentationPath $PresentationPath
    $pres = Get-PowerPointPresentationObject -PresentationPath $PresentationPath

    $pres.Save()

    $lastSaved = $null
    try { $lastSaved = $pres.BuiltInDocumentProperties('Last Save Time').Value.ToString('o') } catch {}

    $result = [ordered]@{
        status    = 'ok'
        path      = $pres.FullName
        lastSaved = $lastSaved
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function Close-PowerPointPresentation {
    <#
    .SYNOPSIS
        Close the presentation this session is working on, if this session opened it. With -QuitApp, close every
        presentation this session opened and release PowerPoint.
    .DESCRIPTION
        Refuses to discard unsaved changes in owned presentations unless -Save or -Discard is specified.
        Presentations not opened by this session are never touched.
    .PARAMETER Save
        Save each presentation this session closes first.
    .PARAMETER Discard
        Close presentations with unsaved changes without saving.
    .PARAMETER QuitApp
        Release the COM object after closing. PowerPoint itself is quit only when this session launched it.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Close-PowerPointPresentation -Save -QuitApp
    .EXAMPLE
        Close-PowerPointPresentation -Discard
    #>
    [CmdletBinding()]
    param(
        [switch]$Save,
        [switch]$Discard,
        [switch]$QuitApp,
        [switch]$AsJson
    )

    $quitDone = $false
    if ($null -ne $script:PowerPointSession.App) {
        $app = $script:PowerPointSession.App

        $pathsToClose = if ($QuitApp) {
            @($script:PowerPointSession.OwnedPaths)
        } elseif ($script:PowerPointSession.PresentationPath -and $script:PowerPointSession.OwnedPaths.Contains($script:PowerPointSession.PresentationPath)) {
            @($script:PowerPointSession.PresentationPath)
        } else {
            @()
        }

        if (-not $Save -and -not $Discard) {
            foreach ($path in $pathsToClose) {
                $pres = Find-OpenPresentation -App $app -Path $path
                if ($null -ne $pres -and -not [bool]$pres.Saved) {
                    throw "Unsaved changes in '$path'. Call Save-PowerPointPresentation first, or pass -Save or -Discard to Close-PowerPointPresentation."
                }
            }
        }

        foreach ($path in $pathsToClose) {
            Close-OwnedPresentation -App $app -Path $path -Save:$Save
        }
        $script:PowerPointSession.PresentationPath = $null

        if ($QuitApp) {
            # Quit PowerPoint only when this session launched it; an adopted instance belongs to the user.
            if ($script:PowerPointSession.OwnsApp) {
                try { $app.DisplayAlerts = $script:PPT_ALERT_LEVEL.none } catch {}
                try { $app.Quit() } catch {}
                $quitDone = $true
            }
            elseif ($null -ne $script:PowerPointSession.PreviousAlerts) {
                try { $app.DisplayAlerts = $script:PowerPointSession.PreviousAlerts } catch {}
            }
            try {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
            } catch {}
            $app = $null
            $script:PowerPointSession.App            = $null
            $script:PowerPointSession.OwnsApp        = $false
            $script:PowerPointSession.PreviousAlerts = $null
            # PowerPoint keeps running while any COM wrapper in this process is alive, so collect them now.
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
            [System.GC]::Collect()
        }
    }

    $result = [ordered]@{
        status  = if ($quitDone) { 'closed_and_quit' } else { 'closed' }
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function Get-PowerPointPresentationInfo {
    <#
    .SYNOPSIS
        Return detailed information about the current presentation.
    .PARAMETER PresentationPath
        Path to presentation. Falls back to current session presentation.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-PowerPointPresentationInfo -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$PresentationPath,
        [switch]$AsJson
    )

    $PresentationPath = Resolve-SessionPresentationPath -PresentationPath $PresentationPath -CallerName 'Get-PowerPointPresentationInfo'
    $app  = Connect-PowerPointPresentation -PresentationPath $PresentationPath
    $pres = Get-PowerPointPresentationObject -PresentationPath $PresentationPath

    $hasVBA = $false
    try {
        $null = $pres.VBProject.VBComponents.Count
        $hasVBA = $true
    } catch {
        $hasVBA = $false
    }

    $defaultShapeInfo = $null
    try {
        $ds = $pres.DefaultShape
        $defaultShapeInfo = [ordered]@{
            fontName = $ds.TextFrame.TextRange.Font.Name
            fontSize = $ds.TextFrame.TextRange.Font.Size
            fontBold = [bool]$ds.TextFrame.TextRange.Font.Bold
        }
    } catch {}

    $result = [ordered]@{
        status       = 'ok'
        name         = $pres.Name
        fullPath     = $pres.FullName
        slideCount   = $pres.Slides.Count
        slideWidth   = $pres.PageSetup.SlideWidth
        slideHeight  = $pres.PageSetup.SlideHeight
        hasVBA       = $hasVBA
        readOnly     = [bool]$pres.ReadOnly
        saved        = [bool]$pres.Saved
        defaultShape = $defaultShapeInfo
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function Copy-PowerPointPresentation {
    <#
    .SYNOPSIS
        Save a copy of the current presentation to a new path (SaveCopyAs).
    .PARAMETER PresentationPath
        Path to presentation. Falls back to current session presentation.
    .PARAMETER DestinationPath
        Full path for the copy.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Copy-PowerPointPresentation -DestinationPath "C:\backup\deck_copy.pptx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$PresentationPath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [switch]$AsJson
    )

    $PresentationPath = Resolve-SessionPresentationPath -PresentationPath $PresentationPath -CallerName 'Copy-PowerPointPresentation'
    $app  = Connect-PowerPointPresentation -PresentationPath $PresentationPath
    $pres = Get-PowerPointPresentationObject -PresentationPath $PresentationPath

    $resolvedDest = [System.IO.Path]::GetFullPath($DestinationPath)
    $destDir = [System.IO.Path]::GetDirectoryName($resolvedDest)
    if (-not (Test-Path -LiteralPath $destDir)) {
        $null = New-Item -Path $destDir -ItemType Directory -Force
    }

    $pres.SaveCopyAs($resolvedDest)

    $result = [ordered]@{
        status      = 'ok'
        source      = $pres.FullName
        destination = $resolvedDest
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function Convert-PowerPointPresentation {
    <#
    .SYNOPSIS
        Save the presentation in a different format (SaveAs with format).
    .PARAMETER PresentationPath
        Path to presentation. Falls back to current session presentation.
    .PARAMETER DestinationPath
        Full path for the converted file.
    .PARAMETER Format
        Target format key (e.g., 'pdf', 'pptx', 'png', 'mp4'). Maps to PPT_FILE_FORMAT.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Convert-PowerPointPresentation -DestinationPath "C:\out\deck.pdf" -Format 'pdf' -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$PresentationPath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [Parameter(Mandatory)][string]$Format,
        [switch]$AsJson
    )

    $PresentationPath = Resolve-SessionPresentationPath -PresentationPath $PresentationPath -CallerName 'Convert-PowerPointPresentation'
    $app  = Connect-PowerPointPresentation -PresentationPath $PresentationPath
    $pres = Get-PowerPointPresentationObject -PresentationPath $PresentationPath

    $fmtValue = Resolve-EnumValue -Map $script:PPT_FILE_FORMAT -Key $Format

    $resolvedDest = [System.IO.Path]::GetFullPath($DestinationPath)
    $destDir = [System.IO.Path]::GetDirectoryName($resolvedDest)
    if (-not (Test-Path -LiteralPath $destDir)) {
        $null = New-Item -Path $destDir -ItemType Directory -Force
    }

    $pres.SaveAs($resolvedDest, $fmtValue)

    # Reopen the original since SaveAs changes the active presentation
    $script:PowerPointSession.PresentationPath = $null
    $null = Connect-PowerPointPresentation -PresentationPath $PresentationPath

    $result = [ordered]@{
        status      = 'ok'
        source      = $PresentationPath
        destination = $resolvedDest
        format      = $Format
    }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}

function Repair-PowerPointPresentation {
    <#
    .SYNOPSIS
        Create a timestamped backup (unless -NoBackup), then open, force-save, and close a presentation.
        Note: PowerPoint COM does not expose an Excel-style CorruptLoad enum; this performs a clean
        open-and-resave cycle. A presentation that was already open in PowerPoint is saved and left open.
    .PARAMETER PresentationPath
        Path to the presentation to repair.
    .PARAMETER NoBackup
        Skip creating a timestamped backup copy before saving.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Repair-PowerPointPresentation -PresentationPath "C:\corrupt.pptx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$PresentationPath,
        [switch]$NoBackup,
        [switch]$AsJson
    )

    $PresentationPath = [System.IO.Path]::GetFullPath($PresentationPath)
    if (-not (Test-Path -LiteralPath $PresentationPath -PathType Leaf)) {
        throw "Presentation file not found: $PresentationPath"
    }

    $backupPath = $null
    if (-not $NoBackup) {
        $dir   = [System.IO.Path]::GetDirectoryName($PresentationPath)
        $base  = [System.IO.Path]::GetFileNameWithoutExtension($PresentationPath)
        $ext   = [System.IO.Path]::GetExtension($PresentationPath)
        $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
        $backupPath = Join-Path $dir "${base}_backup_${stamp}${ext}"
        Copy-Item -LiteralPath $PresentationPath -Destination $backupPath -Force
    }

    $app  = Connect-PowerPointPresentation -PresentationPath $PresentationPath
    $pres = Get-PowerPointPresentationObject -PresentationPath $PresentationPath

    $pres.Save()
    Close-OwnedPresentation -App $app -Path $PresentationPath

    $script:PowerPointSession.PresentationPath = $null

    $result = [ordered]@{
        status = 'repaired'
        path   = $PresentationPath
    }
    if ($backupPath) { $result['backupPath'] = $backupPath }
    Format-PowerPointOutput -Data $result -AsJson:$AsJson
}
