# Private/Session.ps1 — COM session management helpers

function Get-RunningComApp {
    <#
    .SYNOPSIS
        Try to attach to an already-running COM application via the Running Object Table.
        Returns the COM object or $null.  Works on Windows PowerShell 5.1 (Desktop);
        gracefully degrades on PowerShell 7+ where [Marshal]::GetActiveObject is unavailable.
    #>
    param(
        [Parameter(Mandatory)][string]$ProgId,
        [Parameter(Mandatory)][string]$ProcessName
    )

    # Fast exit: if the host process isn't running, skip the COM probe entirely
    if (-not (Get-Process -Name $ProcessName -ErrorAction SilentlyContinue)) {
        Write-Verbose "Get-RunningComApp: no $ProcessName process found — skipping ROT lookup."
        return $null
    }

    try {
        $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject($ProgId)
        Write-Verbose "Get-RunningComApp: attached to existing $ProgId instance."
        return $app
    }
    catch [System.Management.Automation.MethodException] {
        # .NET Core / PS7 — GetActiveObject does not exist
        Write-Verbose "Get-RunningComApp: [Marshal]::GetActiveObject unavailable (PowerShell $($PSVersionTable.PSVersion)) — will create new instance."
        return $null
    }
    catch {
        # No ROT entry, or stale/dead entry
        Write-Verbose "Get-RunningComApp: could not attach to $ProgId — $($_.Exception.Message)"
        return $null
    }
}

function Test-PowerPointAlive {
    <#
    .SYNOPSIS
        Best-effort COM liveness check for PowerPoint.
    #>
    if ($null -eq $script:PowerPointSession.App) { return $false }
    $alive = $false
    try {
        $null = $script:PowerPointSession.App.HWND
        $alive = $true
    }
    catch {
        try {
            $null = $script:PowerPointSession.App.Version
            $alive = $true
        }
        catch {
            $alive = $false
        }
    }
    return $alive
}

function Find-OpenPresentation {
    <#
    .SYNOPSIS
        Return the open presentation whose full path matches, or $null.
    #>
    param(
        [Parameter(Mandatory)]$App,
        [Parameter(Mandatory)][string]$Path
    )
    foreach ($pres in $App.Presentations) {
        if ($pres.FullName -ieq $Path) { return $pres }
    }
    return $null
}

function Test-ActivePresentation {
    <#
    .SYNOPSIS
        True when the presentation at Path is PowerPoint's active presentation.
    #>
    param(
        [Parameter(Mandatory)]$App,
        [Parameter(Mandatory)][string]$Path
    )
    try {
        return [bool]($App.ActivePresentation.FullName -ieq $Path)
    } catch {
        return $false
    }
}

function Close-OwnedPresentation {
    <#
    .SYNOPSIS
        Close a presentation this session opened, saving it first when -Save is given.
        Presentations this session did not open are never touched.
    #>
    param(
        [Parameter(Mandatory)]$App,
        [Parameter(Mandatory)][string]$Path,
        [switch]$Save
    )
    if (-not $script:PowerPointSession.OwnedPaths.Contains($Path)) { return }
    try {
        $pres = Find-OpenPresentation -App $App -Path $Path
        if ($null -ne $pres) {
            if ($Save) { $pres.Save() }
            $pres.Close()
        }
    } catch {
        Write-Verbose "Error closing presentation '$Path': $_"
    }
    [void]$script:PowerPointSession.OwnedPaths.Remove($Path)
}

function Test-AnyUnsavedPresentation {
    <#
    .SYNOPSIS
        True when any open presentation has unsaved changes.
    #>
    param([Parameter(Mandatory)]$App)
    # Index access, not a pipeline: a pipeline over the COM collection keeps a reference alive, and PowerPoint then keeps running after Quit.
    $count = $App.Presentations.Count
    for ($i = 1; $i -le $count; $i++) {
        $pres = $App.Presentations.Item($i)
        $unsaved = -not $pres.Saved
        $pres = $null
        if ($unsaved) { return $true }
    }
    return $false
}

function Stop-PowerPointSession {
    <#
    .SYNOPSIS
        Release this session's PowerPoint when the script ends or the module is removed, without discarding unsaved work.
        Decks this session opened with no unsaved changes are closed. A deck with unsaved changes stays open, and PowerPoint
        is quit only when this session launched it and no open presentation has unsaved changes.
    #>
    $app = $script:PowerPointSession.App
    if ($null -eq $app) { return }

    foreach ($path in @($script:PowerPointSession.OwnedPaths)) {
        $unsaved = $true
        try {
            $pres = Find-OpenPresentation -App $app -Path $path
            $unsaved = ($null -ne $pres) -and -not $pres.Saved
        } catch {}
        if (-not $unsaved) { Close-OwnedPresentation -App $app -Path $path }
    }
    $pres = $null

    $unsavedLeft = $true
    try { $unsavedLeft = Test-AnyUnsavedPresentation -App $app } catch {}

    if ($script:PowerPointSession.OwnsApp -and -not $unsavedLeft) {
        try { $app.DisplayAlerts = $script:PPT_ALERT_LEVEL.none } catch {}
        try { $app.Quit() } catch {}
    }
    else {
        # PowerPoint keeps running, so hand back the alert behaviour the user had.
        $alerts = $script:PPT_ALERT_LEVEL.all
        if ($null -ne $script:PowerPointSession.PreviousAlerts) { $alerts = $script:PowerPointSession.PreviousAlerts }
        try { $app.DisplayAlerts = $alerts } catch {}
    }

    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
    $app = $null
    $script:PowerPointSession.App              = $null
    $script:PowerPointSession.PresentationPath = $null
    $script:PowerPointSession.OwnedPaths.Clear()
    $script:PowerPointSession.OwnsApp          = $false
    $script:PowerPointSession.PreviousAlerts   = $null
    # PowerPoint keeps running while any COM wrapper in this process is alive, so collect them now.
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
}

function Set-PowerPointVisibleBestEffort {
    <#
    .SYNOPSIS
        Try to set PowerPoint visibility. Never fail startup if unsupported.
    #>
    param([bool]$Visible = $true)
    if ($null -eq $script:PowerPointSession.App) { return }
    try {
        $script:PowerPointSession.App.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
    } catch {
        try {
            $script:PowerPointSession.App.Visible = -1  # msoTrue
        } catch {
            Write-Verbose "Could not set PowerPoint.Visible=$Visible (continuing): $_"
        }
    }
}

function Initialize-PowerPointSessionApp {
    <#
    .SYNOPSIS
        Give the session a PowerPoint.Application when it has none. CreateObject can attach to a PowerPoint that is
        already running, so ownership is judged by whether a new POWERPNT process appeared. An instance this session
        only attached to is never quit, and its DisplayAlerts are restored on release.
    #>
    param(
        [switch]$EnableMacros
    )
    if ($null -ne $script:PowerPointSession.App) { return }

    $before = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    try {
        $app = New-Object -ComObject 'PowerPoint.Application'
    } catch {
        throw "Failed to create PowerPoint.Application COM object. Is Microsoft PowerPoint installed? Error: $_"
    }
    $after = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $launched = @($after | Where-Object { $_ -notin $before }).Count -gt 0

    $script:PowerPointSession.App            = $app
    $script:PowerPointSession.OwnsApp        = $launched
    $script:PowerPointSession.PreviousAlerts = $null
    if (-not $launched) {
        try { $script:PowerPointSession.PreviousAlerts = $app.DisplayAlerts } catch {}
    } else {
        try {
            $app.AutomationSecurity = if ($EnableMacros) { 1 } else { $script:PowerPointSession.AutomationSecurity }
        } catch {}
    }
    $app.DisplayAlerts = $script:PPT_ALERT_LEVEL.none
    Set-PowerPointVisibleBestEffort -Visible $true
}

function Connect-PowerPointPresentation {
    <#
    .SYNOPSIS
        Internal: ensure PowerPoint COM is running and the requested presentation is open.
        Returns the COM Application object.
        Uses Find-OpenPresentation to target the exact deck (see Get-PowerPointPresentationObject).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$PresentationPath,
        [switch]$ForceNewInstance,
        [switch]$ReadOnly,
        [switch]$EnableMacros
    )

    $resolved = [System.IO.Path]::GetFullPath($PresentationPath)

    if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
        throw "Presentation file not found: $resolved"
    }

    # If we have an existing session, check liveness
    if ($null -ne $script:PowerPointSession.App) {
        if (-not (Test-PowerPointAlive)) {
            Write-Verbose 'COM session stale — auto-reconnecting...'
            $script:PowerPointSession.App              = $null
            $script:PowerPointSession.PresentationPath = $null
            $script:PowerPointSession.OwnedPaths.Clear()
            $script:PowerPointSession.OwnsApp          = $false
            $script:PowerPointSession.PreviousAlerts   = $null
        }
    }

    # Acquire PowerPoint instance if needed (GetObject-first, then New-Object)
    if ($null -eq $script:PowerPointSession.App) {
        $adopted = $false

        # Try to attach to an existing PowerPoint instance via the ROT
        if (-not $ForceNewInstance) {
            $existing = Get-RunningComApp -ProgId 'PowerPoint.Application' -ProcessName 'POWERPNT'
            if ($null -ne $existing) {
                Write-Verbose 'Adopting existing PowerPoint instance'
                $script:PowerPointSession.App            = $existing
                $script:PowerPointSession.OwnsApp        = $false
                $script:PowerPointSession.PreviousAlerts = $existing.DisplayAlerts
                $adopted = $true
                $script:PowerPointSession.App.DisplayAlerts = $script:PPT_ALERT_LEVEL.none
                Set-PowerPointVisibleBestEffort -Visible $true
                Write-Verbose 'Adopted existing PowerPoint instance OK'
            }
        }

        # Fall back to creating a new instance
        if (-not $adopted) {
            Write-Verbose 'Launching PowerPoint.Application...'
            Initialize-PowerPointSessionApp -EnableMacros:$EnableMacros
            Write-Verbose 'PowerPoint launched OK'
        }
    } elseif ($EnableMacros) {
        try { $script:PowerPointSession.App.AutomationSecurity = 1 } catch {}
    }

    # Open the requested presentation unless it is already open. Only a presentation this session
    # opened is closed again, and only once it is saved, so work the user has not saved is kept.
    if ($script:PowerPointSession.PresentationPath -ne $resolved) {
        $app = $script:PowerPointSession.App
        if ($null -eq (Find-OpenPresentation -App $app -Path $resolved)) {
            Write-Verbose "Opening presentation: $resolved (ReadOnly=$ReadOnly)"
            try {
                if ($ReadOnly) {
                    # Presentations.Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoTrue(-1))
                    $null = $app.Presentations.Open($resolved, -1, 0, -1)
                } else {
                    $null = $app.Presentations.Open($resolved)
                }
            } catch {
                throw "Failed to open presentation '$resolved': $_"
            }
            [void]$script:PowerPointSession.OwnedPaths.Add($resolved)
        }

        $previous = $script:PowerPointSession.PresentationPath
        if ($previous -and $script:PowerPointSession.OwnedPaths.Contains($previous)) {
            $previousPres = Find-OpenPresentation -App $app -Path $previous
            if ($null -ne $previousPres -and [bool]$previousPres.Saved) {
                Write-Verbose "Closing previous presentation: $previous"
                Close-OwnedPresentation -App $app -Path $previous
            }
        }

        $script:PowerPointSession.PresentationPath = $resolved
        Write-Verbose "Presentation opened: $resolved"
    }

    return $script:PowerPointSession.App
}

function Get-PowerPointPresentationObject {
    <#
    .SYNOPSIS
        Internal: ensure the requested presentation is open and return its exact COM
        Presentation object (never relying on $app.ActivePresentation or window focus).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$PresentationPath,
        [switch]$ReadOnly,
        [switch]$EnableMacros
    )

    $app = Connect-PowerPointPresentation -PresentationPath $PresentationPath -ReadOnly:$ReadOnly -EnableMacros:$EnableMacros
    $resolved = [System.IO.Path]::GetFullPath($PresentationPath)
    $pres = Find-OpenPresentation -App $app -Path $resolved
    if ($null -eq $pres) {
        throw "Presentation '$resolved' is not open in the current PowerPoint session."
    }
    return $pres
}

function Resolve-SessionPresentationPath {
    <#
    .SYNOPSIS
        Resolve the presentation path from explicit parameter or session state.
    #>
    param(
        [string]$PresentationPath,
        [string]$CallerName = 'Unknown'
    )

    if (-not [string]::IsNullOrWhiteSpace($PresentationPath)) {
        return [System.IO.Path]::GetFullPath($PresentationPath)
    }

    if (-not [string]::IsNullOrWhiteSpace($script:PowerPointSession.PresentationPath)) {
        return $script:PowerPointSession.PresentationPath
    }

    throw "$CallerName requires -PresentationPath (no presentation is currently open in session)."
}
