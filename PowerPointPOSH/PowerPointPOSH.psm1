<#
.SYNOPSIS
    PowerPointPOSH — PowerShell PowerPoint Presentation Automation

.DESCRIPTION
    127 public functions for presentation, slide, shape, text, table, chart,
    image/media, animation, transition, slideshow, formatting, export,
    master/layout, metadata, print, VBE, SmartArt, hyperlink, and section
    operations.
    No MCP server needed — AI agents call functions directly via terminal.

    Usage:
        Import-Module .\PowerPointPOSH\PowerPointPOSH.psd1 -Force
        Get-PowerPointSlide -PresentationPath "C:\deck.pptx" -SlideIndex 1 -AsJson
        Close-PowerPointPresentation                  # release COM

.NOTES
    Requires: Windows + Microsoft PowerPoint (Microsoft 365)
    PowerShell: 5.1+ or PowerShell 7+
#>

# ═══════════════════════════════════════════════════════════════════════════
# CONSTANTS & TYPE MAPS
# ═══════════════════════════════════════════════════════════════════════════

# PpSaveAsFileType
$script:PPT_FILE_FORMAT = @{
    pptx = 24; pptm = 25; potx = 26; potm = 27; ppsx = 28; ppsm = 29
    ppt = 1; pps = 7; pot = 5
    pdf = 32; xps = 33
    png = 18; jpg = 17; gif = 16; bmp = 19; tif = 21; emf = 23
    mp4 = 39; wmv = 37
    rtf = 6; odp = 35
    animatedgif = 40
}

# PpSlideLayout
$script:PPT_SLIDE_LAYOUT = @{
    title = 1; text = 2; twoColumnText = 3; table = 4
    textAndChart = 5; chartAndText = 6; orgchart = 7; chart = 8
    textAndClipArt = 9; clipArtAndText = 10; titleOnly = 11; blank = 12
    textAndObject = 13; objectAndText = 14; largeObject = 15; object = 16
    textAndMediaClip = 17; mediaClipAndText = 18; objectOverText = 19
    textOverObject = 20; twoObjects = 29; twoObjectsAndText = 22
    twoObjectsOverText = 23; fourObjects = 24; verticalText = 25
    clipArtAndVerticalText = 26; verticalTitleAndText = 27
    verticalTitleAndTextOverChart = 28; twoObjectsAndObject = 31
    objectAndTwoObjects = 30; custom = 32; sectionHeader = 33
    comparison = 34; contentWithCaption = 35; pictureWithCaption = 36
}

# MsoAutoShapeType (common shapes)
$script:PPT_SHAPE_TYPE = @{
    rectangle = 1; parallelogram = 2; trapezoid = 3; diamond = 4
    roundedRectangle = 5; octagon = 6; triangle = 7; rightTriangle = 8
    oval = 9; hexagon = 10; cross = 11; star5 = 92
    rightArrow = 33; leftArrow = 34; upArrow = 35; downArrow = 36
    leftRightArrow = 37; upDownArrow = 38; chevron = 52
    heart = 21; lightningBolt = 22; sun = 23; moon = 24
    smileyFace = 17; donut = 18; noSymbol = 19; cube = 14
    can = 13; foldedCorner = 16; bevel = 15
    callout1 = 109; callout2 = 110; callout3 = 111; callout4 = 112
    cloud = 179; frame = 158; plaque = 28; star4 = 91; star6 = 147
    star8 = 93; star10 = 149; star12 = 150; star16 = 94; star24 = 95; star32 = 96
    roundedRectangleCallout = 106; ovalCallout = 107
    cloudCallout = 108
}

# MsoAnimEffect (common animation effects)
$script:PPT_ANIM_EFFECT = @{
    appear = 1; blinds = 3; box = 4; checkerboard = 5
    circle = 6; crawl = 7; diamond = 8; dissolve = 9
    fadeIn = 10; flash = 11; flyIn = 2; peek = 12
    plus = 13; randomBars = 14; spiral = 15; split = 16
    stretch = 17; strips = 18; swivel = 19; wedge = 20
    wheel = 21; wipe = 22; zoom = 23; randomEffects = 24
    boomerang = 25; bounce = 26; colorPulse = 27; colorWave = 69
    colorBlend = 68; complementaryColor = 70; complementaryColor2 = 71
    float = 30; grow = 59; shrink = 59; spin = 61; transparency = 62
    fadeOut = 10; pinwheel = 33; wave = 82
}

# PpEntryEffect (slide transitions - common subset)
$script:PPT_TRANSITION = @{
    none = 0; blindsHorizontal = 769; blindsVertical = 770
    boxIn = 3074; boxOut = 3073; checkerboardAcross = 1025
    checkerboardDown = 1026; combHorizontal = 3847; combVertical = 3848
    coverDown = 1284; coverLeft = 1281; coverRight = 1283; coverUp = 1282
    cut = 257; cutThroughBlack = 258; dissolve = 1537
    fade = 1793; fadeSmoothly = 3849; flashOnce = 3842
    newsflash = 3850; plus = 3851; pushDown = 3852; pushLeft = 3853
    pushRight = 3854; pushUp = 3855; random = 513
    splitHorizontalIn = 3586; splitHorizontalOut = 3585
    splitVerticalIn = 3588; splitVerticalOut = 3587
    stripsDownLeft = 2563; stripsDownRight = 2564
    stripsLeftDown = 2567; stripsLeftUp = 2565
    stripsRightDown = 2568; stripsRightUp = 2566
    stripsUpLeft = 2561; stripsUpRight = 2562
    uncoverDown = 2052; uncoverLeft = 2049; uncoverRight = 2051; uncoverUp = 2050
    wipeDown = 2820; wipeLeft = 2817; wipeRight = 2819; wipeUp = 2818
    appear = 3844; circleOut = 3845
}

# PpPlaceholderType
$script:PPT_PLACEHOLDER = @{
    title = 1; body = 2; centerTitle = 3; subtitle = 4
    verticalTitle = 5; verticalBody = 6; object = 7; chart = 8
    bitmap = 9; media = 10; orgChart = 11; table = 12
    slideNumber = 13; header = 14; footer = 15; dateTime = 16
    verticalObject = 17; picture = 18
}

# PpParagraphAlignment
$script:PPT_ALIGN = @{
    left = 1; center = 2; right = 3; justify = 4; distribute = 5
    thaiDistribute = 6; justifyLow = 7
}

# MsoFillType
$script:PPT_FILL_TYPE = @{
    solid = 1; patterned = 2; gradient = 3; textured = 4
    background = 5; picture = 6
}

# MsoLineDashStyle
$script:PPT_LINE_DASH = @{
    solid = 1; squareDot = 2; roundDot = 3; dash = 4
    dashDot = 5; dashDotDot = 6; longDash = 7; longDashDot = 8
    longDashDotDot = 9; sysDash = 10; sysDot = 11; sysDashDot = 12
}

# PpAlertLevel
$script:PPT_ALERT_LEVEL = @{
    none = 1   # ppAlertsNone
    all  = 2   # ppAlertsAll
}

# PpMediaType
$script:PPT_MEDIA_TYPE = @{
    other = 1; sound = 2; movie = 3; mixed = -2
}

# PpSlideSizeType
# widescreen is not a PpSlideSizeType member; Set-PowerPointPageSetup sets it as 960 x 540 points
$script:PPT_SLIDE_SIZE = @{
    onScreen = 1; letterPaper = 2; a4Paper = 3; slide35mm = 4
    overhead = 5; banner = 6; custom = 7; ledgerPaper = 8
    a3Paper = 9; b4ISOPaper = 10; b5ISOPaper = 11; b4JISPaper = 12
    b5JISPaper = 13; hagakiCard = 14; onScreen16x9 = 15; onScreen16x10 = 16
}

# PpWindowState
$script:PPT_WINDOW_STATE = @{
    normal = 1; minimized = 2; maximized = 3
}

# PpPrintOutputType
$script:PPT_PRINT_OUTPUT = @{
    slides = 1; twoSlideHandouts = 2; threeSlideHandouts = 3
    sixSlideHandouts = 4; notesPages = 5; outline = 6
    fourSlideHandouts = 8; nineSlideHandouts = 9
}

# MsoZOrderCmd
$script:PPT_ZORDER = @{
    bringToFront = 0; sendToBack = 1; bringForward = 2; sendBackward = 3
    bringInFrontOfText = 4; sendBehindText = 5
}

# MsoAlignCmd — shape alignment
$script:PPT_ALIGN_CMD = @{
    alignLefts = 0; alignCenters = 1; alignRights = 2
    alignTops = 3; alignMiddles = 4; alignBottoms = 5
}

# MsoDistributeCmd
$script:PPT_DISTRIBUTE = @{
    distributeHorizontally = 0; distributeVertically = 1
}

# MsoTriState (for boolean-like COM props)
$script:PPT_TRISTATE = @{
    true   = -1  # msoTrue
    false  = 0   # msoFalse
    mixed  = -2  # msoTriStateMixed
    toggle = -3  # msoTriStateToggle
}

# PpSelectionType
$script:PPT_SELECTION_TYPE = @{
    none = 0; slides = 1; shapes = 2; text = 3
}

# PpActionType
$script:PPT_ACTION_TYPE = @{
    none = 0; nextSlide = 1; previousSlide = 2; firstSlide = 3
    lastSlide = 4; lastSlideViewed = 5; endShow = 6; hyperlink = 7
    runMacro = 8; runProgram = 9; namedSlideShow = 10; oleVerb = 11
    play = 12
}

# MsoAnimType
$script:PPT_ANIM_TYPE = @{
    none = 0; motion = 1; color = 2; scale = 3; rotation = 4
    property = 5; command = 6; filter = 7; set = 8; mixed = -2
}

# MsoTextOrientation
$script:PPT_TEXT_ORIENTATION = @{
    horizontal = 1; verticalFarEast = 4; vertical = 5
    upward = 2; downward = 3; mixed = -2
}

# ═══════════════════════════════════════════════════════════════════════════
# SESSION STATE
# ═══════════════════════════════════════════════════════════════════════════

$script:PowerPointSession = @{
    App                = $null   # COM PowerPoint.Application object
    PresentationPath   = $null   # Presentation this session works on (resolved)
    OwnedPaths         = New-Object System.Collections.Generic.HashSet[string] -ArgumentList ([StringComparer]::OrdinalIgnoreCase)  # presentations this session opened; only these are ever closed by us
    OwnsApp            = $false  # $true when we created the COM instance; controls Quit() on exit
    PreviousAlerts     = $null   # DisplayAlerts of an adopted user instance, restored when we let go of it
    AutomationSecurity = 3       # 3=ForceDisable (default safe), 2=ByUI, 1=Low (macros enabled)
}

# ═══════════════════════════════════════════════════════════════════════════
# DOT-SOURCE ALL SUB-FILES
# ═══════════════════════════════════════════════════════════════════════════

# Private helpers first (session, utilities)
foreach ($file in (Get-ChildItem -Path "$PSScriptRoot\Private\*.ps1" -ErrorAction SilentlyContinue)) {
    . $file.FullName
}

# Public domain files
foreach ($file in (Get-ChildItem -Path "$PSScriptRoot\Public\*.ps1" -ErrorAction SilentlyContinue)) {
    . $file.FullName
}

# ═══════════════════════════════════════════════════════════════════════════
# CLEANUP ON EXIT
# ═══════════════════════════════════════════════════════════════════════════

# Engine event actions run outside this module's scope and cannot see $script: state or private helpers,
# so the release runs inside the module. Stop-PowerPointSession never discards unsaved work.
Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action {
    $module = Get-Module -Name PowerPointPOSH
    if ($null -ne $module) {
        $module.Invoke({ Stop-PowerPointSession }) | Out-Null
    }
}
# Register-EngineEvent returns nothing, so take the newest PowerShell.Exiting subscription, which is the one just added.
$script:ExitSubscriptionId = (Get-EventSubscriber -SourceIdentifier PowerShell.Exiting | Sort-Object SubscriptionId | Select-Object -Last 1).SubscriptionId

# Remove-Module and Import-Module -Force release this instance the same way and drop its exit hook.
$ExecutionContext.SessionState.Module.OnRemove = {
    Stop-PowerPointSession
    if ($null -ne $script:ExitSubscriptionId) {
        Unregister-Event -SubscriptionId $script:ExitSubscriptionId -ErrorAction SilentlyContinue
    }
}

# ═══════════════════════════════════════════════════════════════════════════
# LOADED
# ═══════════════════════════════════════════════════════════════════════════
Write-Host 'PowerPointPOSH module loaded. Use Close-PowerPointPresentation to release COM when done.' -ForegroundColor Cyan
