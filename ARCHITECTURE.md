# PowerPointPOSH — Architecture & Implementation Plan

## Overview

**PowerPointPOSH** is a PowerShell module providing COM automation for Microsoft PowerPoint. It follows the exact architectural patterns of `ExcelPOSH` (104 functions) and `AccessPOSH` (89 functions), adapted for the PowerPoint object model.

**Target**: ~120 functions across 20 domain files, plus Private helpers, Pester tests, and a VS Code agent definition.

## Directory Structure

```
MSPowerPoint-agent/
├── ARCHITECTURE.md              ← this file
├── RUBBER_DUCK.md               ← design rationale & self-critique
├── README.md                    ← project overview & usage
├── todo.md                      ← implementation task tracking
├── PowerPointPOSH/
│   ├── PowerPointPOSH.psd1     ← module manifest
│   ├── PowerPointPOSH.psm1     ← loader (constants, session state, dot-sourcing)
│   ├── Private/
│   │   ├── Session.ps1          ← COM session management
│   │   └── Utilities.ps1        ← value conversion & output formatting
│   └── Public/
│       ├── ApplicationOps.ps1
│       ├── PresentationOps.ps1
│       ├── SlideOps.ps1
│       ├── ShapeOps.ps1
│       ├── TextOps.ps1
│       ├── TableOps.ps1
│       ├── ChartOps.ps1
│       ├── ImageMediaOps.ps1
│       ├── AnimationOps.ps1
│       ├── TransitionOps.ps1
│       ├── SlideShowOps.ps1
│       ├── FormattingOps.ps1
│       ├── ExportOps.ps1
│       ├── MasterLayoutOps.ps1
│       ├── MetadataOps.ps1
│       ├── PrintOps.ps1
│       ├── VbeOps.ps1
│       ├── SmartArtOps.ps1
│       ├── HyperlinkOps.ps1
│       └── SectionOps.ps1
└── Tests/
    ├── PowerPointPOSH.Module.Tests.ps1
    ├── ApplicationOps.Tests.ps1
    ├── PresentationOps.Tests.ps1
    ├── SlideOps.Tests.ps1
    ├── ShapeOps.Tests.ps1
    ├── TextOps.Tests.ps1
    ├── TableOps.Tests.ps1
    ├── ChartOps.Tests.ps1
    ├── ImageMediaOps.Tests.ps1
    ├── AnimationOps.Tests.ps1
    ├── TransitionOps.Tests.ps1
    ├── SlideShowOps.Tests.ps1
    ├── FormattingOps.Tests.ps1
    ├── ExportOps.Tests.ps1
    ├── MasterLayoutOps.Tests.ps1
    ├── MetadataOps.Tests.ps1
    ├── PrintOps.Tests.ps1
    ├── VbeOps.Tests.ps1
    ├── SmartArtOps.Tests.ps1
    ├── HyperlinkOps.Tests.ps1
    └── SectionOps.Tests.ps1
```

## COM Object Model Map

```
PowerPoint.Application
├── .Version, .Name, .Path, .HWND
├── .Visible, .DisplayAlerts (PpAlertLevel)
├── .ActivePresentation → Presentation
├── .Presentations → Presentations collection
│   └── .Open(), .Add()
├── .ActiveWindow → DocumentWindow
├── .SlideShowWindows → SlideShowWindows collection
└── .VBE → VBE (for macro support)

Presentation
├── .Slides → Slides collection
│   └── Slide
│       ├── .Shapes → Shapes collection
│       │   └── Shape
│       │       ├── .TextFrame → TextFrame → .TextRange
│       │       ├── .Table → Table → Rows/Columns/Cell
│       │       ├── .Chart → Chart
│       │       ├── .GroupItems → GroupShapes
│       │       ├── .Fill, .Line, .Shadow, .ThreeD
│       │       ├── .AnimationSettings
│       │       └── .ActionSettings
│       ├── .SlideShowTransition
│       ├── .TimeLine → MainSequence → Effect
│       ├── .Layout (PpSlideLayout)
│       ├── .NotesPage
│       ├── .HeadersFooters
│       └── .Background
├── .SlideMaster, .TitleMaster
├── .Designs → Design → SlideMaster
├── .SlideShowSettings → .Run() → SlideShowWindow → SlideShowView
├── .PageSetup → SlideSize, Width, Height
├── .PrintOptions
├── .VBProject → VBComponents
├── .BuiltInDocumentProperties
├── .CustomDocumentProperties
├── .Tags
└── .SectionProperties
```

## Constants Reference

All constants stored as `$script:PPT_*` hashtables in the PSM1.

### PpSaveAsFileType
| Key | Value | Description |
|-----|-------|-------------|
| pptx | 24 | OpenXML Presentation |
| pptm | 25 | OpenXML Macro-Enabled |
| potx | 26 | OpenXML Template |
| potm | 27 | OpenXML Template Macro |
| ppsx | 28 | OpenXML Show |
| ppsm | 29 | OpenXML Show Macro |
| ppt | 1 | Legacy Presentation |
| pdf | 32 | PDF |
| xps | 33 | XPS |
| png | 18 | PNG |
| jpg | 17 | JPG |
| gif | 16 | GIF |
| bmp | 19 | BMP |
| tif | 21 | TIFF |
| mp4 | 39 | MP4 Video |
| wmv | 37 | WMV Video |
| rtf | 6 | RTF |

### PpSlideLayout (Common)
| Key | Value |
|-----|-------|
| title | 1 |
| text | 2 |
| twoColumnText | 3 |
| table | 4 |
| blank | 12 |
| titleOnly | 11 |
| comparison | 34 |
| contentWithCaption | 35 |
| pictureWithCaption | 36 |
| sectionHeader | 33 |
| custom | 32 |

### MsoAutoShapeType (Common)
| Key | Value |
|-----|-------|
| rectangle | 1 |
| roundedRectangle | 5 |
| oval | 9 |
| diamond | 4 |
| triangle | 7 |
| rightTriangle | 6 |
| pentagon | 51 |
| hexagon | 10 |
| star5 | 12 |
| arrow | 13 |
| arrowRight | 33 |
| callout1 | 41 |

### PpAlertLevel
| Key | Value |
|-----|-------|
| none | 0 |
| all | 1 |

## Function Inventory

### ApplicationOps.ps1 (3 functions)
- `Get-PowerPointApplicationInfo` — Version, path, HWND, OS info
- `Set-PowerPointOption` — DisplayAlerts, WindowState, etc.
- `Get-PowerPointTip` — Usage tips for the module

### PresentationOps.ps1 (8 functions)
- `Open-PowerPointPresentation` — Open .pptx/.pptm/.ppt file
- `New-PowerPointPresentation` — Create new blank presentation
- `Save-PowerPointPresentation` — Save current presentation
- `Close-PowerPointPresentation` — Close and release
- `Get-PowerPointPresentationInfo` — Name, path, slide count, etc.
- `Copy-PowerPointPresentation` — SaveCopyAs
- `Convert-PowerPointPresentation` — SaveAs different format
- `Repair-PowerPointPresentation` — Open and resave

### SlideOps.ps1 (10 functions)
- `Get-PowerPointSlide` — Get slide(s) info
- `New-PowerPointSlide` — Add slide with layout
- `Remove-PowerPointSlide` — Delete slide
- `Copy-PowerPointSlide` — Duplicate/copy slide
- `Move-PowerPointSlide` — Reorder slide position
- `Set-PowerPointSlideLayout` — Change slide layout
- `Get-PowerPointSlideNotes` — Read notes pane
- `Set-PowerPointSlideNotes` — Write notes pane
- `Set-PowerPointSlideBackground` — Set background color/image
- `Get-PowerPointSlidePlaceholders` — List placeholders

### ShapeOps.ps1 (14 functions)
- `Get-PowerPointShape` — Get shape(s) info
- `Add-PowerPointShape` — Add AutoShape
- `Add-PowerPointTextBox` — Add text box
- `Add-PowerPointLine` — Add line/connector
- `Remove-PowerPointShape` — Delete shape
- `Set-PowerPointShapeProperties` — Size, position, rotation, name
- `Copy-PowerPointShape` — Duplicate shape
- `Group-PowerPointShapes` — Group multiple shapes
- `Ungroup-PowerPointShapes` — Ungroup
- `Set-PowerPointShapeZOrder` — Bring to front/send to back
- `Get-PowerPointShapeList` — List all shapes on slide
- `Find-PowerPointShape` — Find shapes by name/type
- `Align-PowerPointShapes` — Align shapes
- `Distribute-PowerPointShapes` — Distribute evenly

### TextOps.ps1 (8 functions)
- `Get-PowerPointText` — Read text from shape/placeholder
- `Set-PowerPointText` — Set text content
- `Format-PowerPointTextFont` — Font name, size, bold, italic, color
- `Format-PowerPointTextParagraph` — Alignment, spacing, indent
- `Add-PowerPointBullet` — Set bullet/numbering style
- `Find-PowerPointText` — Search text across slides
- `Set-PowerPointTextReplace` — Find and replace text
- `Get-PowerPointTextAll` — Extract all text from presentation

### TableOps.ps1 (7 functions)
- `Add-PowerPointTable` — Add table to slide
- `Get-PowerPointTable` — Get table data
- `Set-PowerPointTableCell` — Set cell value
- `Get-PowerPointTableCell` — Get cell value
- `Format-PowerPointTableCell` — Cell formatting
- `Add-PowerPointTableRow` — Add row
- `Remove-PowerPointTableRow` — Remove row

### ChartOps.ps1 (6 functions)
- `Add-PowerPointChart` — Add chart to slide
- `Get-PowerPointChart` — Get chart info
- `Set-PowerPointChart` — Modify chart properties
- `Set-PowerPointChartData` — Set chart data
- `Set-PowerPointChartSeries` — Configure series
- `Export-PowerPointChart` — Export chart as image

### ImageMediaOps.ps1 (7 functions)
- `Add-PowerPointImage` — Add picture from file
- `Add-PowerPointAudio` — Add audio file
- `Add-PowerPointVideo` — Add video file
- `Get-PowerPointMedia` — Get media info
- `Set-PowerPointMediaProperties` — Trim, loop, play settings
- `Remove-PowerPointMedia` — Remove media
- `Export-PowerPointSlideImage` — Export slide as image

### AnimationOps.ps1 (7 functions)
- `Add-PowerPointAnimation` — Add animation effect
- `Get-PowerPointAnimation` — Get animation(s) info
- `Remove-PowerPointAnimation` — Remove animation
- `Set-PowerPointAnimationTiming` — Duration, delay, trigger
- `Set-PowerPointAnimationOrder` — Reorder in sequence
- `Clear-PowerPointAnimations` — Clear all from slide
- `Copy-PowerPointAnimation` — Copy animation settings

### TransitionOps.ps1 (4 functions)
- `Set-PowerPointTransition` — Set slide transition
- `Get-PowerPointTransition` — Get transition info
- `Remove-PowerPointTransition` — Remove transition
- `Copy-PowerPointTransition` — Copy transition to other slides

### SlideShowOps.ps1 (6 functions)
- `Start-PowerPointSlideShow` — Run slide show
- `Stop-PowerPointSlideShow` — End slide show
- `Set-PowerPointSlideShowSettings` — Configure slideshow
- `Get-PowerPointSlideShowInfo` — Active slideshow info
- `Step-PowerPointSlideShow` — Navigate next/prev/goto
- `Set-PowerPointPresenterView` — Presenter view toggle

### FormattingOps.ps1 (7 functions)
- `Set-PowerPointShapeFill` — Solid, gradient, pattern, picture fill
- `Set-PowerPointShapeLine` — Line color, weight, dash style
- `Set-PowerPointShapeShadow` — Shadow effects
- `Set-PowerPointShapeEffect` — 3D, glow, reflection, soft edge
- `Set-PowerPointThemeColor` — Apply theme color
- `Set-PowerPointShapeSize` — Width, height
- `Set-PowerPointShapePosition` — Left, top coordinates

### ExportOps.ps1 (6 functions)
- `Export-PowerPointToPdf` — Export to PDF
- `Export-PowerPointToImages` — Export all slides as images
- `Export-PowerPointToVideo` — Export as MP4/WMV
- `Export-PowerPointToHtml` — Export as HTML
- `Export-PowerPointSlide` — Export single slide
- `Convert-PowerPointFormat` — Convert between formats

### MasterLayoutOps.ps1 (5 functions)
- `Get-PowerPointSlideMaster` — List slide masters
- `Get-PowerPointSlideLayout` — List custom layouts
- `Set-PowerPointSlideMaster` — Apply master to slide
- `New-PowerPointCustomLayout` — Add custom layout
- `Get-PowerPointPlaceholder` — Get placeholder info

### MetadataOps.ps1 (7 functions)
- `Get-PowerPointDocumentProperty` — Built-in properties
- `Set-PowerPointDocumentProperty` — Set properties
- `Get-PowerPointComment` — Get comments
- `Add-PowerPointComment` — Add comment
- `Remove-PowerPointComment` — Remove comment
- `Get-PowerPointTag` — Get custom tags
- `Set-PowerPointTag` — Set custom tags

### PrintOps.ps1 (3 functions)
- `Set-PowerPointPageSetup` — Slide size, orientation
- `Get-PowerPointPageSetup` — Current page settings
- `Invoke-PowerPointPrint` — Print presentation

### VbeOps.ps1 (7 functions)
- `Get-PowerPointVbaCode` — Read module code
- `Set-PowerPointVbaCode` — Write module code
- `Add-PowerPointVbaModule` — Add new module
- `Remove-PowerPointVbaModule` — Remove module
- `Get-PowerPointVbaModuleList` — List all modules
- `Find-PowerPointVbaCode` — Search in code
- `Invoke-PowerPointVbaMacro` — Run a macro

### SmartArtOps.ps1 (4 functions)
- `Add-PowerPointSmartArt` — Add SmartArt graphic
- `Get-PowerPointSmartArt` — Get SmartArt info
- `Set-PowerPointSmartArtLayout` — Change layout
- `Set-PowerPointSmartArtNode` — Modify node text

### HyperlinkOps.ps1 (3 functions)
- `Add-PowerPointHyperlink` — Add hyperlink to shape/text
- `Get-PowerPointHyperlink` — Get hyperlinks
- `Remove-PowerPointHyperlink` — Remove hyperlink

### SectionOps.ps1 (5 functions)
- `Get-PowerPointSection` — List sections
- `New-PowerPointSection` — Add section
- `Remove-PowerPointSection` — Delete section
- `Rename-PowerPointSection` — Rename section
- `Move-PowerPointSection` — Reorder section

**Total: 127 functions**

## Implementation Phases

### Phase 1: Foundation (Subagent A)
- `PowerPointPOSH.psm1` — Constants, session state, dot-sourcing, cleanup
- `PowerPointPOSH.psd1` — Module manifest with all 127 function exports
- `Private/Session.ps1` — Test-PowerPointAlive, Connect-PowerPointPresentation, Resolve-SessionPresentationPath
- `Private/Utilities.ps1` — ConvertTo-PowerPointSafeValue, Format-PowerPointOutput, Set-PowerPointVisibleBestEffort

### Phase 2: Core Authoring (Subagents B + C)
- `ApplicationOps.ps1`, `PresentationOps.ps1`, `SlideOps.ps1` (Subagent B)
- `ShapeOps.ps1`, `TextOps.ps1`, `FormattingOps.ps1` (Subagent C)

### Phase 3: Rich Content (Subagent D)
- `TableOps.ps1`, `ChartOps.ps1`, `ImageMediaOps.ps1`, `SmartArtOps.ps1`

### Phase 4: Presentation (Subagent E)
- `AnimationOps.ps1`, `TransitionOps.ps1`, `SlideShowOps.ps1`

### Phase 5: Export & Infrastructure (Subagent F)
- `ExportOps.ps1`, `PrintOps.ps1`, `MetadataOps.ps1`, `HyperlinkOps.ps1`, `SectionOps.ps1`, `MasterLayoutOps.ps1`

### Phase 6: Advanced (Subagent G)
- `VbeOps.ps1`

### Phase 7: Tests & Docs (Subagents H + I)
- All 21 Pester test files
- `README.md`, agent definition, `todo.md`

## Design Decisions

1. **Single-presentation session model** — Match ExcelPOSH's single-workbook model for consistency
2. **1-based slide indexing** — Match PowerPoint COM's native 1-based indexing
3. **Shape identification by name or index** — Accept both, prefer name
4. **Friendly enum names** — Map lowercase string keys to COM numeric constants
5. **Raw value fallback** — If enum key not found and value is numeric, pass through
6. **-AsJson on every function** — Consistent with ExcelPOSH/AccessPOSH
7. **ShouldProcess on state changes** — -WhatIf/-Confirm support
8. **Best-effort visibility** — Never fail startup on Visible property errors
9. **COM cleanup on exit and module removal** — `Register-EngineEvent PowerShell.Exiting` and an `OnRemove` hook both run `Stop-PowerPointSession` inside module scope, because engine event actions cannot see module state. Decks this session opened with no unsaved changes are closed. PowerPoint is quit only when this session started it (a new `POWERPNT` process appeared, because `CreateObject` can attach to a running instance) and no open presentation has unsaved changes. Otherwise it keeps running with its work. Explicit `Close-PowerPointPresentation -QuitApp` still discards unsaved changes in decks it opened unless `-Save` is given.
10. **VBE guard** — Check file extension / VBProject availability before VBE operations
