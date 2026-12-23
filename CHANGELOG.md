# Changelog

All notable changes to **WebPoint** are documented in this file.

## [1.2.0] - 2026-12-23
### Added
- **Native OpenXML Chart & Animation Timing Export/Import**:
  - Real `ppt/charts/chartX.xml` + `<p:graphicFrame>` export for bar/column, line, area, pie, doughnut, and scatter charts (readable in Microsoft PowerPoint) plus `<c:chart>` OpenXML round-trip import into editable WebPoint charts.
  - Slide-level OpenXML `<p:timing>` animation XML generation inside exported `.pptx` slides, plus reusable `WP.makeZipBlob` and `WP.buildPPTXBlob` helpers.
- **Interactive Picture Crop & Shape Merge (Boolean Operations)**:
  - Dedicated Crop Mode (`toggleCropMode`) with live drag crop handles (`N`, `S`, `W`, `E`), Format Pane crop sliders (`top`/`bottom`/`left`/`right` percentages), `Reset Crop`, and CSS `inset(...)` clipping.
  - PowerPoint-style **Merge Shapes** modal (`Union`, `Combine` XOR, `Intersect`, `Subtract`) generating vector `customBoolean` SVG mask shapes via `WP.mergeSelectedShapes`.
- **CSV / TXT `{{token}}` Text Placeholders & Batch Multi-Deck ZIP Export**:
  - Automatic detection of `{{token}}` placeholders in Template Wizard (`WP.scanDeckTextTokens`), per-token fill inputs + 1-click CSV row import in Template Run Dialog (`WP.replaceTextTokensInDeck`), and batch 1-click **Batch CSV → ZIP** multi-deck `.pptx` generator (`WP.generateBatchZipFromRows`).
- **Native Direct Save-Back (`Ctrl+S` / Quick Save)**:
  - Tracks opened file paths (`WP.state.nativeFilePath` / `currentFilePath`) in `WebPoint.exe` via `WebMessageReceived` so `Ctrl+S` saves `.pptx` or `.webpoint.json` directly back in-place or via native `SaveFileDialog`, with browser File System Access API (`window.showSaveFilePicker`) support and safe close-after-save handling.

## [1.1.2] - 2026-12-23
### Added
- **Close Without Saving Warnings**:
  - Added real-time unsaved-changes tracking (`WP.state.unsavedToFile`, `WP.setUnsaved`, `#save-status` indicator, and `*` dirty marker in native desktop window title) cleared automatically upon saving/exporting `.pptx`, `.webpoint.json`, or standalone `.html`.
  - Added browser `beforeunload` warning when closing or refreshing a tab with unsaved changes.
  - Added native PowerPoint-style `FormClosing` dialog (`Yes: Export .pptx & Close` / `No: Close without saving` / `Cancel`) in `WebPoint.exe` via `WebMessageReceived` sync.
  - Added in-app `WP.confirmUnsavedAction` modal warning before replacing unsaved changes via `Ctrl+N`, `Ctrl+O`, Templates, Recent Decks, or Backstage Open.

## [1.1.1] - 2026-12-17
### Added
- **Smart Filename Auto-Ordering for Template Image Replacement**: Automatically sorts and arranges bulk-uploaded or dropped images named `image 1, image 2, ...`, `1, 2, 3, ...`, or `run 1, run 2, run 3, ...` into slide order using natural numeric comparison (`WP.compareImageFilenames` / `WP.mapNamedImagesToSlots`).
- **Auto-Arrange Modes & Manual Slot Editing**: Supports `Natural Name Order`, `Match Number -> Slide #`, and `Match Number -> Slot #`, plus drag-and-drop file dropping, drag-and-drop slot swapping, quick `Pos #` jump dropdown, `Sort by Name`, `Up/Down`, and per-slot reset.

## [1.1.0] - 2026-12-16
### Added
- **Automated PPTX Template Wizard**: Upload any `.pptx` (or `.webpoint`) file as a reusable template stored offline in `IndexedDB`, configure which slides and images act as dynamic replacement slots, set custom slot names/order, and assign either Manual Image or CSV/TXT Data-Image slot types.
- **Ordered Image Replacement Dialog**: Visually match and reorder uploaded images (with bulk upload, up/down slot reordering, or inline CSV-to-Image generation) by slide order, then either load into the live WebPoint editor for further edits or directly export a patched `.pptx` preserving original master XML.
- **CSV / TXT Data-to-Image Generator**: Parse `.csv` or delimited `.txt` files (comma, tab, semicolon, pipe) and render crisp 2x HiDPI PNG images (Column, Bar, Line, Area, Pie, Doughnut charts, Styled Data Tables, and KPI Metric Cards) for template slots or direct slide insertion.
- **Windows "Open with" & Default App Support**: `WebPoint-Setup.exe` registers `Applications\WebPoint.exe`, `OpenWithProgids`, and `RegisteredApplications` so `.pptx`, `.ppt`, and `.webpoint` files open via Windows Explorer "Open with", with `.webpoint` set as default and optional `.pptx` default override.
- **Cross-Office Pro Features**:
  - Keynote/Canva-style **Crop to Shape** image masking (`circle`, `roundRect`, `diamond`, `hexagon`, `star5`, `triangle`).
  - PowerPoint 365 **Convert Text to SmartArt** 1-click conversion from bullet lists.
  - Canva/Pitch-style **Brand Kit** manager (save and apply brand palette & font across all slides).
  - Google Slides-style **Version History** checkpoints stored in `IndexedDB`.
  - **Eyedropper** color sampling (`window.EyeDropper`), **Microphone Voiceover Narration** recorder, and **4-Slide Handout Printing** with speaker note lines.
- **Persistent Dark Theme**: Added 1-click Titlebar Dark/Light toggle with `localStorage` persistence and OS theme detection, plus dark-mode scrollbars and form controls.
- **Full PowerPoint Keyboard & Mouse Shortcuts**: Added `Ctrl+M` New Slide, `Ctrl+Shift+D` Duplicate Slide, `Ctrl+Drag` duplicate-on-the-fly, `Shift+Drag` orthogonal lock, `Alt+Drag` snap bypass, `Ctrl+Resize` center-anchored resize, `Ctrl+Wheel` zoom, `F1` Shortcuts Cheat Sheet, `Shift+F3` cycle case, `Alt+F5` Presenter View, `<Number>+Enter` slide jump, `G` slide grid, and Slide Show right-click context menu.
- **Version Metadata**: Added `VERSION`, `CHANGELOG.md`, and `v1.1.0` display across UI, Backstage, `app.manifest`, `WebPoint.exe`, and `WebPoint-Setup.exe`.

### Fixed
- **HiDPI / Resolution Fix**: Enabled Per-Monitor V2 DPI awareness (`app.manifest` + `SetProcessDpiAwarenessContext` + `AutoScaleMode.Dpi`) in `WebPoint.exe` and `WebPoint-Setup.exe`, generated a crisp multi-resolution (`16–128 px`) `.ico` icon, upgraded Titlebar and Ribbon buttons to crisp Fluent vector SVGs, and upgraded PNG & CSV chart exports to 2x HiDPI resolution.
- **PPTX Import Fidelity**: Improved OpenXML importer to resolve `ppt/theme/theme1.xml` scheme colors, gradient fills, shape outlines, tables, per-slide image relationship IDs, and speaker notes.

## [1.0.0] - 2026-12-16
### Added
- Initial standalone offline HTML (`WebPoint.html`), portable desktop app (`WebPoint.exe`), and Windows installer (`WebPoint-Setup.exe`).
- Full PowerPoint Ribbon UI (`File`, `Home`, `Insert`, `Draw`, `Design`, `Transitions`, `Animations`, `Slide Show`, `Review`, `View`, and contextual tabs).
- 44 SVG AutoShapes, 16 Vector Icons, WordArt, 7 SVG Chart types, 6 SmartArt layouts, Tables, Freehand Ink, 8 Themes with Variants, 16 Transitions (including Morph), 18 Animations, Presenter View, Rehearse Timings, `.pptx` import/export, standalone playable `.html`, `.png`/`.svg`/PDF/WebM exports.
