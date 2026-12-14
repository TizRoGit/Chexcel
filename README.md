# Chexcel

A free, open-source model-auditing and productivity add-in for Microsoft Excel on Windows, for people who build and review financial models. It brings together the kinds of tools found in formula explorers, audit kits and banking productivity add-ins: a keyboard-driven formula explorer, formula maps, sheet and workbook compare, formula simplification, auto-colouring and optional keyboard shortcuts.

Excel 2016 or later / Microsoft 365, 32- or 64-bit. Installs per user: **no administrator rights needed**.

![The Chexcel ribbon tab](docs/images/ribbon.png)

## Screenshots

**Formula explorer**: the formula as a tree, with each referenced cell's value and row label. The cells being explored are highlighted on the sheet.

![Formula explorer showing the precedents of a cash flow cell](docs/images/explorer.png)

**Formula Map**: every cell coloured by what it holds (input, calculation, link from another sheet, formula with a hard-coded number), with a count of each.

![Formula Map with its legend](docs/images/formula-map.png)

**SuperWatch**: key cells with their row labels, live values and the change since a baseline, here after a price input was changed.

![SuperWatch showing five watched cells and their changes](docs/images/superwatch.png)

**SuperFind**: every match at once with its row label, across the whole workbook.

![SuperFind listing every formula that uses the Inputs sheet](docs/images/superfind.png)

## Features

| Group | What it does |
|---|---|
| **Explore** | Formula explorer for precedents and dependents. The formula is shown as a tree that reads like a sentence (operators in a gutter: × ÷ + −), with the row label and value of every referenced cell, the active branch of IF / IFS / CHOOSE / IFERROR / MIN / MAX in bold, drill-through to other cells and sheets, highlight on the grid (temporary fills, restored when the explorer closes), back / forward, pathfinder. Select a range to list its precedents or dependents outside it. **Drill down**: every typed-in input the selected cells depend on, through all their formulas, with row labels and values. **Drill up**: every final output they feed. **Comments**: every comment and note in the workbook with author, replies and row label; select one to go to it. Uses its own dependency index, so it sees across sheets and is fast on models with a million formulas. **SuperWatch**: a watch window that keeps each cell's row label and period, with live values, change since a baseline and go to cell; a workbook's watches clear when it closes. **SuperFind**: a fuller Ctrl+F, every match at once with its row label, across formulas, values, notes and names, in a sheet, workbook or all open workbooks; number ranges and regex; select or replace the matches. |
| **Formula** | **Simplify**: lookups resolved to the cell they return, references replaced by current values (`IF(A1=B1,C1,D1)` → `IF(1=2,3,4)`), names → cells, unused branches removed, constant arithmetic folded; live preview, undoable write. **Prune**: keep only the branch in use. Wrap in IFERROR, toggle `$` anchoring. |
| **Edit** | Paste Duplicate (exact formulas; links within the copied block move with it) and Paste Link, both after a normal Ctrl+C. Smart Fill, Flip Sign, Copy Sum, multi-step Undo (Excel's Ctrl+Z also works). |
| **Format** | Auto-Colour by cell type, with a colour chosen per type. Highlight (chosen fill and text colour). Number-format and font-colour cyclers, Centre Across Selection, Symbols. |
| **Audit** | Formula Map with exact format restore, Trace Error, Compare (two sheets or workbooks; inserted rows and columns lined up; comparison report workbook with a summary per sheet and a sheet of differences for each), unique formulas, hardcoded numbers in formulas, external links, unused inputs, dead calculations, calculation flow, names manager, Deltas sheet (choose the start cell; red tabs), Export for AI (the workbook as one text file an AI assistant can read, for questions, reviews or reconciliations; nothing is sent anywhere). |
| **Tools** | Macro explorer, Chart Builder (column, bar, line, area, column / line and area / line combos, pie, doughnut, scatter, bridge, football field; optional dynamic ranges), Export chart as SVG, Clean Up (zoom level of your choice), Tidy Styles and Number Formats (delete unused styles and formats, merge duplicate styles and formats), Sheet Index, Optimisation Report (volatile formulas, conditional formats, unused space per sheet), Unapply Names, delete comments and notes, unhide / re-hide sheets, toggle gridlines and R1C1. Focus View (collapse the ribbon to its tabs, keep the Quick Access Toolbar, hide the bars and headings; again to restore). File: show in folder, copy file path, duplicate file. |

No keyboard shortcuts are set by default. Set your own in **Chexcel → Settings**, or click **Suggested keys** there for a ready-made Ctrl+Alt set (listed in the [user guide](docs/USER-GUIDE.txt)).

## Install

**[Download the latest release](https://github.com/TizRoGit/Chexcel/releases/latest)**, then pick one of the two ways below. Use one or the other, not both. Neither needs administrator rights.

### Option 1: installer (simplest)

1. Download `Chexcel-<version>-Setup.exe` and close Excel.
2. Run it. Windows may say "Windows protected your PC" because the installer isn't code-signed: click **More info**, then **Run anyway**.
3. Click **Install**. It picks 32- or 64-bit for you. Start Excel and the **Chexcel** tab appears.

To uninstall: Windows Settings → Apps → Installed apps → Chexcel → Uninstall.

### Option 2: add-in file only (no installer)

1. Check your Excel: **File → Account → About Excel** says 64-bit or 32-bit.
2. Download `Chexcel64.xll` (64-bit) or `Chexcel32.xll` (32-bit).
3. Move it to a folder it can stay in, such as `Documents\Chexcel`. Excel loads it from there each time.
4. **Unblock it**: right-click the file → **Properties** → tick **Unblock** → **OK**. Without this, Excel blocks add-ins downloaded from the internet.
5. In Excel: **File → Options → Add-ins**, set **Manage** to **Excel Add-ins**, click **Go…**, then **Browse…** and pick the file. Make sure **Chexcel** is ticked and click **OK**.

To update, close Excel, replace the file and unblock the new one. To remove, untick Chexcel in the same Add-ins box.

### Checking a download

Each release lists SHA-256 checksums. To check a file, run `Get-FileHash <file>` in PowerShell and compare.

## Privacy and security

- Chexcel works entirely on your computer. It makes **no network connections** and collects **no telemetry**.
- It installs per user (`%LOCALAPPDATA%\Chexcel` and `HKCU`, or just the folder you choose for the .xll) and never needs administrator rights.
- It reads workbooks only when you use it, apart from a background index of formulas that changes nothing. Every command that edits cells can be undone.
- Formula text from workbooks is treated as untrusted: Chexcel never evaluates DDE links, file paths or URLs, or functions such as WEBSERVICE and RTD.
- Settings are in `%APPDATA%\Chexcel\settings.json` and a log is kept in `%LOCALAPPDATA%\Chexcel\chexcel.log`. Both stay on your computer.

To report a security problem, see [SECURITY.md](SECURITY.md).

## Build from source

Requirements: Windows, the [.NET 8 SDK](https://dotnet.microsoft.com/download) (a per-user install is fine) and Excel for testing. No Visual Studio needed: the add-in targets .NET Framework 4.8 through NuGet reference assemblies.

```powershell
.\tools\build.ps1          # builds the add-in (Release)
.\tools\package.ps1        # builds and writes dist\Chexcel-<version>-Setup.exe and the .xll files
dotnet test .\tests\Chexcel.Tests
```

`tools\dev-excel.ps1 -Workbook <path>` starts a separate Excel instance with the development build loaded, so an installed copy can stay in use. See [tools/README.md](tools/README.md) for the other scripts.

## Project layout

```
src/Chexcel/            the add-in (Excel-DNA, C#, net48)
  Formula/              tokenizer, parser, simplifier (no Excel dependency; unit tested)
  Dependencies/         dependency index for precedents / dependents
  Explorer/             formula explorer engine
  Audit/ Compare/ Export/ Mapping/ Charts/ Editing/   features
  UI/                   ribbon, icons, WPF windows
  Infrastructure/       settings, hotkeys, threading, logging
src/Chexcel.Setup/      per-user installer (WinForms, embeds both add-in builds)
tests/Chexcel.Tests/    xUnit tests for the Excel-independent code
tools/                  build, package, install and test scripts
docs/ARCHITECTURE.md    how it fits together (threading, formula engine, dependency index)
```

Tests marked as corpus tests read `tests/Chexcel.Tests/Data/corpus_formulas.tsv`, extracted from a real model with `tools\extract-formulas.ps1`. That file is not in the repository; the tests skip when it is missing.

## Contributing

Issues and pull requests are welcome. See [CONTRIBUTING.md](CONTRIBUTING.md) and [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

## Licence

MIT, see [LICENSE](LICENSE). Third-party components (Excel-DNA, ExcelDna.Interop) are listed in [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt).

Chexcel is an independent, non-commercial project. Its source code, icons and interface are original. It is not affiliated with, endorsed by or sponsored by Microsoft. Microsoft, Excel and Office are trademarks of the Microsoft group of companies.
