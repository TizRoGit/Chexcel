# Architecture

This page explains how Chexcel is put together, for contributors. For what each feature does, see the [README](../README.md) and [tools/dist/README.txt](../tools/dist/README.txt).

## Overview

Chexcel is an [Excel-DNA](https://excel-dna.net/) add-in written in C# for .NET Framework 4.8. The build produces a packed `.xll` for 32-bit and for 64-bit Excel. The ribbon, commands and hotkeys are registered with Excel-DNA. Windows are WPF, apart from the installer and a few message boxes, which use WinForms.

```
src/Chexcel/
  Formula/          tokenizer, parser, simplifier, reference rewriting (no Excel dependency; unit tested)
  Dependencies/     dependency index for precedents / dependents (IndexManager is the Excel side)
  Explorer/         formula explorer engine, navigation, highlighting, PowerWatch
  Audit/            audit lists, Trace Error, Optimisation Report
  Compare/          sheet / workbook compare: SheetDiff aligns columns (order-free fingerprints) then rows (LCS),
                    Excel-independent; CompareReport writes the comparison report workbook
  Mapping/          formula map and cell classification
  Charts/           chart builder, chart specs, SVG export
  Editing/          editing commands, PowerFind, Focus View, file tools, Deltas, Clean Up, Tidy Styles, undo
  Formats/          number-format and style analysis of a saved workbook (Open XML, read only); value, watch and
                    search rules (no Excel dependency; unit tested)
  UI/               ribbon (Office's built-in icons, plus icons drawn in code), WPF windows
  Infrastructure/   settings, hotkeys, logging
src/Chexcel.Setup/  per-user installer (embeds both add-in builds)
tests/Chexcel.Tests xUnit tests for the Excel-independent code (net8.0)
```

## Threading

- Excel's object model (COM) is used only from Excel macro context on its main thread. Window code queues Excel work with `ExcelAsyncUtil.QueueAsMacro`.
- Chexcel's WPF windows run on Excel's main thread by default, with Excel's message loop dispatching WPF messages (`UI/UiThread.cs`). This avoids focus problems between threads. A dedicated STA thread is available as a fallback setting.
- Parsing and indexing run on background threads, using arrays read from Excel in bulk.

## Formula engine

- `Formula/Tokenizer.cs` and `Formula/Parser.cs` handle Excel's formula grammar: A1 and R1C1 references, ranges, whole rows and columns, `Sheet!` and `'Sheet name'!` prefixes, 3-D references, `[Book]Sheet!` external references, defined names, structured table references, spill `#`, and LET / LAMBDA locals.
- Each sheet's `UsedRange` formulas and values are read as one array, never cell by cell.
- A large model usually has only a few thousand distinct R1C1 formulas. Each is parsed once and the result is shifted to every cell that uses it. This keeps a million-formula workbook manageable.

## Dependency index

- `Dependencies/DependencyIndex.cs` is an inverse map from referenced ranges to the cells that depend on them, with an interval index per sheet.
- It is built in the background when a workbook opens. It is kept current from `SheetChange` events and rebuilt after structural changes such as inserted rows or renamed sheets.
- OFFSET, INDIRECT and spill references are resolved with `Worksheet.Evaluate` at their current inputs and marked as dynamic.

## Evaluating formula text safely

The explorer, Simplify, Trace Error and the dependency index evaluate parts of formulas to show values. That text comes from the workbook, which may not be trusted. `Formula/EvalGuard.cs` therefore refuses to evaluate:

- DDE links, which can start programs;
- references to files by path or URL, which can make Windows connect to another computer;
- functions that reach the network, other programs or DLLs, such as WEBSERVICE, RTD, CALL and REGISTER.ID.

Excel still calculates those cells itself, under its own security settings. Text that Chexcel copies from a workbook into its own report sheets goes through `CellText.Literal`, so it can never become a live formula.

## Changing workbooks

- Commands that change cells record an undo step first (`UndoManager` in `Editing/CellSnapshot.cs`). Chexcel's undo is then registered with Excel's Ctrl+Z.
- The formula map saves original formats in memory and in a hidden CustomXML part, so a crash doesn't lose them.
- Explorer highlighting saves each cell's fill and restores it when the cell is no longer targeted, when the explorer closes, and before the workbook is saved or closed.
- Tidy Styles reads usage from a temporary saved copy of the workbook (an Open XML package, parsed with DTDs prohibited), and deletes that copy afterwards.

## Settings and files

| What | Where |
|---|---|
| Add-in and uninstaller | `%LOCALAPPDATA%\Chexcel` |
| Excel registration | `HKCU\Software\Microsoft\Office\16.0\Excel\Options` (`OPENn` value) |
| Settings (JSON), including PowerWatch cells and PowerFind options | `%APPDATA%\Chexcel\settings.json` |
| Log | `%LOCALAPPDATA%\Chexcel\chexcel.log` |

Chexcel makes no network connections and collects no telemetry.

## Testing

- `dotnet test tests\Chexcel.Tests` runs the unit tests. Corpus tests read `tests/Chexcel.Tests/Data/corpus_formulas.tsv`, which you can extract from any model with `tools\extract-formulas.ps1`. They skip when the file is missing.
- The scripts in `tools\` drive a separate, hidden Excel instance for end-to-end checks; see [tools/README.md](../tools/README.md).
- `tools\dev-excel.ps1` starts a separate Excel process with the development build, so an installed copy can stay in use.
