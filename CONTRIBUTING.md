# Contributing to Chexcel

Thanks for helping. Bug reports, ideas and pull requests are all welcome.

## Reporting a bug

Please include:
- your Excel version and whether it is 32- or 64-bit;
- the steps to reproduce the bug;
- the end of the log file, `%LOCALAPPDATA%\Chexcel\chexcel.log`.

Please don't attach workbooks that contain confidential data. A small workbook made up to show the problem is ideal.

## Development

1. Install the .NET 8 SDK. A per-user install is fine.
2. Build with `.\tools\build.ps1`.
3. Run `.\tools\dev-excel.ps1 -Workbook <path>`. This opens a separate Excel instance with your build loaded. `.\tools\dev-restart.ps1` stops only the dev instances.
4. Run the tests with `dotnet test .\tests\Chexcel.Tests`.

## Guidelines

Code:
- Put logic in the Excel-independent folders where you can (`Formula/`, `Dependencies/`, `Compare/SheetDiff.cs`, `Mapping/Classifier.cs`), and add unit tests for it.
- Make Excel (COM) calls only on Excel's main thread. From WPF windows, go through `ExcelAsyncUtil.QueueAsMacro`.
- Read and write whole ranges as arrays, not cell by cell.
- Anything that changes a workbook should record an undo step with `UndoManager`.

Usability:
- Keep the add-in installable without administrator rights.
- New commands need a ribbon button, an entry in the Settings hotkey list and a line in `tools/dist/README.txt`.
- Hotkeys are optional.

Text:
- Keep UI text short and plain.

## Licence

By contributing, you agree that your contributions will be licensed under the MIT Licence in [LICENSE](LICENSE).
