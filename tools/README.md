# tools

PowerShell scripts for building, packaging and testing Chexcel. Run them from the repository root or from this folder.

## Build and release
| Script | Purpose |
|---|---|
| `build.ps1` | Builds the add-in (Release) with the .NET SDK. |
| `package.ps1` | Builds and writes `dist\Chexcel-<version>-Setup.exe`, a manual-install folder, a zip and `Chexcel-<version>-SHA256.txt`. The version comes from `src\Chexcel\Chexcel.csproj`. Pushing a `v<version>` tag runs the same script on GitHub and creates a draft release. |
| `make-icon.ps1` | Regenerates the installer icon from the ribbon icon set. |
| `dist\` | Files shipped in the package: `README.txt`, `Install.cmd` / `Uninstall.cmd`, `setup.ps1`. |

## Install on this machine
| Script | Purpose |
|---|---|
| `install.ps1` / `uninstall.ps1` | Per-user install / removal of the current build (Excel closed). |
| `verify-install.ps1` | Checks the installed add-in matches the build and is registered. |

## Development
| Script | Purpose |
|---|---|
| `dev-excel.ps1 -Workbook <path>` | Starts a separate Excel process with the dev build and the given workbooks. |
| `dev-restart.ps1` | Stops only dev Excel instances (never your own Excel). |

To preview Office's built-in icons (imageMso) when choosing ribbon images, put the names one per line in `chexcel-imagemso.txt` next to the dev `.xll` (`test\dev\`) and run the macro `Chexcel_ImageMsoSheet` in dev Excel. It writes `chexcel-imagemso.png` (light and dark bands) and lists unknown names in `chexcel-imagemso-missing.txt`.

## Automated tests in a hidden Excel
`edit-test.ps1`, `map-test.ps1`, `deltas-test.ps1`, `chart-test.ps1` and `selftest.ps1 -Workbook <path>` (dependency index against Excel's own).

## Test data
These write to the git-ignored `test\` folder, apart from `extract-formulas.ps1`, which writes to `tests\Chexcel.Tests\Data`.

| Script | Purpose |
|---|---|
| `extract-formulas.ps1 -Workbook <path>` | Writes the formula corpus `tests\Chexcel.Tests\Data\corpus_formulas.tsv` (git-ignored) used by the corpus unit tests. |
| `make-synthetic.ps1` | Builds a large synthetic model for performance testing. |
| `make-compare-test.ps1 -Source <path>` | Makes a revised copy of a model with known edits (a row inserted, an input and a formula changed) for testing Compare. |
| `make-error-test.ps1`, `make-macro-test.ps1` | Build small test workbooks for Trace Error and the Macro explorer. |
| `make-style-test.ps1`, `make-bloat-test.ps1` | Build test workbooks for Tidy Styles (unused and duplicate styles and number formats; `-Verify` checks cells kept their look). |

Scripts that work on a model take `-Workbook` (or `-Source`): use a workbook of your own. Test workbooks stay in the git-ignored `test\` folder, so private models are never committed.
