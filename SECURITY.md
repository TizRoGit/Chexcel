# Security policy

## Supported versions

Security fixes go into the latest release. Please update to it before reporting a problem.

## Reporting a vulnerability

Please **don't open a public issue** for a security problem. Report it privately with GitHub's *Report a vulnerability* button on the repository's **Security** tab (private vulnerability reporting).

Include what you found, the steps or a small workbook that shows it, and your Excel version. You should get a reply within a week. Once a fix is released, the advisory is published with credit to you, unless you'd rather not be named.

## What Chexcel does and doesn't do

These points help you judge what is in scope:

- Chexcel installs per user, under `%LOCALAPPDATA%\Chexcel` and `HKCU`. It never asks for administrator rights.
- It makes no network connections and collects no telemetry.
- It reads and changes only the workbooks open in Excel, and only when you run a command. The dependency index reads formulas in the background after a workbook opens; it doesn't change anything.
- To show values, Chexcel evaluates parts of formulas. It refuses to evaluate text that could reach outside Excel: DDE links, file paths and URLs, and functions such as WEBSERVICE, RTD and CALL. See `src/Chexcel/Formula/EvalGuard.cs`.
- The Macro explorer runs a VBA macro only when you choose *Run selected* and confirm.
- Release downloads list their SHA-256 checksums. The installer is not code-signed yet, so check the checksum if you got the file from anywhere other than this repository's Releases page.
