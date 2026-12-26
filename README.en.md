# OfficeGit

[简体中文](README.md) · [Installation prompt](INSTALL_PROMPT.md) · [54-second walkthrough](promo/OfficeGit-Bilibili-Promo-1080p.mp4)

OfficeGit saves local Git snapshots for PowerPoint, Excel and Visio. The full Windows bundle also includes the original [WordGit](https://github.com/QTH1225/WordGit) add-in for Word.

In this sample workbook, cell D11 changed from AVERAGE to MEDIAN. The same comparison shows that D9 changed from 92.1 to 93.6.

![ExcelGit showing a formula change in D11](docs/assets/real-excelgit-diff.png)

## Install on Windows

Install desktop Microsoft Office, .NET Framework 4.8 and Git for Windows first. Save your work and close Office and WPS.

- For all four add-ins, download the Windows ZIP from [Releases](https://github.com/Marvin-LiJunZan/OfficeGit/releases), verify SHA-256, extract it and run `Install.cmd`. Run `Uninstall.cmd` to unregister the suite.
- The standalone setup EXE installs PPTGit, ExcelGit and VisioGit only.
- From a source checkout, run `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\suite.ps1`. This installs for the current user and configures a global Git textconv driver for Office files.

## Compare and restore snapshots

Version 1.1 adds these controls to PPTGit, ExcelGit and VisioGit. Close Office and run the new standalone installer to upgrade 1.0 and keep your local history. Word uses the bundled upstream WordGit add-in.

- Save the file and commit a snapshot at each milestone. Open the history pane and select one snapshot for a read-only content preview, export to a new file, or comparison with the current document. Comparing with the current document saves it first.
- Hold **Ctrl** to select two snapshots, including non-adjacent ones. **Compare** shows older content on the left and newer content on the right without saving the current file.
- Select one revision and confirm **Restore**. The add-in saves and closes the file, snapshots pending edits, then records the restored file as a new commit and reopens it. Resolve staged edits to this document first in project mode.
- **Undo restore** is available while the latest commit for this file is a restore. Later you can still restore any previous snapshot from history.

[View the ExcelGit 1.1 history pane with two selected snapshots](docs/assets/real-history.png)

## Screenshots from Windows

The demo files use sample data. Each comparison uses an actual Git snapshot and the current document.

| Application | In Office | Compare versions |
| --- | --- | --- |
| PowerPoint | [Slides](docs/assets/real-pptgit-window.png) | [Two new slides and one edit](docs/assets/real-pptgit-diff.png) |
| Excel | [Workbook](docs/assets/real-excelgit-window.png) | [Cells and formulas](docs/assets/real-excelgit-diff.png) |
| Visio | [Diagram](docs/assets/real-visiogit-window.png) | [Shape text and position](docs/assets/real-visiogit-diff.png) |
| Word | [Upstream WordGit tab](docs/assets/real-wordgit-window.png) | [OfficeGit DOCX engine](docs/assets/real-officegit-diff.png) |

PPTGit, ExcelGit and VisioGit default to local repositories under `%LOCALAPPDATA%\OfficeGit\repos`. Project mode commits only the active file. Excel comparisons track the first 1,500 populated cells per sheet individually. Keep backups of important files.

## Credits

Thanks to QTH1225 and all [WordGit contributors](https://github.com/QTH1225/WordGit). OfficeGit code uses the [MIT license](LICENSE). The bundled WordGit 0.15.2 installer and corresponding source retain their own [GPL-3.0 license and notices](third_party/WordGit/NOTICE.md).
