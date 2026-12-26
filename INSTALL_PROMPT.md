# 安装 OfficeGit 四件套

把以下内容交给有终端权限的 AI 助手。已下载 ZIP 或仓库时，附上本地路径即可。原版 WordGit 已随包提供。

```text
请在这台 Windows 电脑上安装 OfficeGit 四件套，包含 WordGit、PPTGit、ExcelGit 和 VisioGit。

1. 优先使用我提供的完整 ZIP 或源码目录。如果当前目录存在 scripts\suite.ps1，直接从这里开始。没有本地副本时，从 https://github.com/Marvin-LiJunZan/OfficeGit/releases 下载 OfficeGit-1.0.0-windows.zip 和 SHA256SUMS.txt。用 Get-FileHash -Algorithm SHA256 比对 ZIP 对应行，校验通过后解压到新目录。不要覆盖已有文件。
2. 确认已有 Git for Windows、.NET Framework 4.8 和需要使用的桌面版 Office 应用。列出未安装的宿主。若 Word、Excel、PowerPoint、Visio 或 WPS 仍在运行，提醒我保存并退出，绝不强制结束进程。
3. 在含 scripts 和 third_party 的目录执行
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\suite.ps1 -CheckOnly
   确认 WordGit 原版安装包通过 SHA-256 和上游环境检查。任何检查失败都停止并报告原因。
4. 执行
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\suite.ps1
   该脚本会注册当前用户的 Office 加载项，并设置全局 Git 文档差异驱动。无需单独下载 WordGit，也不用再运行其他安装器。
5. 检查退出码和四项注册结果，逐项报告。任何一步失败都告诉我已完成哪些操作及具体错误。提醒我重新打开对应应用确认选项卡。只有在实际打开并验证后才报告已加载。
```

## 手动安装与卸载

完整 ZIP 解压后双击 `Install.cmd`。四件套卸载用 `Uninstall.cmd`。仓库源码可使用上面的 PowerShell 命令，卸载时追加 `-Uninstall`。独立的 OfficeGit EXE 只处理 PowerPoint、Excel 和 Visio。

只需要 Word 时，在解压目录运行以下命令。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\install-wordgit.ps1
```

感谢 [QTH1225/WordGit](https://github.com/QTH1225/WordGit) 作者和贡献者。[版本、许可与配套源码](third_party/WordGit/NOTICE.md)
