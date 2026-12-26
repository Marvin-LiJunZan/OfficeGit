# OfficeGit

**给 Word、PowerPoint、Excel 和 Visio 文档保存版本，查清每次改了什么。**

[完整安装提示词](INSTALL_PROMPT.md) · [查看 54 秒演示](promo/OfficeGit-Bilibili-Promo-1080p.mp4) · [English](README.en.md) · [WordGit 原项目](https://github.com/QTH1225/WordGit)

一份实验台账，两次统计结果。打开 ExcelGit 的版本对比，选中 D11，就能看到公式从 `AVERAGE(D2:D9)` 改成了 `MEDIAN(D2:D9)`。同一批改动还把 D9 从 92.1 调到了 93.6。

![ExcelGit 对比窗口，D11 的平均值公式改成中位数](docs/assets/real-excelgit-diff.png)

应用窗口截图使用 Windows 上的演示文档。下方另附新版侧栏控件的测试截图。

## 安装

需要 Windows 10/11、桌面版 Microsoft Office、.NET Framework 4.8 和 Git for Windows。Visio 需要单独安装。保存文档并退出 Office 和 WPS 后再操作。

| 你想安装什么 | 怎么做 |
| --- | --- |
| Word、PowerPoint、Excel、Visio 四件套 | 从 [Releases](https://github.com/Marvin-LiJunZan/OfficeGit/releases) 下载 `OfficeGit-1.1.0-windows.zip`，核对 SHA-256，解压后双击 `Install.cmd` |
| 仅 PPTGit、ExcelGit、VisioGit | 运行 `OfficeGit-1.1.0-Setup.exe` |
| 仅 WordGit | 从仓库或完整 ZIP 运行 `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install-wordgit.ps1` |
| 已下载仓库源码 | 在仓库根目录运行 `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\suite.ps1`，首次运行会本地编译 |

[查看三件套安装向导](docs/assets/real-setup-wizard.png) · [复制给 AI 的安装步骤](INSTALL_PROMPT.md)

完整包安装时会先校验内置 WordGit，再为当前用户注册加载项，并配置 Git 的全局文档差异驱动。重新打开应用后，在功能区找对应的选项卡。只想检查 WordGit 环境时，给 `suite.ps1` 加上 `-CheckOnly`。卸载四件套请运行 ZIP 中的 `Uninstall.cmd`，仅卸载单独安装的三个插件可运行安装向导。卸载后历史仓库仍保存在本机。

## 查历史、对比和还原

PPTGit、ExcelGit 和 VisioGit 1.1 新增双选对比、只读预览和撤销还原。已装 1.0 的用户可关闭 Office 后直接运行新三件套安装程序，原有本机版本库会保留。Word 继续使用原版 WordGit 0.15.2。

先保存文档，在功能区点 **一键提交快照**。每次要保留一个版本时再提交一次。打开 **版本历史侧栏**，可以看到每次提交的说明、时间、作者和版本号。

| 想做什么 | 在侧栏怎么操作 |
| --- | --- |
| 看旧稿 | 选一版，点 **只读预览** 查看提取的内容。需要完整排版时点 **另存旧版**，用 Office 打开新副本。 |
| 和手头的稿子比 | 选一版，点 **对比当前稿**。插件先保存当前稿，再显示修改前后的内容。双击可定位的条目可跳回文档。 |
| 比较任意两次提交 | 按住 **Ctrl** 选两版，点 **对比两版**。可以跨过中间版本，按从旧到新的方向查看，不会保存或替换当前稿。 |
| 恢复旧稿 | 只选目标版本，点 **还原此版**，核对文件名和版本号后确认。插件保存并关闭文档，为尚未提交的改动创建保护快照，再写入旧稿、提交为新版本并重新打开。 |
| 撤销还原 | 当该文档最近一次提交是还原时，点 **撤销还原**。如果已经提交过其他版本，可在历史中选择还原前的版本再还原。 |

**回到最新** 只会选中最新记录。项目仓里若当前文档本身已有暂存改动，需先处理这份文档的暂存状态。其他文件的暂存内容不受还原影响。

下图来自 1.1 版 ExcelGit 侧栏控件测试。第一版与第三版同时选中，D9 的数值和 D11 的公式都发生了变化。

![ExcelGit 侧栏中跨版本对比历史快照](docs/assets/real-history.png)

<details>
<summary>命令行操作示例</summary>

在安装目录运行以下命令。将示例版本号换成 `history` 列出的编号。还原和撤销前请先关闭目标文档。

```powershell
.\officegit-cli.exe history "实验台账.xlsx"
.\officegit-cli.exe preview "实验台账.xlsx" 4021882
.\officegit-cli.exe compare "实验台账.xlsx" 4021882 3c107c3
.\officegit-cli.exe export "实验台账.xlsx" 4021882 "旧稿.xlsx"
.\officegit-cli.exe restore "实验台账.xlsx" 4021882 --confirm
.\officegit-cli.exe undo-restore "实验台账.xlsx" --confirm
```

</details>

## 各应用对比示例

### PowerPoint · 从一页到三页

[查看 PowerPoint 窗口](docs/assets/real-pptgit-window.png)。初稿只有封面，后来修改了封面并加了两页。选中新增的第 2 页，右下方就能看到新增的文字。

![PPTGit 逐页对比](docs/assets/real-pptgit-diff.png)

### Excel · 核对数值和公式

下图是开头差异报告对应的工作簿。D11 的公式栏显示中位数函数。当前版本每张工作表逐格跟踪前 1,500 个非空单元格，超出部分仅做汇总。

![Excel 实际工作簿和 ExcelGit 选项卡](docs/assets/real-excelgit-window.png)

### Visio · 核对流程节点

[查看 Visio 画布](docs/assets/real-visiogit-window.png)。节点 2 从随机划分改为按 MixID 分组。下方两栏可以直接核对新旧文本与位置。

![VisioGit 节点对比](docs/assets/real-visiogit-diff.png)

### Word · 原版 WordGit

感谢 [QTH1225/WordGit](https://github.com/QTH1225/WordGit) 作者及所有贡献者。Word 选项卡由原项目提供。仓库已收录原版 0.15.2 安装程序、对应源码、许可证与校验值，详情见 [第三方说明](third_party/WordGit/NOTICE.md)。[观看原作者的 B 站介绍](https://www.bilibili.com/video/BV1Z6kUztE9r)。

![Microsoft Word 中的 WordGit 选项卡](docs/assets/real-wordgit-window.png)

OfficeGit 自带的 OpenXML 引擎也能对比 DOCX。[查看该引擎的段落对比窗口](docs/assets/real-officegit-diff.png)。

## 版本保存在哪里

PPTGit、ExcelGit 和 VisioGit 默认将本地快照保存在 `%LOCALAPPDATA%\OfficeGit\repos`，另存一份可搜索的文本摘要。文档已在 Git 项目中时，可以选择项目仓模式，提交只包含当前文档。WordGit 的历史由原项目单独管理。

语义对比按文档结构提取文本、数值和公式，部分版式与图形变化可能无法呈现。重要原稿请另做备份。远程推送前请核对仓库地址和历史内容。

## 开发与许可

见 [构建与测试指南](CONTRIBUTING.md)。OfficeGit 自有代码使用 [MIT 许可证](LICENSE)。独立分发的 WordGit 保留 [GPL-3.0 许可证](third_party/WordGit/LICENSE)。
