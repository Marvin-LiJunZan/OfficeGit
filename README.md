# OfficeGit

**给 Word、PowerPoint、Excel 和 Visio 文档保存版本，查清每次改了什么。**

[完整安装提示词](INSTALL_PROMPT.md) · [查看 54 秒演示](promo/OfficeGit-Bilibili-Promo-1080p.mp4) · [English](README.en.md) · [WordGit 原项目](https://github.com/QTH1225/WordGit)

一份实验台账，两次统计结果。打开 ExcelGit 的版本对比，选中 D11，就能看到公式从 `AVERAGE(D2:D9)` 改成了 `MEDIAN(D2:D9)`。同一批改动还把 D9 从 92.1 调到了 93.6。

![ExcelGit 对比窗口，D11 的平均值公式改成中位数](docs/assets/real-excelgit-diff.png)

以上及下方图片均为 Windows 实机截图。文档和数值是演示样例。差异窗口使用示例文档的首个 Git 快照和当前版本生成。

## 安装

需要 Windows 10/11、桌面版 Microsoft Office、.NET Framework 4.8 和 Git for Windows。Visio 需要单独安装。保存文档并退出 Office 和 WPS 后再操作。

| 你想安装什么 | 怎么做 |
| --- | --- |
| Word、PowerPoint、Excel、Visio 四件套 | 从 [Releases](https://github.com/Marvin-LiJunZan/OfficeGit/releases) 下载 `OfficeGit-1.0.0-windows.zip`，核对 SHA-256，解压后双击 `Install.cmd` |
| 仅 PPTGit、ExcelGit、VisioGit | 运行 `OfficeGit-1.0.0-Setup.exe` |
| 仅 WordGit | 从仓库或完整 ZIP 运行 `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install-wordgit.ps1` |
| 已下载仓库源码 | 在仓库根目录运行 `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\suite.ps1`，首次运行会本地编译 |

[查看三件套安装向导](docs/assets/real-setup-wizard.png) · [复制给 AI 的安装步骤](INSTALL_PROMPT.md)

完整包安装时会先校验内置 WordGit，再为当前用户注册加载项，并配置 Git 的全局文档差异驱动。重新打开应用后，在功能区找对应的选项卡。只想检查 WordGit 环境时，给 `suite.ps1` 加上 `-CheckOnly`。卸载四件套请运行 ZIP 中的 `Uninstall.cmd`，仅卸载单独安装的三个插件可运行安装向导。卸载后历史仓库仍保存在本机。

## 在 Office 中对比两个版本

1. 将文档保存为现代 Office 格式，在对应的加载项里提交第一份快照。
2. 修改内容并保存。打开版本历史，选中要比较的旧版本。
3. 查看新增、修改和删除的条目。PPTGit、ExcelGit 和 VisioGit 支持从可定位的差异跳回文档。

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
