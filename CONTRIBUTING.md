## 构建与验证

使用 Windows PowerShell 5.1、.NET Framework 4.8 和 Git for Windows。在仓库根目录运行以下命令。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\smoke_test.ps1 -Headless
```

打包会验证 WordGit 两个文件的校验值，并在 `dist` 下创建 EXE、完整 ZIP 和校验清单。无界面测试在临时目录验证四类文档和项目仓提交范围。去掉 `-Headless` 会额外检查已安装的 COM 类、Visio 与 Excel，需本机已安装 Office 且 COM 指向 Microsoft Office。

## 演示素材

`scripts/CaptureRealScreenshots.cs` 结合本机 Office 和 Git 快照生成演示窗口，截图先写入 `bin/captures`。发布前检查窗口内容并排除账号名、标题栏和其他个人信息。使用 `python scripts/make_promo.py` 从审核后的 `docs/assets/real-*.png` 和仓库配乐重新构建视频。需带 drawtext 的 FFmpeg 或 imageio-ffmpeg、Windows 微软雅黑字体。

## 提交规范

文档操作必须保留用户正在编辑的其他文件与暂存状态。项目仓提交必须限定目标路径。不要将测试文档、个人 Git 仓库、日志或本机配置提交到项目。
