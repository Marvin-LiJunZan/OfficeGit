using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

[assembly: AssemblyTitle("OfficeGit Setup")]
[assembly: AssemblyProduct("OfficeGit")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace OfficeGitSetup
{
    public sealed class SetupForm : Form
    {
        private readonly TextBox logBox;
        private readonly Button installBtn;
        private readonly Button uninstallBtn;
        private readonly Button closeBtn;

        public SetupForm()
        {
            Text = "OfficeGit 1.0.0  ·  PowerPoint / Excel / Visio";
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96,96);
            Size = new Size(580, 440);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(246, 244, 239);
            Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular, GraphicsUnit.Point);

            var header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 84,
                BackColor = Color.White,
                Padding = new Padding(20, 14, 20, 12)
            };
            var title = new Label
            {
                Text = "OfficeGit   /   安装三个 Office 加载项",
                Font = new Font("Microsoft YaHei UI", 12f, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.FromArgb(35, 31, 27),
                AutoSize = true,
                Location = new Point(20, 16)
            };
            var sub = new Label
            {
                Text = "仅为当前用户安装。要同时安装 WordGit，请使用完整 ZIP 包。",
                ForeColor = Color.FromArgb(114, 106, 96),
                AutoSize = true,
                Location = new Point(20, 48)
            };
            header.Controls.Add(title);
            header.Controls.Add(sub);

            logBox = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(35, 31, 27),
                Font = new Font("Consolas", 9f),
                Location = new Point(20, 100),
                Size = new Size(524, 214),
                Text = "本安装程序包含\r\n\r\n  PPTGit      幻灯片与备注对比\r\n  ExcelGit    单元格与公式对比\r\n  VisioGit    形状文字与连线对比\r\n\r\n同时配置当前用户的 Git 文档差异驱动。\r\nWordGit 由 QTH1225 独立开发，随完整 ZIP 包提供。"
            };

            installBtn = MakeBtn("安装或更新", true);
            installBtn.SetBounds(184, 330, 148, 36);
            installBtn.Click += (s, e) => RunAction(false);

            uninstallBtn = MakeBtn("卸载插件", false);
            uninstallBtn.SetBounds(340, 330, 104, 36);
            uninstallBtn.Click += (s, e) => RunAction(true);

            closeBtn = MakeBtn("关闭", false);
            closeBtn.SetBounds(452, 330, 92, 36);
            closeBtn.Click += (s, e) => Close();

            logBox.TabStop = false;
            Controls.AddRange(new Control[] { header, logBox, installBtn, uninstallBtn, closeBtn });
            ActiveControl = installBtn;
        }

        private static Button MakeBtn(string text, bool primary)
        {
            var b = new Button { Text = text, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
            if (primary)
            {
                b.BackColor = Color.FromArgb(184, 67, 46);
                b.ForeColor = Color.White;
                b.Font = new Font("Microsoft YaHei UI", 9.25f, FontStyle.Bold);
                b.FlatAppearance.BorderSize = 0;
            }
            else
            {
                b.BackColor = Color.White;
                b.ForeColor = Color.FromArgb(35, 31, 27);
                b.FlatAppearance.BorderColor = Color.FromArgb(223, 217, 206);
                b.FlatAppearance.BorderSize = 1;
            }
            return b;
        }

        private void RunAction(bool uninstall)
        {
            installBtn.Enabled = uninstallBtn.Enabled = false;
            try
            {
                string output;
                int code = InstallerPayload.Execute(uninstall, out output);
                logBox.Text = output + "\r\n\r\n" + (code == 0
                    ? (uninstall ? "✅ 已完成卸载（原有版本仓库数据已安全保留）。" : "✅ 安装成功！重新打开 PowerPoint / Excel / Visio 即可看到顶部 PPTGit / ExcelGit / VisioGit 选项卡。")
                    : "❌ 操作返回非零状态码: " + code);
            }
            catch (Exception ex)
            {
                logBox.Text = "执行异常:\r\n" + ex.Message;
            }
            finally
            {
                installBtn.Enabled = uninstallBtn.Enabled = true;
            }
        }
    }

    internal static class InstallerPayload
    {
        public static int Execute(bool uninstall, out string output)
        {
            var stageDir = Path.Combine(Path.GetTempPath(), "OfficeGit-Setup-" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(stageDir);
            Directory.CreateDirectory(Path.Combine(stageDir, "bin"));
            Directory.CreateDirectory(Path.Combine(stageDir, "scripts"));

            try
            {
                ExtractResource("OfficeGit.Payload.OfficeGit.dll", Path.Combine(stageDir, @"bin\OfficeGit.dll"));
                ExtractResource("OfficeGit.Payload.officegit-cli.exe", Path.Combine(stageDir, @"bin\officegit-cli.exe"));
                ExtractResource("OfficeGit.Payload.install.ps1", Path.Combine(stageDir, @"scripts\install.ps1"));

                var args = "-NoProfile -ExecutionPolicy Bypass -File \"" + Path.Combine(stageDir, @"scripts\install.ps1") + "\""
                    + (uninstall ? " -Uninstall" : "");
                var psi = new ProcessStartInfo
                {
                    FileName = "powershell.exe",
                    Arguments = args,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8
                };
                using (var proc = Process.Start(psi))
                {
                    var so = proc.StandardOutput.ReadToEnd();
                    var se = proc.StandardError.ReadToEnd();
                    proc.WaitForExit(30000);
                    output = (so + "\r\n" + se).Trim();
                    return proc.ExitCode;
                }
            }
            finally
            {
                try { Directory.Delete(stageDir, true); } catch (Exception) { }
            }
        }

        public static void VerifyEmbeddedResources()
        {
            var asm = Assembly.GetExecutingAssembly();
            foreach (var name in new[] { "OfficeGit.Payload.OfficeGit.dll", "OfficeGit.Payload.officegit-cli.exe", "OfficeGit.Payload.install.ps1" })
            {
                using (var s = asm.GetManifestResourceStream(name))
                {
                    if (s == null || s.Length == 0)
                        throw new InvalidOperationException("安装包缺少内嵌资源: " + name);
                }
            }
        }

        private static void ExtractResource(string resName, string destPath)
        {
            var asm = Assembly.GetExecutingAssembly();
            using (var s = asm.GetManifestResourceStream(resName))
            {
                if (s == null) throw new InvalidOperationException("未找到资源: " + resName);
                using (var fs = File.Create(destPath))
                {
                    s.CopyTo(fs);
                }
            }
        }
    }

    public static class SetupMain
    {
        [STAThread]
        public static int Main(string[] args)
        {
            try { Console.OutputEncoding = new UTF8Encoding(false); } catch (IOException) { }
            if (args != null && args.Length > 0)
            {
                var cmd = args[0].ToLowerInvariant();
                if (cmd == "/verify")
                {
                    InstallerPayload.VerifyEmbeddedResources();
                    Console.WriteLine("PASS: OfficeGit Setup embedded payload verified.");
                    return 0;
                }
                if (cmd == "/silent" || cmd == "/install")
                {
                    string outText;
                    int code = InstallerPayload.Execute(false, out outText);
                    Console.WriteLine(outText);
                    return code;
                }
                if (cmd == "/uninstall")
                {
                    string outText;
                    int code = InstallerPayload.Execute(true, out outText);
                    Console.WriteLine(outText);
                    return code;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm());
            return 0;
        }
    }
}
