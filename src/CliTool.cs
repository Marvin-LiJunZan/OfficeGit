using System;
using System.IO;
using System.Text;

namespace OfficeGit
{
    public static class CliProgram
    {
        [STAThread]
        public static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args == null || args.Length == 0)
            {
                PrintUsage();
                return 0;
            }

            string cmd = args[0].ToLowerInvariant();
            try
            {
                if (cmd == "textconv" || cmd == "inspect")
                {
                    if (args.Length < 2) { Console.Error.WriteLine("缺少文件路径参数。"); return 1; }
                    var snap = OpenXmlDiffEngine.InspectFile(args[1]);
                    Console.Write(snap.ToMarkdownTwin(Path.GetFileName(args[1])));
                    return 0;
                }
                if (cmd == "diff")
                {
                    if (args.Length < 3) { Console.Error.WriteLine("用法: officegit-cli diff <oldFile> <newFile>"); return 1; }
                    var report = OpenXmlDiffEngine.CompareFiles(args[1], args[2]);
                    Console.WriteLine(report.ToPlainText());
                    return 0;
                }
                if (cmd == "commit")
                {
                    if (args.Length < 2) { Console.Error.WriteLine("用法: officegit-cli commit <docPath> [message]"); return 1; }
                    string msg = args.Length >= 3 ? args[2] : "";
                    Console.WriteLine(GitEngine.CommitSnapshot(args[1], msg));
                    return 0;
                }
                // Git custom external diff signature: path old-file old-hex old-mode new-file new-hex new-mode
                if (args.Length == 7 && File.Exists(args[1]) && File.Exists(args[4]))
                {
                    var report = OpenXmlDiffEngine.CompareFiles(args[1], args[4]);
                    Console.WriteLine("File: " + args[0]);
                    Console.WriteLine(report.ToPlainText());
                    return 0;
                }

                // Single-arg fallback so `git config diff.officegit.textconv officegit-cli.exe` works directly!
                if (args.Length == 1 && File.Exists(args[0]))
                {
                    var snap = OpenXmlDiffEngine.InspectFile(args[0]);
                    Console.Write(snap.ToMarkdownTwin(Path.GetFileName(args[0])));
                    return 0;
                }

                PrintUsage();
                return 1;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("OfficeGit CLI 错误: " + ex.Message);
                return 1;
            }
        }

        private static void PrintUsage()
        {
            Console.WriteLine("OfficeGit CLI (PPTGit / ExcelGit / VisioGit 命令行与 Git textconv 驱动)");
            Console.WriteLine("  officegit-cli inspect <file.pptx|xlsx|vsdx>      提取 OpenXML 结构化语义快照");
            Console.WriteLine("  officegit-cli diff <oldFile> <newFile>           对比两个 Office 文档的语义差异");
            Console.WriteLine("  officegit-cli commit <file> [message]            为文档提交一个影子库或项目库快照");
            Console.WriteLine("  officegit-cli <file>                             Git textconv 模式直接输出结构化文本");
        }
    }
}
