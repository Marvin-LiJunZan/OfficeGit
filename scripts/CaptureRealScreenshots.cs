using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using OfficeGit;
using OfficeGitSetup;

namespace OfficeGitCapture
{
    public static class RealScreenCapturer
    {
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool BringWindowToTop(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool MoveWindow(IntPtr hWnd, int X, int Y, int nWidth, int nHeight, bool bRepaint);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool PrintWindow(IntPtr hwnd, IntPtr dc, uint flags);

        // Render only the target window. A desktop crop could expose unrelated windows.
        public static Bitmap CaptureWindowRect(IntPtr hwnd)
        {
            RECT r;
            if (hwnd == IntPtr.Zero || !GetWindowRect(hwnd, out r) || r.Right-r.Left<340)
                throw new InvalidOperationException("Missing demo window.");
            var bmp = new Bitmap(r.Right-r.Left, r.Bottom-r.Top, PixelFormat.Format24bppRgb);
            using (var g = Graphics.FromImage(bmp))
            {
                var dc = g.GetHdc();
                try {
                    if (!PrintWindow(hwnd, dc, 2)) throw new InvalidOperationException("PrintWindow failed");
                } finally { g.ReleaseHdc(dc); }
            }
            return bmp;
        }

        private static void PositionAndFocus(IntPtr hwnd, int x, int y, int w, int h)
        {
            if (hwnd == IntPtr.Zero) return;
            ShowWindow(hwnd, 9);
            MoveWindow(hwnd,x,y,w,h,true);
            Application.DoEvents();
            Thread.Sleep(450);
        }

        private delegate bool EnumChild(IntPtr hwnd, IntPtr param);
        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hwnd, EnumChild callback, IntPtr param);
        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd,uint id,ref Guid iid,
            [MarshalAs(UnmanagedType.IDispatch)] out object obj);

        // Obtain the Office native object model from the specific Office instance.
        // On systems with WPS, the registered Excel/Word/PowerPoint ProgID may point to WPS.
        private static object StartOffice(string process, string arguments)
        {
            string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                @"Microsoft Office\root\Office16");
            var instance = Process.Start(Path.Combine(folder, process+".EXE"),arguments);
            return GetModel(instance,process);
        }

        private static object GetModel(Process instance, string process)
        {
            var timer = Stopwatch.StartNew();
            while (timer.Elapsed.TotalSeconds < 28) {
                Thread.Sleep(350);
                instance.Refresh();
                if (instance.HasExited) break;
                IntPtr hwnd=instance.MainWindowHandle;
                if(hwnd==IntPtr.Zero) continue;
                object result=null;
                EnumChildWindows(hwnd,delegate(IntPtr child, IntPtr ignored) {
                    Guid dispatch = new Guid("00020400-0000-0000-C000-000000000046");
                    object native;
                    if (AccessibleObjectFromWindow(child,0xfffffff0,ref dispatch,out native)==0 && native!=null) {
                        try {
                            dynamic app=((dynamic)native).Application;
                            if (app.Name.ToString().StartsWith("Microsoft")) result=app;
                        } catch (Exception) { }
                    }
                    return result==null;
                },IntPtr.Zero);
                if(result!=null) return result;
            }
            throw new TimeoutException("Office object model unavailable: "+process);
        }

        [DllImport("user32.dll", CharSet=CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr hwnd, System.Text.StringBuilder text, int n);

        private static IntPtr FindPresentation(string file)
        {
            var title = Path.GetFileNameWithoutExtension(file);
            var found = IntPtr.Zero;
            EnumChildWindows(IntPtr.Zero,delegate(IntPtr window, IntPtr unused) {
                var text = new System.Text.StringBuilder(512);
                GetWindowText(window,text,text.Capacity);
                string name = text.ToString();
                if(name.StartsWith(title) && name.Contains("PowerPoint") && !name.Contains("["))
                    found = window;
                return true;
            },IntPtr.Zero);
            if (found == IntPtr.Zero) throw new InvalidOperationException("Demo presentation not found");
            return found;
        }

        private static IntPtr WaitMainWindow(string procName, int timeoutMs)
        {
            var sw = Stopwatch.StartNew();
            while (sw.ElapsedMilliseconds < timeoutMs)
            {
                var procs = Process.GetProcessesByName(procName);
                foreach (var p in procs)
                {
                    try
                    {
                        p.Refresh();
                        if (p.MainWindowHandle != IntPtr.Zero)
                            return p.MainWindowHandle;
                    }
                    catch (Exception) { }
                }
                Thread.Sleep(250);
            }
            return IntPtr.Zero;
        }

        private static object FindAddInObject(dynamic app, string targetProgId)
        {
            try
            {
                int cnt = Convert.ToInt32(app.COMAddIns.Count);
                for (int i = 1; i <= cnt; i++)
                {
                    dynamic ca = app.COMAddIns.Item(i);
                    string pid = Convert.ToString(ca.ProgID);
                    if (String.Equals(pid, targetProgId, StringComparison.OrdinalIgnoreCase))
                    {
                        if (!(bool)ca.Connect) ca.Connect = true;
                        return ca.Object;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("  [WARN] FindAddInObject(" + targetProgId + "): " + ex.Message);
            }
            return null;
        }

        [STAThread]
        public static int Main(string[] args)
        {
            SetProcessDPIAware();
            Console.OutputEncoding=System.Text.Encoding.UTF8;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string repoRoot = args != null && args.Length > 0
                ? args[0]
                : Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ".."));
            string assetsDir = Path.Combine(repoRoot, @"bin\captures");
            Directory.CreateDirectory(assetsDir);

            if (args.Length>2 && args[1]=="diff")
            {
                foreach (string file in args.Skip(2)) CaptureDiff(file,assetsDir);
                return 0;
            }

            string demoDir = Path.Combine(Path.GetTempPath(), "OfficeGit_RealCapture_" + Guid.NewGuid().ToString("N").Substring(0, 6));
            Directory.CreateDirectory(demoDir);
            Console.WriteLine(demoDir);

            string[] names = { "setup", "ppt", "excel", "visio", "word" };
            Action[] jobs = {
                () => CaptureSetupWizard(assetsDir),
                () => CapturePowerPointReal(demoDir, assetsDir),
                () => CaptureExcelReal(demoDir, assetsDir),
                () => CaptureVisioReal(demoDir, assetsDir),
                () => CaptureWordReal(demoDir, assetsDir)
            };
            int errors = 0;
            for (int i=0;i<jobs.Length;i++) {
                if (args.Length > 1 && !args.Skip(1).Contains(names[i])) continue;
                Console.WriteLine("Capture " + names[i]);
                try { jobs[i](); }
                catch (Exception e) {
                    Console.WriteLine("Failed: {0} {1:X} {2}",e.GetType().Name,e.HResult,e.Message);
                    Console.WriteLine(e.StackTrace);
                    errors++;
                }
            }
            return errors;
        }

        private static void CaptureDiff(string path,string assetsDir)
        {
            var revisions=GitEngine.ListCommits(path,100);
            if (revisions.Count==0) throw new InvalidOperationException("No snapshots for "+path);
            var report=GitEngine.CompareWorkingWithCommit(path,revisions.Last().Hash);
            if (report.Items.Count==0) throw new InvalidOperationException("No changes in "+path);
            var ext=Path.GetExtension(path).ToLowerInvariant();
            var name=new Dictionary<string,string> {
                {".pptx","PPTGit"},{".xlsx","ExcelGit"},{".vsdx","VisioGit"},{".docx","OfficeGit"}
            }[ext];
            using (var dialog = new DiffViewerForm(name+"   /   "+Path.GetFileName(path)+"    ·    初稿与当前版本",report,null))
            {
                dialog.Size=new Size(1320,640);
                dialog.Show();
                Application.DoEvents();
                var list=dialog.Controls.OfType<SplitContainer>().Single().Panel1.Controls.OfType<ListView>().Single();
                foreach(ListViewItem row in list.Items)
                    if(row.SubItems[1].Text.EndsWith("!D11") || row.SubItems[1].Text.StartsWith("第 2 页")) {
                        list.SelectedItems.Clear();
                        row.Selected=true;
                        row.Focused=true;
                        break;
                    }
                Application.DoEvents();
                dialog.Refresh();
                using(var bmp=CaptureWindowRect(dialog.Handle))
                    bmp.Save(Path.Combine(assetsDir,"real-"+name.ToLowerInvariant()+"-diff.png"),ImageFormat.Png);
                Console.WriteLine(name+" / "+report.Items.Count+" changes");
            }
        }

        private static void CaptureSetupWizard(string assetsDir)
        {
            using (var form = new SetupForm())
            {
                form.StartPosition = FormStartPosition.Manual;
                form.Location = new Point(160, 120);
                form.Show();
                Application.DoEvents();
                PositionAndFocus(form.Handle, 160, 120, form.Width, form.Height);
                using (var bmp = CaptureWindowRect(form.Handle))
                {
                    bmp.Save(Path.Combine(assetsDir, "real-setup-wizard.png"), ImageFormat.Png);
                }
                form.Close();
            }
        }

        private static void CapturePowerPointReal(string demoDir, string assetsDir)
        {
            var running = Process.GetProcessesByName("POWERPNT");
            dynamic app = running.Length==0 ? StartOffice("POWERPNT", "/N") : GetModel(running.Single(), "POWERPNT");
            dynamic pres = null;
            IntPtr hwnd;
            try
            {
                pres = app.Presentations.Add(-1);
                hwnd = IntPtr.Zero;
                string pptPath = Path.Combine(demoDir, "OfficeGit 示例 · 应力应变曲线.pptx");

                // Slide 1: Title Slide
                dynamic s1 = pres.Slides.Add(1, 1);
                s1.Shapes.Item(1).TextFrame.TextRange.Text = "PINN 岩土本构重构与梯度刚度平衡";
                s1.Shapes.Item(2).TextFrame.TextRange.Text = "汇报人：OfficeGit 示例  |  课题组阶段汇报 v1.0";
                pres.SaveAs(pptPath);
                GitEngine.CommitSnapshot(pptPath, "初版组会汇报封面与大纲");

                // Slide 2: Methodology & Anti-Leakage
                dynamic s2 = pres.Slides.Add(2, 2);
                s2.Shapes.Item(1).TextFrame.TextRange.Text = "1. 物理语义四项损失解耦与防泄漏门禁";
                s2.Shapes.Item(2).TextFrame.TextRange.Text =
                    "• 损失解耦：数据保真项 + 经验力学残差项 + 几何边界项 + 热力学单调能量项\r\n" +
                    "• Zero-Epoch 梯度刚度审计：动态计算各子项 L2 梯度范数比值，消除硬编码权重\r\n" +
                    "• 严格按试验配合比 (MixID) 执行 GroupKFold 隔离，Scaler 仅在训练集拟合";
                pres.Save();
                GitEngine.CommitSnapshot(pptPath, "新增第 2 页物理损失解耦与 GroupKFold 防泄漏准则");

                // Slide 3: Rich Visual Chart / Stress-Strain Comparison Slide
                dynamic s3 = pres.Slides.Add(3, 12); // ppLayoutBlank = 12
                dynamic titleBox = s3.Shapes.AddTextbox(1, 42, 24, 860, 48);
                titleBox.TextFrame.TextRange.Text = "2. C50 试件应力-应变全曲线演示数据";
                titleBox.TextFrame.TextRange.Font.Size = 26;
                titleBox.TextFrame.TextRange.Font.Bold = -1;

                // Plot frame + realistic polyline stress-strain curve on slide
                dynamic plotFrame = s3.Shapes.AddShape(1, 56, 92, 540, 380); // msoShapeRectangle
                plotFrame.Fill.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(250, 248, 244));
                plotFrame.Line.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(40, 40, 40));
                plotFrame.Line.Weight = 1.5f;

                var pts = new float[26, 2];
                for (int i = 0; i < 26; i++)
                {
                    double u = i / 25.0;
                    double eps = u * 3.4;
                    double sig = eps <= 0.001 ? 0.0 : 52.0 * (eps / 1.45) * Math.Exp(1.0 - eps / 1.45);
                    pts[i, 0] = (float)(78 + u * 490);
                    pts[i, 1] = (float)(446 - (sig / 56.0) * 320);
                }
                dynamic curveShape = s3.Shapes.AddPolyline(pts);
                curveShape.Line.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(184, 67, 46));
                curveShape.Line.Weight = 3.2f;

                dynamic card1 = s3.Shapes.AddShape(5, 620, 96, 290, 110); // Rounded rectangle
                card1.Fill.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(246, 244, 239));
                card1.Line.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(184, 67, 46));
                card1.TextFrame.TextRange.Text = "峰值应力误差 < 1.8%\r\n弹性段切线刚度完全自洽";
                card1.TextFrame.TextRange.Font.Color.RGB = ColorTranslator.ToOle(Color.FromArgb(35, 31, 27));
                card1.TextFrame.TextRange.Font.Size = 16;

                dynamic card2 = s3.Shapes.AddShape(5, 620, 226, 290, 110);
                card2.Fill.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(246, 244, 239));
                card2.Line.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(33, 120, 75));
                card2.TextFrame.TextRange.Text = "峰后软化段无假峰震荡\r\n满足热力学能量耗散单调性";
                card2.TextFrame.TextRange.Font.Color.RGB = ColorTranslator.ToOle(Color.FromArgb(35, 31, 27));
                card2.TextFrame.TextRange.Font.Size = 16;

                s1.Shapes.Item(2).TextFrame.TextRange.Text = "汇报人：OfficeGit 示例  |  课题组阶段汇报 v2.0（新增盲测全曲线页）";
                pres.Save();
                GitEngine.CommitSnapshot(pptPath, "新增第 3 页 C50 应力应变盲测曲线图并更新封面版本");

                // Add one uncommitted speaker-notes & card tweak so Live Semantic Diff shows real active items!
                dynamic card3 = s3.Shapes.AddShape(5, 620, 356, 290, 110);
                card3.Fill.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(238, 244, 252));
                card3.Line.ForeColor.RGB = ColorTranslator.ToOle(Color.FromArgb(59, 110, 212));
                card3.TextFrame.TextRange.Text = "导出规格：PDF 矢量 + 450 DPI\r\n四边闭合 · 朝内刻度无重叠";
                card3.TextFrame.TextRange.Font.Color.RGB = ColorTranslator.ToOle(Color.FromArgb(35, 31, 27));
                card3.TextFrame.TextRange.Font.Size = 16;
                s3.NotesPage.Shapes.Item(2).TextFrame.TextRange.Text = "汇报备注：着重对比常规 MLP 的峰后假峰与 PINN 的单调退化优势。";
                pres.Save();

                app.ActiveWindow.View.GotoSlide(3);

                dynamic addinObj = FindAddInObject(app, "PPTGit.Connect");
                Console.WriteLine("COM add-in: " + (addinObj != null));
                if (addinObj == null) throw new InvalidOperationException("Add-in did not connect");
                else
                {
                    addinObj.ActivateOfficeGitTab();
                }

                // Refresh hwnd in case PowerPoint created a new document window handle
                Thread.Sleep(900);
                hwnd = FindPresentation(pptPath);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);
                Thread.Sleep(900);

                using (var bmp = CaptureWindowRect(hwnd))
                {
                    bmp.Save(Path.Combine(assetsDir, "real-pptgit-window.png"), ImageFormat.Png);
                }

                // Also capture Slide 1 before jump for animated video sequence!
                app.ActiveWindow.View.GotoSlide(1);
                Thread.Sleep(500);
                using (var bmp1 = CaptureWindowRect(hwnd))
                {
                    bmp1.Save(Path.Combine(assetsDir, "real-pptgit-slide1.png"), ImageFormat.Png);
                }
                app.ActiveWindow.View.GotoSlide(3);


                CaptureDiff(pptPath, assetsDir);

            }
            finally
            {
                if (pres != null) { pres.Saved = -1; pres.Close(); }
                if (running.Length==0 && app.Presentations.Count == 0) app.Quit();
            }
        }

        private static void CaptureExcelReal(string demoDir, string assetsDir)
        {
            string seed = Path.Combine(demoDir,"OfficeGitDemo.csv");
            File.WriteAllText(seed, "OfficeGit");
            dynamic app = StartOffice("EXCEL", "/x \"" + seed + "\"");
            dynamic wb = null;
            IntPtr hwnd;
            try
            {
                app.Visible = true;
                wb = app.Workbooks.Add();
                foreach (dynamic book in app.Workbooks)
                    if (String.Equals((string)book.FullName, seed, StringComparison.OrdinalIgnoreCase))
                        book.Close(false);
                hwnd = new IntPtr((int)app.Hwnd);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);

                dynamic sh = wb.Worksheets.Item(1);
                sh.Name = "C50力学实验";

                string[] headers = { "试件编号", "配合比分组(MixID)", "围压(MPa)", "实测峰值应力(MPa)", "PINN预测峰值(MPa)", "弹性模量(GPa)", "相对误差(%)" };
                for (int c = 0; c < headers.Length; c++)
                {
                    dynamic cell = sh.Cells[1, c + 1];
                    cell.Value2 = headers[c];
                    cell.Font.Bold = true;
                    cell.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(236, 231, 222));
                }

                object[,] rows = new object[,] {
                    { "C50-A01", "MIX-01", 0.0,  51.4, 51.9, 34.6, "=ABS(E2-D2)/D2*100" },
                    { "C50-A02", "MIX-01", 5.0,  63.8, 63.2, 36.1, "=ABS(E3-D3)/D3*100" },
                    { "C50-A03", "MIX-01", 10.0, 74.5, 75.1, 37.8, "=ABS(E4-D4)/D4*100" },
                    { "C50-B01", "MIX-02", 0.0,  49.8, 50.2, 33.9, "=ABS(E5-D5)/D5*100" },
                    { "C50-B02", "MIX-02", 5.0,  61.9, 62.4, 35.5, "=ABS(E6-D6)/D6*100" },
                    { "C50-B03", "MIX-02", 10.0, 72.6, 72.1, 37.0, "=ABS(E7-D7)/D7*100" },
                    { "C50-C01", "MIX-03", 15.0, 83.4, 82.9, 38.6, "=ABS(E8-D8)/D8*100" },
                    { "C50-C02", "MIX-03", 20.0, 92.1, 91.5, 39.4, "=ABS(E9-D9)/D9*100" }
                };

                for (int r = 0; r < 8; r++)
                {
                    for (int c = 0; c < 7; c++)
                    {
                        var val = rows[r, c];
                        if (val is string && ((string)val).StartsWith("="))
                            sh.Cells[r + 2, c + 1].Formula = (string)val;
                        else
                            sh.Cells[r + 2, c + 1].Value2 = val;
                    }
                }

                sh.Cells[11, 3].Value2 = "统计基准";
                sh.Cells[11, 3].Font.Bold = true;
                sh.Cells[11, 4].Formula = "=AVERAGE(D2:D9)";
                sh.Cells[11, 5].Formula = "=AVERAGE(E2:E9)";
                sh.Cells[11, 7].Formula = "=AVERAGE(G2:G9)";

                sh.Range["D2:G11"].NumberFormat = "0.00";
                sh.Columns["A:G"].AutoFit();
                sh.Columns["C"].ColumnWidth = 16;

                // Add a real embedded Excel chart comparing Measured vs PINN Peak Stress!
                dynamic chartObjs = sh.ChartObjects();
                dynamic chartObj = chartObjs.Add(42, 235, 560, 270);
                dynamic chart = chartObj.Chart;
                chart.ChartType = 65; // xlLineMarkers
                chart.SetSourceData(sh.Range["A1:A9,D1:E9"]);
                chart.HasTitle = true;
                chart.ChartTitle.Text = "C50 峰值应力对比（演示数据，MPa）";

                string xlsPath = Path.Combine(demoDir, "C50_力学本构实验台账.xlsx");
                wb.SaveAs(xlsPath);
                GitEngine.CommitSnapshot(xlsPath, "初始化 C50 三轴围压试件原始台账与误差统计公式");

                // Revision 2: Fix outlier sensitivity by switching AVERAGE -> MEDIAN & updating C50-C02 calibration
                sh.Cells[9, 4].Value2 = 93.6;
                sh.Cells[11, 4].Formula = "=MEDIAN(D2:D9)";
                sh.Cells[11, 5].Formula = "=MEDIAN(E2:E9)";
                wb.Save();
                GitEngine.CommitSnapshot(xlsPath, "校准 C50-C02 峰值读数并将汇总统计改为稳健 MEDIAN 公式");

                // Uncommitted tweak so live semantic diff highlights active cell changes!
                sh.Cells[12, 3].Value2 = "最大盲测相对误差 (%)";
                sh.Cells[12, 3].Font.Bold = true;
                sh.Cells[12, 7].Formula = "=MAX(G2:G9)";
                sh.Range["D11:G12"].Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 243, 199));
                sh.Range["D11"].Select();
                wb.Save();

                dynamic addinObj = FindAddInObject(app, "ExcelGit.Connect");
                Console.WriteLine("COM add-in: " + (addinObj != null));
                if (addinObj == null) throw new InvalidOperationException("Add-in did not connect");
                else
                {
                    addinObj.ActivateOfficeGitTab();
                }

                Thread.Sleep(900);
                hwnd = new IntPtr((int)app.Hwnd);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);
                Thread.Sleep(900);

                using (var bmp = CaptureWindowRect(hwnd))
                {
                    bmp.Save(Path.Combine(assetsDir, "real-excelgit-window.png"), ImageFormat.Png);
                }

                CaptureDiff(xlsPath, assetsDir);

            }
            finally
            {
                if (wb != null) { wb.Close(false); }
                if (app.Workbooks.Count == 0) app.Quit();
            }
        }

        private static void CaptureVisioReal(string demoDir, string assetsDir)
        {
            if (Process.GetProcessesByName("VISIO").Length != 0)
                throw new InvalidOperationException("Close Visio before capturing.");
            dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Visio.Application", true));
            dynamic doc = null;
            IntPtr hwnd;
            try
            {
                app.Visible = true;
                doc = app.Documents.Add("");
                hwnd = WaitMainWindow("VISIO", 5000);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);

                dynamic page = doc.Pages.Item[1];
                page.Name = "PINN技术路线";

                // Draw 4 crisp scientific flowchart blocks on the Visio canvas
                dynamic n1 = page.DrawRectangle(1.2, 6.2, 3.6, 7.2);
                n1.Text = "1. 试验曲线数字化采集\n(四件套可复核证据链)";

                dynamic n2 = page.DrawRectangle(4.3, 6.2, 6.8, 7.2);
                n2.Text = "2. 随机 K 折数据划分\n(待升级防泄漏隔离)";

                dynamic n3 = page.DrawRectangle(1.2, 4.0, 3.6, 5.0);
                n3.Text = "3. PINN 物理语义四项残差\n(纯 PyTorch 可微算子)";

                dynamic n4 = page.DrawRectangle(4.3, 4.0, 6.8, 5.0);
                n4.Text = "4. 应力-应变全曲线输出\n(450DPI + PDF 矢量双导出)";

                // Style shapes
                foreach (dynamic shp in new[] { n1, n2, n3, n4 })
                {
                    try
                    {
                        shp.CellsU["FillForegnd"].FormulaU = "RGB(246,244,239)";
                        shp.CellsU["LineColor"].FormulaU = "RGB(59,110,212)";
                        shp.CellsU["LineWeight"].FormulaU = "1.75 pt";
                        shp.CellsU["Char.Size"].FormulaU = "11 pt";
                        shp.CellsU["Rounding"].FormulaU = "0.12 in";
                    }
                    catch (Exception) { }
                }

                // Draw connectors
                dynamic l1 = page.DrawLine(3.6, 6.7, 4.3, 6.7);
                l1.CellsU["EndArrow"].FormulaU = "4";
                l1.CellsU["LineWeight"].FormulaU = "1.5 pt";

                dynamic l2 = page.DrawLine(5.55, 6.2, 2.4, 5.0);
                l2.CellsU["EndArrow"].FormulaU = "4";
                l2.CellsU["LineWeight"].FormulaU = "1.5 pt";

                string vsdPath = Path.Combine(demoDir, "PINN_本构重构技术路线图.vsdx");
                doc.SaveAs(vsdPath);
                GitEngine.CommitSnapshot(vsdPath, "初版 PINN 本构重构 4 阶段技术路线图");

                // Revision 2: Upgrade Node 2 to GroupKFold + add Zero-Epoch probe node & new connector!
                n2.Text = "2. GroupKFold 按 MixID 隔离\n(Scaler 仅在训练集拟合)";
                n2.CellsU["LineColor"].FormulaU = "RGB(184,67,46)";

                dynamic n5 = page.DrawRectangle(2.6, 2.1, 5.4, 3.1);
                n5.Text = "5. Zero-Epoch 梯度刚度平衡探针\n(动态对齐 ||∇L_k|| / ||∇L_data||)";
                n5.CellsU["FillForegnd"].FormulaU = "RGB(254,243,199)";
                n5.CellsU["LineColor"].FormulaU = "RGB(184,67,46)";
                n5.CellsU["LineWeight"].FormulaU = "2 pt";
                n5.CellsU["Char.Size"].FormulaU = "11 pt";
                n5.CellsU["Rounding"].FormulaU = "0.12 in";

                dynamic l3 = page.DrawLine(3.6, 4.5, 4.3, 4.5);
                l3.CellsU["EndArrow"].FormulaU = "4";
                l3.CellsU["LineWeight"].FormulaU = "1.5 pt";

                dynamic l4 = page.DrawLine(2.4, 4.0, 3.8, 3.1);
                l4.CellsU["EndArrow"].FormulaU = "4";
                l4.CellsU["LineColor"].FormulaU = "RGB(184,67,46)";
                l4.CellsU["LineWeight"].FormulaU = "1.75 pt";

                doc.Save();
                GitEngine.CommitSnapshot(vsdPath, "升级节点#2为GroupKFold防泄漏，新增节点#5刚度探针与拓扑连线");

                // Small uncommitted tweak on Node 4 so live diff shows active change
                n4.Text = "4. 出版级全曲线与单调性终验\n(四边闭合 · 朝内刻度 · 450DPI)";
                doc.Save();

                try { app.ActiveWindow.ViewFit = 1; } catch (Exception) { } // visFitPage = 1

                dynamic addinObj = FindAddInObject(app, "VisioGit.Connect");
                Console.WriteLine("COM add-in: " + (addinObj != null));
                if (addinObj == null) throw new InvalidOperationException("Add-in did not connect");
                else
                {
                    addinObj.ActivateOfficeGitTab();
                }

                Thread.Sleep(900);
                hwnd = WaitMainWindow("VISIO", 3000);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);
                Thread.Sleep(800);

                using (var bmp = CaptureWindowRect(hwnd))
                {
                    bmp.Save(Path.Combine(assetsDir, "real-visiogit-window.png"), ImageFormat.Png);
                }
                CaptureDiff(vsdPath, assetsDir);

            }
            finally
            {
                if (doc != null) { doc.Saved = true; doc.Close(); }
                if (app.Documents.Count == 0) app.Quit();
            }
        }

        private static void CaptureWordReal(string demoDir, string assetsDir)
        {
            if (Process.GetProcessesByName("WINWORD").Length != 0)
                throw new InvalidOperationException("Close Word before capturing.");
            dynamic app = StartOffice("WINWORD", "/w");
            dynamic doc = null;
            IntPtr hwnd;
            try
            {
                app.Visible = true;
                if (app.Documents.Count != 1 || !String.IsNullOrEmpty((string)app.Documents[1].Path)) throw new InvalidOperationException("Expected a blank document");
                doc = app.Documents[1];
                hwnd = WaitMainWindow("WINWORD", 5000);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);

                string docPath = Path.Combine(demoDir, "岩土工程学报_物理信息神经网络本构重构论文.docx");

                dynamic sel = app.Selection;
                sel.Font.Name = "SimSun";
                sel.Font.NameAscii = "Times New Roman";
                sel.Font.Size = 18;
                sel.Font.Bold = 1;
                sel.ParagraphFormat.Alignment = 1; // Center
                sel.TypeText("基于梯度刚度自平衡 PINN 的混凝土受压全曲线本构重构");
                sel.TypeParagraph();

                sel.Font.Size = 11;
                sel.Font.Bold = 0;
                sel.TypeText("OfficeGit 示例  (土木与岩土科学机器学习课题组)");
                sel.TypeParagraph();
                sel.TypeParagraph();

                sel.ParagraphFormat.Alignment = 0; // Left
                sel.Font.Size = 12;
                sel.Font.Bold = 1;
                sel.TypeText("摘  要：");
                sel.Font.Bold = 0;
                sel.TypeText("针对传统数据驱动本构模型在峰后软化段易出现非物理震荡与跨龄期特征泄漏的问题，本文提出一种融合热力学单调耗散约束与 Zero-Epoch 梯度刚度探针的物理信息神经网络（PINN）框架。在严格按配合比实体（MixID）隔离的盲测集上，峰值应力预测相对误差低于 1.8%，决定系数达 0.994。");
                sel.TypeParagraph();
                sel.TypeParagraph();

                sel.Font.Size = 14;
                sel.Font.Bold = 1;
                sel.TypeText("1  物理语义损失解耦与量纲平衡");
                sel.TypeParagraph();

                sel.Font.Size = 12;
                sel.Font.Bold = 0;
                sel.TypeText("将总目标泛函显式解耦为实验保真项、经验本构残差项、初边值几何约束项与不可逆能量耗散单调项。所有微分算子均基于纯张量自动微分构建，彻底消除反向传播断路。");
                sel.TypeParagraph();

                doc.SaveAs2(docPath);
                GitEngine.CommitSnapshot(docPath, "完成论文标题、摘要与第 1 节物理损失解耦初稿");

                sel.TypeParagraph();
                sel.Font.Size = 14;
                sel.Font.Bold = 1;
                sel.TypeText("2  严格分组防泄漏验证与消融对比");
                sel.TypeParagraph();
                sel.Font.Size = 12;
                sel.Font.Bold = 0;
                sel.TypeText("采用 GroupKFold 按独立试验批次切分训练与盲测折，归一化变换器严格仅在训练折上拟合。实验表明动态梯度平衡较固定超参基线将峰后软化段均方根误差降低 41.6%。");
                sel.HomeKey(6);
                doc.Save();

                Thread.Sleep(1200);
                hwnd = WaitMainWindow("WINWORD", 3000);
                PositionAndFocus(hwnd, 30, 25, 1600, 920);

                Thread.Sleep(1200);

                using (var bmp = CaptureWindowRect(hwnd))
                {
                    bmp.Save(Path.Combine(assetsDir, "real-wordgit-window.png"), ImageFormat.Png);
                }

            }
            finally
            {
                if (doc != null) { doc.Close(0); }
                if (app.Documents.Count == 0) app.Quit();
            }
        }
    }
}
