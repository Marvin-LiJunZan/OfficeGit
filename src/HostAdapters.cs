using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace OfficeGit
{
    public interface IOfficeHostAdapter
    {
        OfficeHostKind Kind { get; }
        string BrandName { get; }
        string FileFilter { get; }
        object RawApplication { get; }
        string GetActiveDocumentPath();
        string GetActiveDocumentName();
        object GetActiveWindowObject();
        IntPtr GetActiveWindowHandle();
        bool SaveActiveDocument();
        void ReplaceActiveDocumentSafely(Action<string> closedFileMutator);
        bool JumpToTarget(string jumpTarget);
    }

    internal static class ComRetry
    {
        private const int RPC_E_CALL_REJECTED = unchecked((int)0x80010001);
        private const int RPC_E_SERVERCALL_RETRYLATER = unchecked((int)0x8001010A);

        public static T Run<T>(Func<T> fn, T fallback = default(T))
        {
            for (int attempt = 0; attempt < 12; attempt++)
            {
                try
                {
                    return fn();
                }
                catch (COMException ex)
                {
                    if ((ex.ErrorCode == RPC_E_CALL_REJECTED || ex.ErrorCode == RPC_E_SERVERCALL_RETRYLATER) && attempt < 11)
                    {
                        Thread.Sleep(60 + attempt * 20);
                        continue;
                    }
                    return fallback;
                }
                catch (Exception)
                {
                    return fallback;
                }
            }
            return fallback;
        }

        public static void Invoke(Action fn)
        {
            for (int attempt = 0; attempt < 12; attempt++)
            {
                try
                {
                    fn();
                    return;
                }
                catch (COMException ex)
                {
                    if ((ex.ErrorCode == RPC_E_CALL_REJECTED || ex.ErrorCode == RPC_E_SERVERCALL_RETRYLATER) && attempt < 11)
                    {
                        Thread.Sleep(60 + attempt * 20);
                        continue;
                    }
                    throw;
                }
            }
        }
    }

    // ==================== 1. PowerPoint Host Adapter ====================
    public sealed class PowerPointHostAdapter : IOfficeHostAdapter
    {
        private readonly object appObj;

        public PowerPointHostAdapter(object application) { appObj = application; }
        public OfficeHostKind Kind { get { return OfficeHostKind.PowerPoint; } }
        public string BrandName { get { return "PPTGit"; } }
        public string FileFilter { get { return "PowerPoint 演示文稿 (*.pptx;*.pptm)|*.pptx;*.pptm|所有文件 (*.*)|*.*"; } }
        public object RawApplication { get { return appObj; } }

        public string GetActiveDocumentPath()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                if ((int)app.Presentations.Count == 0) return null;
                dynamic pres = app.ActivePresentation;
                if (pres == null) return null;
                string path = Convert.ToString(pres.Path);
                if (String.IsNullOrEmpty(path)) return null;
                string fullName = Convert.ToString(pres.FullName);
                return File.Exists(fullName) ? fullName : null;
            }, null);
        }

        public string GetActiveDocumentName()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                if ((int)app.Presentations.Count == 0) return "未打开演示文稿";
                return Convert.ToString(app.ActivePresentation.Name);
            }, "未打开演示文稿");
        }

        public object GetActiveWindowObject()
        {
            return ComRetry.Run<object>(() =>
            {
                dynamic app = appObj;
                return app.ActiveWindow;
            }, null);
        }

        public IntPtr GetActiveWindowHandle()
        {
            return ComRetry.Run<IntPtr>(() =>
            {
                return System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
            }, IntPtr.Zero);
        }

        public bool SaveActiveDocument()
        {
            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                if ((int)app.Presentations.Count == 0) return false;
                dynamic pres = app.ActivePresentation;
                string path = Convert.ToString(pres.Path);
                if (String.IsNullOrEmpty(path)) return false;
                pres.Save();
                return true;
            }, false);
        }

        public void ReplaceActiveDocumentSafely(Action<string> closedFileMutator)
        {
            string fullPath = GetActiveDocumentPath();
            if (String.IsNullOrEmpty(fullPath))
                throw new InvalidOperationException("请先保存当前演示文稿到磁盘。");

            int savedSlideIndex = ComRetry.Run<int>(() =>
            {
                dynamic app = appObj;
                return Convert.ToInt32(app.ActiveWindow.View.Slide.SlideIndex);
            }, 1);

            SaveActiveDocument();
            string backupFile = fullPath + ".officegit.bak";
            File.Copy(fullPath, backupFile, true);

            try
            {
                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic pres = app.ActivePresentation;
                    pres.Saved = -1; // msoTrue
                    pres.Close();
                });

                Thread.Sleep(120);
                closedFileMutator(fullPath);

                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic reopened = app.Presentations.Open(fullPath, 0, 0, -1);
                    int count = Convert.ToInt32(reopened.Slides.Count);
                    if (count > 0)
                    {
                        int target = Math.Max(1, Math.Min(count, savedSlideIndex));
                        app.ActiveWindow.View.GotoSlide(target);
                    }
                });

                try { File.Delete(backupFile); } catch (Exception) { }
            }
            catch (Exception)
            {
                if (File.Exists(backupFile))
                {
                    try { File.Copy(backupFile, fullPath, true); } catch (Exception) { }
                    try { dynamic app = appObj; app.Presentations.Open(fullPath, 0, 0, -1); } catch (Exception) { }
                    try { File.Delete(backupFile); } catch (Exception) { }
                }
                throw;
            }
        }

        public bool JumpToTarget(string jumpTarget)
        {
            if (String.IsNullOrEmpty(jumpTarget) || !jumpTarget.StartsWith("SLIDE:", StringComparison.OrdinalIgnoreCase))
                return false;
            int slideNo;
            if (!Int32.TryParse(jumpTarget.Substring(6), out slideNo) || slideNo < 1)
                return false;

            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                int count = Convert.ToInt32(app.ActivePresentation.Slides.Count);
                if (slideNo > count) slideNo = count;
                app.ActiveWindow.View.GotoSlide(slideNo);
                return true;
            }, false);
        }
    }

    // ==================== 2. Excel Host Adapter ====================
    public sealed class ExcelHostAdapter : IOfficeHostAdapter
    {
        private readonly object appObj;

        public ExcelHostAdapter(object application) { appObj = application; }
        public OfficeHostKind Kind { get { return OfficeHostKind.Excel; } }
        public string BrandName { get { return "ExcelGit"; } }
        public string FileFilter { get { return "Excel 工作簿 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有文件 (*.*)|*.*"; } }
        public object RawApplication { get { return appObj; } }

        public string GetActiveDocumentPath()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                dynamic wb = app.ActiveWorkbook;
                if (wb == null) return null;
                string path = Convert.ToString(wb.Path);
                if (String.IsNullOrEmpty(path)) return null;
                string fullName = Convert.ToString(wb.FullName);
                return File.Exists(fullName) ? fullName : null;
            }, null);
        }

        public string GetActiveDocumentName()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                dynamic wb = app.ActiveWorkbook;
                return wb == null ? "未打开工作簿" : Convert.ToString(wb.Name);
            }, "未打开工作簿");
        }

        public object GetActiveWindowObject()
        {
            return ComRetry.Run<object>(() =>
            {
                dynamic app = appObj;
                return app.ActiveWindow;
            }, null);
        }

        public IntPtr GetActiveWindowHandle()
        {
            return ComRetry.Run<IntPtr>(() =>
            {
                dynamic app = appObj;
                int hwnd = Convert.ToInt32(app.Hwnd);
                return new IntPtr(hwnd);
            }, IntPtr.Zero);
        }

        public bool SaveActiveDocument()
        {
            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                dynamic wb = app.ActiveWorkbook;
                if (wb == null || String.IsNullOrEmpty(Convert.ToString(wb.Path))) return false;
                wb.Save();
                return true;
            }, false);
        }

        public void ReplaceActiveDocumentSafely(Action<string> closedFileMutator)
        {
            string fullPath = GetActiveDocumentPath();
            if (String.IsNullOrEmpty(fullPath))
                throw new InvalidOperationException("请先保存当前 Excel 工作簿到磁盘。");

            string savedSheet = ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                return Convert.ToString(app.ActiveSheet.Name);
            }, "");

            SaveActiveDocument();
            string backupFile = fullPath + ".officegit.bak";
            File.Copy(fullPath, backupFile, true);

            try
            {
                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic wb = app.ActiveWorkbook;
                    wb.Close(false);
                });

                Thread.Sleep(120);
                closedFileMutator(fullPath);

                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic reopened = app.Workbooks.Open(fullPath);
                    if (!String.IsNullOrEmpty(savedSheet))
                    {
                        try { reopened.Worksheets[savedSheet].Activate(); } catch (Exception) { }
                    }
                });

                try { File.Delete(backupFile); } catch (Exception) { }
            }
            catch (Exception)
            {
                if (File.Exists(backupFile))
                {
                    try { File.Copy(backupFile, fullPath, true); } catch (Exception) { }
                    try { dynamic app = appObj; app.Workbooks.Open(fullPath); } catch (Exception) { }
                    try { File.Delete(backupFile); } catch (Exception) { }
                }
                throw;
            }
        }

        public bool JumpToTarget(string jumpTarget)
        {
            if (String.IsNullOrEmpty(jumpTarget) || !jumpTarget.StartsWith("CELL:", StringComparison.OrdinalIgnoreCase))
                return false;
            var spec = jumpTarget.Substring(5);
            int bang = spec.LastIndexOf('!');
            if (bang <= 0) return false;
            string sheetName = spec.Substring(0, bang);
            string cellRef = spec.Substring(bang + 1);

            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                dynamic wb = app.ActiveWorkbook;
                if (wb == null) return false;
                dynamic sheet = wb.Worksheets[sheetName];
                sheet.Activate();
                sheet.Range[cellRef].Select();
                return true;
            }, false);
        }
    }

    // ==================== 3. Visio Host Adapter ====================
    public sealed class VisioHostAdapter : IOfficeHostAdapter
    {
        private readonly object appObj;

        public VisioHostAdapter(object application) { appObj = application; }
        public OfficeHostKind Kind { get { return OfficeHostKind.Visio; } }
        public string BrandName { get { return "VisioGit"; } }
        public string FileFilter { get { return "Visio 绘图 (*.vsdx;*.vsdm)|*.vsdx;*.vsdm|所有文件 (*.*)|*.*"; } }
        public object RawApplication { get { return appObj; } }

        public string GetActiveDocumentPath()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                dynamic doc = app.ActiveDocument;
                if (doc == null) return null;
                string path = Convert.ToString(doc.Path);
                if (String.IsNullOrEmpty(path)) return null;
                string fullName = Convert.ToString(doc.FullName);
                return File.Exists(fullName) ? fullName : null;
            }, null);
        }

        public string GetActiveDocumentName()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                dynamic doc = app.ActiveDocument;
                return doc == null ? "未打开绘图" : Convert.ToString(doc.Name);
            }, "未打开绘图");
        }

        public object GetActiveWindowObject()
        {
            return ComRetry.Run<object>(() =>
            {
                dynamic app = appObj;
                return app.ActiveWindow;
            }, null);
        }

        public IntPtr GetActiveWindowHandle()
        {
            return ComRetry.Run<IntPtr>(() =>
            {
                dynamic app = appObj;
                int hwnd = Convert.ToInt32(app.WindowHandle32);
                return new IntPtr(hwnd);
            }, IntPtr.Zero);
        }

        public bool SaveActiveDocument()
        {
            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                dynamic doc = app.ActiveDocument;
                if (doc == null || String.IsNullOrEmpty(Convert.ToString(doc.Path))) return false;
                doc.Save();
                return true;
            }, false);
        }

        public void ReplaceActiveDocumentSafely(Action<string> closedFileMutator)
        {
            string fullPath = GetActiveDocumentPath();
            if (String.IsNullOrEmpty(fullPath))
                throw new InvalidOperationException("请先保存当前 Visio 绘图到磁盘。");

            string savedPage = ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                return Convert.ToString(app.ActivePage.Name);
            }, "");

            SaveActiveDocument();
            string backupFile = fullPath + ".officegit.bak";
            File.Copy(fullPath, backupFile, true);

            try
            {
                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic doc = app.ActiveDocument;
                    doc.Saved = true;
                    doc.Close();
                });

                Thread.Sleep(120);
                closedFileMutator(fullPath);

                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic reopened = app.Documents.Open(fullPath);
                    if (!String.IsNullOrEmpty(savedPage))
                    {
                        try { app.ActiveWindow.Page = reopened.Pages.Item[savedPage]; } catch (Exception) { }
                    }
                });

                try { File.Delete(backupFile); } catch (Exception) { }
            }
            catch (Exception)
            {
                if (File.Exists(backupFile))
                {
                    try { File.Copy(backupFile, fullPath, true); } catch (Exception) { }
                    try { dynamic app = appObj; app.Documents.Open(fullPath); } catch (Exception) { }
                    try { File.Delete(backupFile); } catch (Exception) { }
                }
                throw;
            }
        }

        public bool JumpToTarget(string jumpTarget)
        {
            if (String.IsNullOrEmpty(jumpTarget) || !jumpTarget.StartsWith("SHAPE:", StringComparison.OrdinalIgnoreCase))
                return false;
            var spec = jumpTarget.Substring(6);
            int bar = spec.IndexOf('|');
            if (bar <= 0) return false;
            string pageName = spec.Substring(0, bar);
            string idText = spec.Substring(bar + 1);

            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                dynamic doc = app.ActiveDocument;
                if (doc == null) return false;
                dynamic page = doc.Pages.Item[pageName];
                app.ActiveWindow.Page = page;
                int shapeId;
                if (Int32.TryParse(idText, out shapeId))
                {
                    app.ActiveWindow.DeselectAll();
                    dynamic shp = page.Shapes.ItemFromID[shapeId];
                    app.ActiveWindow.Select(shp, 2); // visSelect = 2
                    app.ActiveWindow.CenterViewOnShape(shp, 1);
                }
                return true;
            }, false);
        }
    }

    // ==================== 4. Word Host Adapter (Coexists with or complements upstream QTH1225/WordGit) ====================
    public sealed class WordHostAdapter : IOfficeHostAdapter
    {
        private readonly object appObj;

        public WordHostAdapter(object application) { appObj = application; }
        public OfficeHostKind Kind { get { return OfficeHostKind.Word; } }
        public string BrandName { get { return "WordGit (OfficeGit)"; } }
        public string FileFilter { get { return "Word 文档 (*.docx;*.docm)|*.docx;*.docm|所有文件 (*.*)|*.*"; } }
        public object RawApplication { get { return appObj; } }

        public string GetActiveDocumentPath()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                if ((int)app.Documents.Count == 0) return null;
                dynamic doc = app.ActiveDocument;
                if (doc == null) return null;
                string path = Convert.ToString(doc.Path);
                if (String.IsNullOrEmpty(path)) return null;
                string fullName = Convert.ToString(doc.FullName);
                return File.Exists(fullName) ? fullName : null;
            }, null);
        }

        public string GetActiveDocumentName()
        {
            return ComRetry.Run<string>(() =>
            {
                dynamic app = appObj;
                if ((int)app.Documents.Count == 0) return "未打开文档";
                return Convert.ToString(app.ActiveDocument.Name);
            }, "未打开文档");
        }

        public object GetActiveWindowObject()
        {
            return ComRetry.Run<object>(() =>
            {
                dynamic app = appObj;
                return app.ActiveWindow;
            }, null);
        }

        public IntPtr GetActiveWindowHandle()
        {
            return ComRetry.Run<IntPtr>(() =>
            {
                dynamic app = appObj;
                int hwnd = Convert.ToInt32(app.ActiveWindow.Hwnd);
                return new IntPtr(hwnd);
            }, IntPtr.Zero);
        }

        public bool SaveActiveDocument()
        {
            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                if ((int)app.Documents.Count == 0) return false;
                dynamic doc = app.ActiveDocument;
                if (doc == null || String.IsNullOrEmpty(Convert.ToString(doc.Path))) return false;
                doc.Save();
                return true;
            }, false);
        }

        public void ReplaceActiveDocumentSafely(Action<string> closedFileMutator)
        {
            string fullPath = GetActiveDocumentPath();
            if (String.IsNullOrEmpty(fullPath))
                throw new InvalidOperationException("请先保存当前 Word 文档到磁盘。");

            int savedStart = ComRetry.Run<int>(() =>
            {
                dynamic app = appObj;
                return Convert.ToInt32(app.Selection.Start);
            }, 0);

            SaveActiveDocument();
            string backupFile = fullPath + ".officegit.bak";
            File.Copy(fullPath, backupFile, true);

            try
            {
                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic doc = app.ActiveDocument;
                    doc.Close(0); // wdDoNotSaveChanges (already saved)
                });

                Thread.Sleep(120);
                closedFileMutator(fullPath);

                ComRetry.Invoke(() =>
                {
                    dynamic app = appObj;
                    dynamic reopened = app.Documents.Open(fullPath);
                    try
                    {
                        int maxEnd = Convert.ToInt32(reopened.Content.End);
                        int pos = Math.Max(0, Math.Min(maxEnd - 1, savedStart));
                        reopened.Range(pos, pos).Select();
                    }
                    catch (Exception) { }
                });

                try { File.Delete(backupFile); } catch (Exception) { }
            }
            catch (Exception)
            {
                if (File.Exists(backupFile))
                {
                    try { File.Copy(backupFile, fullPath, true); } catch (Exception) { }
                    try { dynamic app = appObj; app.Documents.Open(fullPath); } catch (Exception) { }
                    try { File.Delete(backupFile); } catch (Exception) { }
                }
                throw;
            }
        }

        public bool JumpToTarget(string jumpTarget)
        {
            if (String.IsNullOrEmpty(jumpTarget) || !jumpTarget.StartsWith("PARA:", StringComparison.OrdinalIgnoreCase))
                return false;
            int targetIdx;
            if (!Int32.TryParse(jumpTarget.Substring(5), out targetIdx) || targetIdx < 1)
                return false;

            return ComRetry.Run<bool>(() =>
            {
                dynamic app = appObj;
                dynamic doc = app.ActiveDocument;
                if (doc == null) return false;
                int total = Convert.ToInt32(doc.Paragraphs.Count);
                int nonEmpty = 0;
                for (int i = 1; i <= total; i++)
                {
                    dynamic p = doc.Paragraphs.Item(i);
                    string txt = Convert.ToString(p.Range.Text);
                    if (!String.IsNullOrWhiteSpace(txt))
                    {
                        nonEmpty++;
                        if (nonEmpty == targetIdx)
                        {
                            p.Range.Select();
                            return true;
                        }
                    }
                }
                return false;
            }, false);
        }
    }
}
