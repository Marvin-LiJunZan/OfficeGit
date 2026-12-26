using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace OfficeGit
{
    public enum DiffChangeKind
    {
        Added,
        Removed,
        Modified
    }

    public sealed class SemanticDiffItem
    {
        public DiffChangeKind Kind;
        public string Location;
        public string Summary;
        public string OldValue;
        public string NewValue;
        public string JumpTarget;

        public string TagText()
        {
            if (Kind == DiffChangeKind.Added) return "+ 新增";
            if (Kind == DiffChangeKind.Removed) return "- 删除";
            return "~ 修改";
        }
    }

    public sealed class SemanticSnapshot
    {
        public string FileType;
        public string SummaryLine;
        public Dictionary<string, string> Units = new Dictionary<string, string>(StringComparer.Ordinal);
        public Dictionary<string, string> Labels = new Dictionary<string, string>(StringComparer.Ordinal);
        public Dictionary<string, string> JumpTargets = new Dictionary<string, string>(StringComparer.Ordinal);
        public List<string> OrderedKeys = new List<string>();

        public string ToMarkdownTwin(string fileName)
        {
            var sb = new StringBuilder();
            sb.AppendLine("# OfficeGit Semantic Twin: " + fileName);
            sb.AppendLine("> Type: " + FileType + " | " + SummaryLine);
            sb.AppendLine();
            foreach (var key in OrderedKeys)
            {
                string label;
                if (!Labels.TryGetValue(key, out label)) label = key;
                string body;
                if (!Units.TryGetValue(key, out body)) body = "";
                sb.AppendLine("## " + label);
                sb.AppendLine(body);
                sb.AppendLine();
            }
            return sb.ToString();
        }
    }

    public sealed class SemanticDiffReport
    {
        public string OldSummary = "";
        public string NewSummary = "";
        public int AddedCount;
        public int ModifiedCount;
        public int RemovedCount;
        public List<SemanticDiffItem> Items = new List<SemanticDiffItem>();

        public string AutoCommitMessage(string ext)
        {
            var kindName = "文档";
            var lower = (ext ?? "").ToLowerInvariant();
            if (lower.StartsWith(".doc")) kindName = "Word文稿";
            else if (lower.StartsWith(".ppt")) kindName = "幻灯片";
            else if (lower.StartsWith(".xls")) kindName = "表格";
            else if (lower.StartsWith(".vsd")) kindName = "流程图";

            if (Items.Count == 0)
                return "保存" + kindName + "快照（版式/样式微调）";

            var parts = new List<string>();
            if (AddedCount > 0) parts.Add("新增 " + AddedCount + " 处");
            if (ModifiedCount > 0) parts.Add("修改 " + ModifiedCount + " 处");
            if (RemovedCount > 0) parts.Add("删除 " + RemovedCount + " 处");

            var firstLoc = Items[0].Location;
            return "更新" + kindName + "（" + String.Join("、", parts.ToArray()) + "，含 " + firstLoc + "）";
        }

        public string ToPlainText()
        {
            var sb = new StringBuilder();
            sb.AppendLine("=== OfficeGit 语义差异报告 ===");
            sb.AppendLine("旧版概况: " + OldSummary);
            sb.AppendLine("新版概况: " + NewSummary);
            sb.AppendLine(String.Format("变更统计: +{0} 新增 | ~{1} 修改 | -{2} 删除", AddedCount, ModifiedCount, RemovedCount));
            sb.AppendLine(new string('-', 56));
            if (Items.Count == 0)
            {
                sb.AppendLine("未检测到文本/数据/节点拓扑变化（仅二进制元数据或视觉微调）。");
            }
            else
            {
                foreach (var it in Items)
                {
                    sb.AppendLine(String.Format("[{0}] {1} :: {2}", it.TagText(), it.Location, it.Summary));
                    if (!String.IsNullOrEmpty(it.OldValue))
                        sb.AppendLine("    旧: " + TrimSingleLine(it.OldValue, 140));
                    if (!String.IsNullOrEmpty(it.NewValue))
                        sb.AppendLine("    新: " + TrimSingleLine(it.NewValue, 140));
                }
            }
            return sb.ToString();
        }

        internal static string TrimSingleLine(string s, int maxLen)
        {
            if (String.IsNullOrEmpty(s)) return "";
            var flat = s.Replace("\r", " ").Replace("\n", " / ").Trim();
            if (flat.Length <= maxLen) return flat;
            return flat.Substring(0, maxLen) + "...";
        }
    }

    public static class OpenXmlDiffEngine
    {
        public static SemanticSnapshot InspectFile(string filePath)
        {
            if (String.IsNullOrEmpty(filePath) || !File.Exists(filePath))
                return EmptySnapshot("未知");

            var ext = Path.GetExtension(filePath).ToLowerInvariant();
            // Copy to temp bytes first so we can read even while Office holds a write lock on the file!
            byte[] rawBytes = ReadBytesUnlocked(filePath);
            using (var ms = new MemoryStream(rawBytes, false))
            {
                try
                {
                    using (var zip = new ZipArchive(ms, ZipArchiveMode.Read))
                    {
                        if (ext == ".docx" || ext == ".docm")
                            return InspectDocx(zip);
                        if (ext == ".pptx" || ext == ".pptm")
                            return InspectPptx(zip);
                        if (ext == ".xlsx" || ext == ".xlsm")
                            return InspectXlsx(zip);
                        if (ext == ".vsdx" || ext == ".vsdm")
                            return InspectVsdx(zip);
                        return InspectGenericZip(zip, ext);
                    }
                }
                catch (Exception)
                {
                    var snap = EmptySnapshot(ext);
                    snap.SummaryLine = String.Format("二进制文档 ({0} KB, SHA256={1})", rawBytes.Length / 1024, ShortSha256(rawBytes));
                    snap.AddUnit("BIN:HASH", "文件校验指纹", snap.SummaryLine, "");
                    return snap;
                }
            }
        }

        public static SemanticDiffReport CompareFiles(string oldPath, string newPath)
        {
            var oldSnap = String.IsNullOrEmpty(oldPath) || !File.Exists(oldPath)
                ? EmptySnapshot("空白基线")
                : InspectFile(oldPath);
            var newSnap = InspectFile(newPath);
            return CompareSnapshots(oldSnap, newSnap);
        }

        public static SemanticDiffReport CompareSnapshots(SemanticSnapshot oldSnap, SemanticSnapshot newSnap)
        {
            var report = new SemanticDiffReport();
            report.OldSummary = oldSnap != null ? oldSnap.SummaryLine : "(无旧版)";
            report.NewSummary = newSnap != null ? newSnap.SummaryLine : "(无新版)";

            var seen = new HashSet<string>(StringComparer.Ordinal);
            if (newSnap != null)
            {
                foreach (var key in newSnap.OrderedKeys)
                {
                    seen.Add(key);
                    string newVal = newSnap.Units[key];
                    string label = newSnap.Labels.ContainsKey(key) ? newSnap.Labels[key] : key;
                    string jump = newSnap.JumpTargets.ContainsKey(key) ? newSnap.JumpTargets[key] : "";

                    string oldVal;
                    if (oldSnap == null || !oldSnap.Units.TryGetValue(key, out oldVal))
                    {
                        report.AddedCount++;
                        report.Items.Add(new SemanticDiffItem
                        {
                            Kind = DiffChangeKind.Added,
                            Location = label,
                            Summary = SemanticDiffReport.TrimSingleLine(newVal, 96),
                            OldValue = "",
                            NewValue = newVal,
                            JumpTarget = jump
                        });
                    }
                    else if (!String.Equals(oldVal, newVal, StringComparison.Ordinal))
                    {
                        report.ModifiedCount++;
                        report.Items.Add(new SemanticDiffItem
                        {
                            Kind = DiffChangeKind.Modified,
                            Location = label,
                            Summary = BuildDeltaBrief(oldVal, newVal),
                            OldValue = oldVal,
                            NewValue = newVal,
                            JumpTarget = jump
                        });
                    }
                }
            }

            if (oldSnap != null)
            {
                foreach (var key in oldSnap.OrderedKeys)
                {
                    if (seen.Contains(key)) continue;
                    report.RemovedCount++;
                    string oldVal = oldSnap.Units[key];
                    string label = oldSnap.Labels.ContainsKey(key) ? oldSnap.Labels[key] : key;
                    report.Items.Add(new SemanticDiffItem
                    {
                        Kind = DiffChangeKind.Removed,
                        Location = label,
                        Summary = "已移除: " + SemanticDiffReport.TrimSingleLine(oldVal, 84),
                        OldValue = oldVal,
                        NewValue = "",
                        JumpTarget = ""
                    });
                }
            }

            return report;
        }

        private static string BuildDeltaBrief(string oldVal, string newVal)
        {
            var a = SemanticDiffReport.TrimSingleLine(oldVal, 48);
            var b = SemanticDiffReport.TrimSingleLine(newVal, 48);
            return a + "  →  " + b;
        }

        private static byte[] ReadBytesUnlocked(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                var buf = new byte[fs.Length];
                int offset = 0;
                while (offset < buf.Length)
                {
                    int read = fs.Read(buf, offset, buf.Length - offset);
                    if (read <= 0) break;
                    offset += read;
                }
                return buf;
            }
        }

        private static string ShortSha256(byte[] data)
        {
            using (var sha = SHA256.Create())
            {
                var hash = sha.ComputeHash(data);
                var sb = new StringBuilder();
                for (int i = 0; i < 6 && i < hash.Length; i++)
                    sb.Append(hash[i].ToString("x2"));
                return sb.ToString();
            }
        }

        private static SemanticSnapshot EmptySnapshot(string kind)
        {
            var s = new SemanticSnapshot();
            s.FileType = kind;
            s.SummaryLine = "空快照";
            return s;
        }

        private static void AddUnit(this SemanticSnapshot snap, string key, string label, string value, string jumpTarget)
        {
            if (!snap.Units.ContainsKey(key))
                snap.OrderedKeys.Add(key);
            snap.Units[key] = value ?? "";
            snap.Labels[key] = label ?? key;
            snap.JumpTargets[key] = jumpTarget ?? "";
        }

        private static XDocument LoadZipXml(ZipArchive zip, string entryPath)
        {
            var norm = entryPath.Replace('\\', '/').TrimStart('/');
            var entry = zip.Entries.FirstOrDefault(e => String.Equals(e.FullName.Replace('\\', '/'), norm, StringComparison.OrdinalIgnoreCase));
            if (entry == null) return null;
            using (var s = entry.Open())
            {
                return XDocument.Load(s);
            }
        }

        private static Dictionary<string, string> ReadRelsMap(ZipArchive zip, string relsPath, string baseDir)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var doc = LoadZipXml(zip, relsPath);
            if (doc == null || doc.Root == null) return map;
            foreach (var rel in doc.Root.Elements())
            {
                if (rel.Name.LocalName != "Relationship") continue;
                var idAttr = rel.Attribute("Id");
                var targetAttr = rel.Attribute("Target");
                if (idAttr == null || targetAttr == null) continue;
                var target = targetAttr.Value.Replace('\\', '/');
                if (target.StartsWith("/"))
                    target = target.TrimStart('/');
                else if (!String.IsNullOrEmpty(baseDir))
                    target = CombineZipPath(baseDir, target);
                map[idAttr.Value] = target;
            }
            return map;
        }

        private static string CombineZipPath(string baseDir, string rel)
        {
            var parts = new List<string>();
            foreach (var seg in (baseDir + "/" + rel).Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (seg == ".") continue;
                if (seg == "..")
                {
                    if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                }
                else parts.Add(seg);
            }
            return String.Join("/", parts.ToArray());
        }

        // ==================== 0. Word (.docx / .docm) Semantic Inspector ====================
        private static SemanticSnapshot InspectDocx(ZipArchive zip)
        {
            var snap = new SemanticSnapshot();
            snap.FileType = "Word 文档 (.docx)";

            var docXml = LoadZipXml(zip, "word/document.xml");
            int paraCount = 0;
            int tableCount = 0;
            int insCount = 0;
            int delCount = 0;

            if (docXml != null && docXml.Root != null)
            {
                var body = docXml.Root.Elements().FirstOrDefault(x => x.Name.LocalName == "body") ?? docXml.Root;
                insCount = body.Descendants().Count(x => x.Name.LocalName == "ins");
                delCount = body.Descendants().Count(x => x.Name.LocalName == "del");

                foreach (var p in body.Elements().Where(x => x.Name.LocalName == "p"))
                {
                    var texts = p.Descendants().Where(x => x.Name.LocalName == "t" || x.Name.LocalName == "delText")
                        .Select(t => t.Value).ToArray();
                    var line = String.Concat(texts).Trim();
                    if (String.IsNullOrEmpty(line)) continue;

                    paraCount++;
                    string styleId = "";
                    var pPr = p.Elements().FirstOrDefault(x => x.Name.LocalName == "pPr");
                    if (pPr != null)
                    {
                        var pStyle = pPr.Elements().FirstOrDefault(x => x.Name.LocalName == "pStyle");
                        var valAttr = pStyle != null ? pStyle.Attributes().FirstOrDefault(a => a.Name.LocalName == "val") : null;
                        if (valAttr != null) styleId = valAttr.Value;
                    }

                    int pIns = p.Descendants().Count(x => x.Name.LocalName == "ins");
                    int pDel = p.Descendants().Count(x => x.Name.LocalName == "del");
                    string revNote = (pIns > 0 || pDel > 0) ? String.Format(" [修订 +{0}/-{1}]", pIns, pDel) : "";
                    string prefix = !String.IsNullOrEmpty(styleId) ? ("[" + styleId + "] ") : "";

                    string key = "PARA:" + paraCount.ToString(CultureInfo.InvariantCulture);
                    string label = String.Format("第 {0} 段 ({1})", paraCount, SemanticDiffReport.TrimSingleLine(line, 24));
                    snap.AddUnit(key, label, prefix + line + revNote, key);
                }

                foreach (var tbl in body.Elements().Where(x => x.Name.LocalName == "tbl"))
                {
                    tableCount++;
                    var rows = tbl.Elements().Where(x => x.Name.LocalName == "tr").ToList();
                    var rowTexts = new List<string>();
                    foreach (var r in rows.Take(12))
                    {
                        var cells = r.Elements().Where(x => x.Name.LocalName == "tc")
                            .Select(tc => String.Concat(tc.Descendants().Where(x => x.Name.LocalName == "t").Select(t => t.Value).ToArray()).Trim())
                            .ToArray();
                        rowTexts.Add(String.Join(" | ", cells));
                    }
                    string key = "WTABLE:" + tableCount.ToString(CultureInfo.InvariantCulture);
                    snap.AddUnit(key, String.Format("表格 #{0} ({1} 行)", tableCount, rows.Count),
                        String.Join(" / ", rowTexts.ToArray()), "PARA:1");
                }
            }

            // Parse reviewer comments (word/comments.xml)
            var commentsXml = LoadZipXml(zip, "word/comments.xml");
            int commentCount = 0;
            if (commentsXml != null && commentsXml.Root != null)
            {
                foreach (var cm in commentsXml.Root.Elements().Where(x => x.Name.LocalName == "comment"))
                {
                    commentCount++;
                    var idAttr = cm.Attributes().FirstOrDefault(a => a.Name.LocalName == "id");
                    var authorAttr = cm.Attributes().FirstOrDefault(a => a.Name.LocalName == "author");
                    string cid = idAttr != null ? idAttr.Value : commentCount.ToString(CultureInfo.InvariantCulture);
                    string author = authorAttr != null ? authorAttr.Value : "审阅人";
                    string ctext = String.Concat(cm.Descendants().Where(x => x.Name.LocalName == "t").Select(t => t.Value).ToArray()).Trim();
                    snap.AddUnit("WCOMMENT:" + cid, "批注 #" + cid + " (" + author + ")", ctext, "PARA:1");
                }
            }

            snap.SummaryLine = String.Format("共 {0} 个非空段落 · {1} 张表格 · {2} 条批注 · 修订(+{3}/-{4})",
                paraCount, tableCount, commentCount, insCount, delCount);
            return snap;
        }

        // ==================== 1. PowerPoint (.pptx) Semantic Inspector ====================
        private static SemanticSnapshot InspectPptx(ZipArchive zip)
        {
            var snap = new SemanticSnapshot();
            snap.FileType = "PowerPoint 演示文稿 (.pptx)";

            var slidePaths = new List<string>();
            var presDoc = LoadZipXml(zip, "ppt/presentation.xml");
            var rels = ReadRelsMap(zip, "ppt/_rels/presentation.xml.rels", "ppt");

            if (presDoc != null && presDoc.Root != null)
            {
                foreach (var sldId in presDoc.Root.Descendants().Where(x => x.Name.LocalName == "sldId"))
                {
                    var rAttr = sldId.Attributes().FirstOrDefault(a => a.Name.LocalName == "id");
                    string path;
                    if (rAttr != null && rels.TryGetValue(rAttr.Value, out path))
                        slidePaths.Add(path);
                }
            }

            if (slidePaths.Count == 0)
            {
                slidePaths.AddRange(zip.Entries
                    .Select(e => e.FullName.Replace('\\', '/'))
                    .Where(p => p.StartsWith("ppt/slides/slide", StringComparison.OrdinalIgnoreCase) && p.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    .OrderBy(p => p.Length).ThenBy(p => p));
            }

            int totalShapes = 0;
            int mediaCount = zip.Entries.Count(e => e.FullName.Replace('\\', '/').StartsWith("ppt/media/", StringComparison.OrdinalIgnoreCase));

            for (int i = 0; i < slidePaths.Count; i++)
            {
                int slideNo = i + 1;
                var sDoc = LoadZipXml(zip, slidePaths[i]);
                if (sDoc == null || sDoc.Root == null) continue;

                int shapes = sDoc.Root.Descendants().Count(x => x.Name.LocalName == "sp" || x.Name.LocalName == "pic" || x.Name.LocalName == "graphicFrame");
                int pics = sDoc.Root.Descendants().Count(x => x.Name.LocalName == "pic");
                int chartsOrTables = sDoc.Root.Descendants().Count(x => x.Name.LocalName == "graphicFrame");
                totalShapes += shapes;

                var paragraphs = new List<string>();
                foreach (var pNode in sDoc.Root.Descendants().Where(x => x.Name.LocalName == "p"))
                {
                    var runs = pNode.Descendants().Where(x => x.Name.LocalName == "t").Select(t => t.Value).ToArray();
                    var line = String.Concat(runs).Trim();
                    if (!String.IsNullOrEmpty(line))
                        paragraphs.Add(line);
                }

                // Check speaker notes via slide rels
                var slideFileName = Path.GetFileName(slidePaths[i]);
                var slideRels = ReadRelsMap(zip, "ppt/slides/_rels/" + slideFileName + ".rels", "ppt/slides");
                string notesText = "";
                foreach (var kv in slideRels)
                {
                    if (kv.Value.IndexOf("notesSlides/", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        var nDoc = LoadZipXml(zip, kv.Value);
                        if (nDoc != null && nDoc.Root != null)
                        {
                            var nRuns = nDoc.Root.Descendants().Where(x => x.Name.LocalName == "t").Select(t => t.Value.Trim()).Where(v => v.Length > 0).ToArray();
                            notesText = String.Join(" ", nRuns);
                        }
                    }
                }

                string title = paragraphs.Count > 0 ? SemanticDiffReport.TrimSingleLine(paragraphs[0], 36) : "无标题页";
                var bodyBuilder = new StringBuilder();
                bodyBuilder.AppendFormat("图元={0} (图片={1}, 图表/表格={2})", shapes, pics, chartsOrTables);
                if (paragraphs.Count > 0)
                    bodyBuilder.Append(" | 文本: " + String.Join(" ¶ ", paragraphs.ToArray()));
                if (!String.IsNullOrEmpty(notesText))
                    bodyBuilder.Append(" | 讲稿备注: " + notesText);

                string key = "SLIDE:" + slideNo.ToString(CultureInfo.InvariantCulture);
                string label = String.Format("第 {0} 页 ({1})", slideNo, title);
                snap.AddUnit(key, label, bodyBuilder.ToString(), "SLIDE:" + slideNo.ToString(CultureInfo.InvariantCulture));
            }

            snap.SummaryLine = String.Format("共 {0} 页幻灯片 · {1} 个图元 · {2} 个媒体资源", slidePaths.Count, totalShapes, mediaCount);
            return snap;
        }

        // ==================== 2. Excel (.xlsx / .xlsm) Semantic Inspector ====================
        private static SemanticSnapshot InspectXlsx(ZipArchive zip)
        {
            var snap = new SemanticSnapshot();
            snap.FileType = "Excel 工作簿 (.xlsx)";

            var sharedStrings = new List<string>();
            var sstDoc = LoadZipXml(zip, "xl/sharedStrings.xml");
            if (sstDoc != null && sstDoc.Root != null)
            {
                foreach (var si in sstDoc.Root.Elements().Where(x => x.Name.LocalName == "si"))
                {
                    var texts = si.Descendants().Where(x => x.Name.LocalName == "t").Select(t => t.Value).ToArray();
                    sharedStrings.Add(String.Concat(texts));
                }
            }

            var wbDoc = LoadZipXml(zip, "xl/workbook.xml");
            var rels = ReadRelsMap(zip, "xl/_rels/workbook.xml.rels", "xl");
            var sheets = new List<KeyValuePair<string, string>>();

            if (wbDoc != null && wbDoc.Root != null)
            {
                foreach (var sh in wbDoc.Root.Descendants().Where(x => x.Name.LocalName == "sheet"))
                {
                    var nameAttr = sh.Attribute("name");
                    var rIdAttr = sh.Attributes().FirstOrDefault(a => a.Name.LocalName == "id");
                    if (nameAttr == null || rIdAttr == null) continue;
                    string path;
                    if (rels.TryGetValue(rIdAttr.Value, out path))
                        sheets.Add(new KeyValuePair<string, string>(nameAttr.Value, path));
                }
            }

            int totalNonEmptyCells = 0;
            int totalFormulas = 0;
            const int MaxTrackedCellsPerSheet = 1500;

            foreach (var sh in sheets)
            {
                string sheetName = sh.Key;
                var shDoc = LoadZipXml(zip, sh.Value);
                if (shDoc == null || shDoc.Root == null) continue;

                int sheetCells = 0;
                foreach (var c in shDoc.Root.Descendants().Where(x => x.Name.LocalName == "c"))
                {
                    var rAttr = c.Attribute("r");
                    string cellRef = rAttr != null ? rAttr.Value : "";
                    if (String.IsNullOrEmpty(cellRef)) continue;

                    var tAttr = c.Attribute("t");
                    string cellType = tAttr != null ? tAttr.Value : "";
                    var fElem = c.Elements().FirstOrDefault(x => x.Name.LocalName == "f");
                    var vElem = c.Elements().FirstOrDefault(x => x.Name.LocalName == "v");
                    var isElem = c.Elements().FirstOrDefault(x => x.Name.LocalName == "is");

                    string formula = fElem != null ? fElem.Value : "";
                    string rawVal = vElem != null ? vElem.Value : "";
                    if (cellType == "s")
                    {
                        int idx;
                        if (Int32.TryParse(rawVal, out idx) && idx >= 0 && idx < sharedStrings.Count)
                            rawVal = sharedStrings[idx];
                    }
                    else if (cellType == "inlineStr" && isElem != null)
                    {
                        rawVal = String.Concat(isElem.Descendants().Where(x => x.Name.LocalName == "t").Select(t => t.Value).ToArray());
                    }
                    else if (cellType == "b")
                    {
                        rawVal = rawVal == "1" ? "TRUE" : "FALSE";
                    }

                    if (String.IsNullOrEmpty(formula) && String.IsNullOrEmpty(rawVal))
                        continue;

                    totalNonEmptyCells++;
                    sheetCells++;
                    if (!String.IsNullOrEmpty(formula)) totalFormulas++;

                    if (sheetCells <= MaxTrackedCellsPerSheet)
                    {
                        string repr = !String.IsNullOrEmpty(formula)
                            ? String.Format("={1}  |  值 {0}", rawVal, formula)
                            : rawVal;
                        string key = "CELL:" + sheetName + "!" + cellRef;
                        string label = sheetName + "!" + cellRef;
                        snap.AddUnit(key, label, repr, "CELL:" + sheetName + "!" + cellRef);
                    }
                }

                if (sheetCells > MaxTrackedCellsPerSheet)
                {
                    snap.AddUnit("SHEET_OVERFLOW:" + sheetName, sheetName + " (大表统计)",
                        "非空单元格总数=" + sheetCells, "CELL:" + sheetName + "!A1");
                }
            }

            // Track VBA macro binary if present (.xlsm)
            var vbaEntry = zip.Entries.FirstOrDefault(e => e.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase));
            if (vbaEntry != null)
            {
                using (var ms = new MemoryStream())
                using (var es = vbaEntry.Open())
                {
                    es.CopyTo(ms);
                    snap.AddUnit("VBA:PROJECT", "VBA 宏工程 (vbaProject.bin)", "Hash=" + ShortSha256(ms.ToArray()), "");
                }
            }

            snap.SummaryLine = String.Format("共 {0} 个工作表 · {1} 个非空单元格 · {2} 个公式", sheets.Count, totalNonEmptyCells, totalFormulas);
            return snap;
        }

        // ==================== 3. Visio (.vsdx / .vsdm) Semantic Inspector ====================
        private static SemanticSnapshot InspectVsdx(ZipArchive zip)
        {
            var snap = new SemanticSnapshot();
            snap.FileType = "Visio 绘图 (.vsdx)";

            var pagesDoc = LoadZipXml(zip, "visio/pages/pages.xml");
            var rels = ReadRelsMap(zip, "visio/pages/_rels/pages.xml.rels", "visio/pages");
            var pages = new List<KeyValuePair<string, string>>();

            if (pagesDoc != null && pagesDoc.Root != null)
            {
                int idx = 1;
                foreach (var pg in pagesDoc.Root.Elements().Where(x => x.Name.LocalName == "Page"))
                {
                    var nameAttr = pg.Attribute("Name") ?? pg.Attribute("NameU");
                    string pageName = nameAttr != null ? nameAttr.Value : ("Page-" + idx);
                    var relElem = pg.Elements().FirstOrDefault(x => x.Name.LocalName == "Rel");
                    var rAttr = relElem != null ? relElem.Attributes().FirstOrDefault(a => a.Name.LocalName == "id") : null;
                    string path;
                    if (rAttr != null && rels.TryGetValue(rAttr.Value, out path))
                        pages.Add(new KeyValuePair<string, string>(pageName, path));
                    idx++;
                }
            }

            if (pages.Count == 0)
            {
                int idx = 1;
                foreach (var p in zip.Entries.Select(e => e.FullName.Replace('\\', '/'))
                    .Where(p => p.StartsWith("visio/pages/page", StringComparison.OrdinalIgnoreCase) && p.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    .OrderBy(p => p.Length).ThenBy(p => p))
                {
                    pages.Add(new KeyValuePair<string, string>("Page-" + idx, p));
                    idx++;
                }
            }

            int totalShapes = 0;
            int totalConnects = 0;

            foreach (var pg in pages)
            {
                string pageName = pg.Key;
                var pDoc = LoadZipXml(zip, pg.Value);
                if (pDoc == null || pDoc.Root == null) continue;

                foreach (var shape in pDoc.Root.Descendants().Where(x => x.Name.LocalName == "Shape"))
                {
                    var idAttr = shape.Attribute("ID");
                    if (idAttr == null) continue;
                    string sid = idAttr.Value;
                    var nameUAttr = shape.Attribute("NameU") ?? shape.Attribute("Name");
                    string sname = nameUAttr != null ? nameUAttr.Value : ("Shape#" + sid);

                    var textElem = shape.Elements().FirstOrDefault(x => x.Name.LocalName == "Text");
                    string txt = textElem != null ? textElem.Value.Replace("\r", " ").Replace("\n", " / ").Trim() : "";

                    var cells = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var cell in shape.Elements().Where(x => x.Name.LocalName == "Cell"))
                    {
                        var nAttr = cell.Attribute("N");
                        var vAttr = cell.Attribute("V");
                        if (nAttr != null && vAttr != null)
                            cells[nAttr.Value] = FormatVisioNumber(vAttr.Value);
                    }

                    string geom = "";
                    string px, py, w, h;
                    if (cells.TryGetValue("PinX", out px) && cells.TryGetValue("PinY", out py))
                    {
                        cells.TryGetValue("Width", out w);
                        cells.TryGetValue("Height", out h);
                        geom = String.Format("坐标=({0},{1}) 尺寸=({2}x{3})", px, py, w ?? "-", h ?? "-");
                    }

                    totalShapes++;
                    var desc = new StringBuilder();
                    if (!String.IsNullOrEmpty(txt)) desc.Append("文本=\"" + txt + "\"");
                    if (!String.IsNullOrEmpty(geom))
                    {
                        if (desc.Length > 0) desc.Append(" | ");
                        desc.Append(geom);
                    }
                    if (desc.Length == 0) desc.Append("图元类型=" + sname);

                    string key = "SHAPE:" + pageName + "|" + sid;
                    string label = String.Format("{0} · 节点#{1} ({2})", pageName, sid, sname);
                    snap.AddUnit(key, label, desc.ToString(), "SHAPE:" + pageName + "|" + sid);
                }

                // Connector topology (<Connect FromSheet="10" ToSheet="4" .../>)
                var connGroups = new List<string>();
                foreach (var cn in pDoc.Root.Descendants().Where(x => x.Name.LocalName == "Connect"))
                {
                    var fromS = cn.Attribute("FromSheet");
                    var toS = cn.Attribute("ToSheet");
                    var fromCell = cn.Attribute("FromCell");
                    if (fromS != null && toS != null)
                    {
                        totalConnects++;
                        connGroups.Add(String.Format("线#{0}({1})->节点#{2}",
                            fromS.Value, fromCell != null ? fromCell.Value : "端点", toS.Value));
                    }
                }
                if (connGroups.Count > 0)
                {
                    connGroups.Sort(StringComparer.Ordinal);
                    snap.AddUnit("CONNECTS:" + pageName, pageName + " · 连线拓扑",
                        String.Join("; ", connGroups.ToArray()), "SHAPE:" + pageName + "|");
                }
            }

            snap.SummaryLine = String.Format("共 {0} 页画布 · {1} 个图形节点 · {2} 个拓扑连接点", pages.Count, totalShapes, totalConnects);
            return snap;
        }

        private static string FormatVisioNumber(string raw)
        {
            double val;
            if (Double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out val))
                return Math.Round(val, 2).ToString("0.##", CultureInfo.InvariantCulture);
            return raw;
        }

        private static SemanticSnapshot InspectGenericZip(ZipArchive zip, string ext)
        {
            var snap = new SemanticSnapshot();
            snap.FileType = "OpenXML 包 (" + ext + ")";
            foreach (var e in zip.Entries.OrderBy(x => x.FullName))
            {
                snap.AddUnit("ENTRY:" + e.FullName, e.FullName, "Size=" + e.Length, "");
            }
            snap.SummaryLine = "共 " + zip.Entries.Count + " 个内部组件";
            return snap;
        }
    }
}
