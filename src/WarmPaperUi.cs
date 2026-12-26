using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace OfficeGit
{
    public static class WarmPaperTheme
    {
        public static readonly Color Canvas = Color.FromArgb(246, 244, 239);      // #F6F4EF Warm Paper
        public static readonly Color Surface = Color.FromArgb(255, 255, 255);     // #FFFFFF Card
        public static readonly Color SurfaceSoft = Color.FromArgb(239, 235, 227); // #EFEBE3 Pill
        public static readonly Color Border = Color.FromArgb(223, 217, 206);      // #DFD9CE
        public static readonly Color Accent = Color.FromArgb(184, 67, 46);        // #B8432E Terracotta
        public static readonly Color AccentHover = Color.FromArgb(158, 53, 34);
        public static readonly Color Ink = Color.FromArgb(35, 31, 27);            // #231F1B
        public static readonly Color Muted = Color.FromArgb(114, 106, 96);        // #726A60
        public static readonly Color Added = Color.FromArgb(35, 120, 75);         // #23784B
        public static readonly Color Modified = Color.FromArgb(181, 110, 24);     // #B56E18
        public static readonly Color Removed = Color.FromArgb(184, 50, 39);       // #B83227

        public static Font FontRegular(float pt)
        {
            return new Font("Microsoft YaHei UI", pt, FontStyle.Regular, GraphicsUnit.Point);
        }

        public static Font FontBold(float pt)
        {
            return new Font("Microsoft YaHei UI", pt, FontStyle.Bold, GraphicsUnit.Point);
        }

        public static Font FontMono(float pt)
        {
            return new Font("Consolas", pt, FontStyle.Regular, GraphicsUnit.Point);
        }

        public static Button MakeButton(string text, bool primary)
        {
            var btn = new Button();
            btn.Text = text;
            btn.FlatStyle = FlatStyle.Flat;
            btn.Font = primary ? FontBold(9f) : FontRegular(8.75f);
            btn.Cursor = Cursors.Hand;
            if (primary)
            {
                btn.BackColor = Accent;
                btn.ForeColor = Color.White;
                btn.FlatAppearance.BorderSize = 0;
                btn.FlatAppearance.MouseOverBackColor = AccentHover;
            }
            else
            {
                btn.BackColor = Surface;
                btn.ForeColor = Ink;
                btn.FlatAppearance.BorderColor = Border;
                btn.FlatAppearance.BorderSize = 1;
                btn.FlatAppearance.MouseOverBackColor = SurfaceSoft;
            }
            return btn;
        }
    }

    public static class SimplePrompts
    {
        public static string AskText(IWin32Window owner, string title, string labelText, string initialValue)
        {
            using (var form = new Form())
            {
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterParent;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.ClientSize = new Size(440, 152);
                form.BackColor = WarmPaperTheme.Canvas;
                form.Font = WarmPaperTheme.FontRegular(9f);

                var lbl = new Label
                {
                    Text = labelText,
                    Left = 16,
                    Top = 16,
                    Width = 408,
                    Height = 22,
                    ForeColor = WarmPaperTheme.Ink
                };
                var box = new TextBox
                {
                    Text = initialValue ?? "",
                    Left = 16,
                    Top = 44,
                    Width = 408
                };
                var ok = WarmPaperTheme.MakeButton("确定", true);
                ok.SetBounds(252, 96, 82, 34);
                ok.DialogResult = DialogResult.OK;

                var cancel = WarmPaperTheme.MakeButton("取消", false);
                cancel.SetBounds(342, 96, 82, 34);
                cancel.DialogResult = DialogResult.Cancel;

                form.Controls.AddRange(new Control[] { lbl, box, ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                return form.ShowDialog(owner) == DialogResult.OK ? box.Text.Trim() : null;
            }
        }

        public static string PickFromList(IWin32Window owner, string title, string labelText, List<string> options, string current)
        {
            using (var form = new Form())
            {
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterParent;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.ClientSize = new Size(380, 260);
                form.BackColor = WarmPaperTheme.Canvas;
                form.Font = WarmPaperTheme.FontRegular(9f);

                var lbl = new Label { Text = labelText, Left = 16, Top = 14, Width = 348, Height = 22, ForeColor = WarmPaperTheme.Ink };
                var list = new ListBox { Left = 16, Top = 40, Width = 348, Height = 158, BackColor = WarmPaperTheme.Surface };
                foreach (var opt in options) list.Items.Add(opt);
                if (!String.IsNullOrEmpty(current) && list.Items.Contains(current))
                    list.SelectedItem = current;
                else if (list.Items.Count > 0)
                    list.SelectedIndex = 0;

                var ok = WarmPaperTheme.MakeButton("切换", true);
                ok.SetBounds(200, 210, 78, 34);
                ok.DialogResult = DialogResult.OK;
                var cancel = WarmPaperTheme.MakeButton("取消", false);
                cancel.SetBounds(286, 210, 78, 34);
                cancel.DialogResult = DialogResult.Cancel;

                list.DoubleClick += (s, e) => { if (list.SelectedItem != null) form.DialogResult = DialogResult.OK; };

                form.Controls.AddRange(new Control[] { lbl, list, ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                return (form.ShowDialog(owner) == DialogResult.OK && list.SelectedItem != null)
                    ? Convert.ToString(list.SelectedItem)
                    : null;
            }
        }
    }

    // ==================== Full Semantic Diff Viewer Dialog ====================
    public sealed class DiffViewerForm : Form
    {
        private readonly SemanticDiffReport report;
        private readonly Action<string> jumpHandler;
        private readonly ListView listView;
        private readonly TextBox oldBox;
        private readonly TextBox newBox;

        public DiffViewerForm(string title, SemanticDiffReport diffReport, Action<string> onJump)
        {
            report = diffReport ?? new SemanticDiffReport();
            jumpHandler = onJump;

            Text = title;
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(1080, 640);
            MinimumSize = new Size(720, 460);
            BackColor = WarmPaperTheme.Canvas;
            Font = WarmPaperTheme.FontRegular(9f);

            var topBar = new Panel { Dock = DockStyle.Top, Height = 64, Padding = new Padding(16, 10, 16, 8), BackColor = WarmPaperTheme.Surface };
            var summaryLbl = new Label
            {
                Dock = DockStyle.Top,
                Height = 26,
                Font = WarmPaperTheme.FontBold(9.5f),
                ForeColor = WarmPaperTheme.Ink,
                Text = String.Format("语义变更总览：+{0} 新增  |  ~{1} 修改  |  -{2} 删除",
                    report.AddedCount, report.ModifiedCount, report.RemovedCount)
            };
            var metaLbl = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 20,
                ForeColor = WarmPaperTheme.Muted,
                Text = "旧版：" + report.OldSummary + "    →    新版：" + report.NewSummary
            };
            topBar.Controls.Add(summaryLbl);
            topBar.Controls.Add(metaLbl);

            var split = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                Size = new Size(1040, 500),
                SplitterDistance = 256,
                Padding = new Padding(12)
            };

            listView = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                BackColor = WarmPaperTheme.Surface,
                ForeColor = WarmPaperTheme.Ink
            };
            listView.Columns.Add("类型", 80);
            listView.Columns.Add(onJump == null ? "位置" : "位置 (双击定位)", 260);
            listView.Columns.Add("语义变更摘要", 560);
            listView.Resize += (s, e) => listView.Columns[2].Width = Math.Max(280, listView.ClientSize.Width - 345);

            foreach (var item in report.Items)
            {
                var lvi = new ListViewItem(item.TagText());
                lvi.SubItems.Add(item.Location);
                lvi.SubItems.Add(item.Summary);
                lvi.Tag = item;
                if (item.Kind == DiffChangeKind.Added) lvi.ForeColor = WarmPaperTheme.Added;
                else if (item.Kind == DiffChangeKind.Removed) lvi.ForeColor = WarmPaperTheme.Removed;
                else lvi.ForeColor = WarmPaperTheme.Modified;
                listView.Items.Add(lvi);
            }

            if (report.Items.Count == 0)
            {
                var empty = new ListViewItem("无差异");
                empty.SubItems.Add("-");
                empty.SubItems.Add("未检测到文本、单元格数值/公式或节点拓扑变化。");
                listView.Items.Add(empty);
            }

            var detailSplit = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Vertical,
                Size = new Size(1040, 210),
                SplitterDistance = 518
            };

            oldBox = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(253, 246, 245),
                Font = WarmPaperTheme.FontRegular(9f)
            };
            newBox = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(244, 251, 247),
                Font = WarmPaperTheme.FontRegular(9f)
            };

            var leftGroup = new GroupBox { Text = "旧版本内容", Dock = DockStyle.Fill, Padding = new Padding(6) };
            leftGroup.Controls.Add(oldBox);
            var rightGroup = new GroupBox { Text = "新版本内容", Dock = DockStyle.Fill, Padding = new Padding(6) };
            rightGroup.Controls.Add(newBox);

            detailSplit.Panel1.Controls.Add(leftGroup);
            detailSplit.Panel2.Controls.Add(rightGroup);

            split.Panel1.Controls.Add(listView);
            split.Panel2.Controls.Add(detailSplit);

            var bottomBar = new Panel { Dock = DockStyle.Bottom, Height = 48, BackColor = WarmPaperTheme.Canvas };
            var jumpBtn = WarmPaperTheme.MakeButton("定位到选中项", true);
            jumpBtn.SetBounds(16, 8, 154, 32);
            jumpBtn.Visible = onJump != null;
            jumpBtn.Click += (s, e) => TriggerJump();

            var copyBtn = WarmPaperTheme.MakeButton("复制纯文本报告", false);
            copyBtn.SetBounds(onJump == null ? 16 : 180, 8, 176, 32);
            copyBtn.Click += (s, e) =>
            {
                try { Clipboard.SetText(report.ToPlainText()); MessageBox.Show(this, "已复制语义差异报告到剪贴板。", "OfficeGit"); }
                catch (Exception) { }
            };

            var closeBtn = WarmPaperTheme.MakeButton("关闭", false);
            closeBtn.SetBounds(onJump == null ? 202 : 366, 8, 88, 32);
            closeBtn.Click += (s, e) => Close();

            bottomBar.Controls.AddRange(new Control[] { jumpBtn, copyBtn, closeBtn });

            listView.SelectedIndexChanged += (s, e) =>
            {
                if (listView.SelectedItems.Count == 0) return;
                var it = listView.SelectedItems[0].Tag as SemanticDiffItem;
                if (it == null) return;
                oldBox.Text = String.IsNullOrEmpty(it.OldValue) ? "(无)" : it.OldValue;
                newBox.Text = String.IsNullOrEmpty(it.NewValue) ? "(无)" : it.NewValue;
            };
            listView.DoubleClick += (s, e) => TriggerJump();

            Controls.Add(split);
            Controls.Add(bottomBar);
            Controls.Add(topBar);

            if (listView.Items.Count > 0)
                listView.Items[0].Selected = true;
        }

        private void TriggerJump()
        {
            if (jumpHandler == null || listView.SelectedItems.Count == 0) return;
            var it = listView.SelectedItems[0].Tag as SemanticDiffItem;
            if (it != null && !String.IsNullOrEmpty(it.JumpTarget))
                jumpHandler(it.JumpTarget);
        }
    }

    // ==================== Reusable History & Version Control Sidebar Control ====================
    public class HistorySidebarControl : UserControl
    {
        private IOfficeHostAdapter host;
        private Action<string, GitWorkspaceInfo> invalidateRibbon;

        private Label docTitleLbl;
        private Label statusBadgeLbl;
        private Button branchBtn;
        private Button modeBtn;
        private Button refreshBtn;

        private TextBox commitMsgBox;
        private Button autoMsgBtn;
        private Button commitBtn;

        private ListBox commitsList;
        private List<GitCommitEntry> loadedCommits = new List<GitCommitEntry>();

        private string historyPath;
        private GitWorkspaceInfo historyWorkspace;
        private bool updatingList;
        private Button previewBtn;
        private Button undoBtn;
        private Button diffBtn;
        private Button restoreBtn;
        private Button exportBtn;

        private Label diffHeaderLbl;
        private ListView liveDiffList;

        private Button newBranchBtn;
        private Button remoteCfgBtn;
        private Button pullBtn;
        private Button pushBtn;

        public HistorySidebarControl()
        {
            BackColor = WarmPaperTheme.Canvas;
            Font = WarmPaperTheme.FontRegular(9f);
            Size = new Size(410, 720);
            BuildLayout();
            Resize += (s, e) => AdjustResponsiveWidths();
        }

        private void AdjustResponsiveWidths()
        {
            int w = Math.Max(280, ClientSize.Width);
            if (docTitleLbl != null && refreshBtn != null)
            {
                refreshBtn.Left = w - refreshBtn.Width - 12;
                docTitleLbl.Width = Math.Max(120, refreshBtn.Left - 20);
            }
            if (commitMsgBox != null && commitBtn != null)
            {
                commitMsgBox.Width = w - 24;
                commitBtn.Width = Math.Max(120, w - 118);
            }
            if (liveDiffList != null && liveDiffList.Columns.Count == 3)
            {
                liveDiffList.Columns[0].Width = 58;
                liveDiffList.Columns[1].Width = 116;
                liveDiffList.Columns[2].Width = Math.Max(140, liveDiffList.ClientSize.Width - 180);
            }
        }

        public void BindHost(IOfficeHostAdapter adapter, Action<string, GitWorkspaceInfo> onRibbonInvalidate, bool refresh = true)
        {
            host = adapter;
            invalidateRibbon = onRibbonInvalidate;
            if (refresh) RefreshState();
        }

        private void BuildLayout()
        {
            // 1. Top Document & Branch Card
            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 90,
                BackColor = WarmPaperTheme.Surface,
                Padding = new Padding(12, 10, 12, 8)
            };

            docTitleLbl = new Label
            {
                Left = 12,
                Top = 10,
                Width = 310,
                Height = 26,
                Font = WarmPaperTheme.FontBold(9.5f),
                ForeColor = WarmPaperTheme.Ink,
                AutoEllipsis = true,
                Text = "未保存文档"
            };

            refreshBtn = WarmPaperTheme.MakeButton("刷新", false);
            refreshBtn.SetBounds(316, 8, 52, 26);
            refreshBtn.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            refreshBtn.Click += (s, e) => RefreshState();

            branchBtn = WarmPaperTheme.MakeButton("分支: main", false);
            branchBtn.SetBounds(12, 38, 132, 26);
            branchBtn.Click += (s, e) => DoSwitchBranch();

            modeBtn = WarmPaperTheme.MakeButton("模式: 独立影子库", false);
            modeBtn.SetBounds(150, 38, 140, 26);
            modeBtn.Click += (s, e) => DoToggleRepoMode();

            statusBadgeLbl = new Label
            {
                Left = 12,
                Top = 68,
                Width = 350,
                Height = 18,
                Font = WarmPaperTheme.FontRegular(8.25f),
                ForeColor = WarmPaperTheme.Muted,
                Text = "保存文档后即可开启 Git 版本历史与语义对比"
            };

            topPanel.Controls.AddRange(new Control[] { docTitleLbl, refreshBtn, branchBtn, modeBtn, statusBadgeLbl });

            // 2. Commit Box Card
            var commitPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 106,
                BackColor = WarmPaperTheme.Canvas,
                Padding = new Padding(12, 8, 12, 6)
            };

            commitMsgBox = new TextBox
            {
                Left = 12,
                Top = 8,
                Width = 356,
                Height = 46,
                Multiline = true,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                BackColor = WarmPaperTheme.Surface,
                ForeColor = WarmPaperTheme.Ink
            };

            autoMsgBtn = WarmPaperTheme.MakeButton("智能摘要", false);
            autoMsgBtn.SetBounds(12, 60, 88, 34);
            autoMsgBtn.Click += (s, e) => FillSmartCommitSummary();

            commitBtn = WarmPaperTheme.MakeButton("提交版本快照 (Commit)", true);
            commitBtn.SetBounds(106, 60, 262, 34);
            commitBtn.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            commitBtn.Click += (s, e) => DoCommit(false);

            commitPanel.Controls.AddRange(new Control[] { commitMsgBox, autoMsgBtn, commitBtn });

            // 3. Bottom Remote & Branch Footer
            var bottomPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 46,
                BackColor = WarmPaperTheme.Surface,
                Padding = new Padding(10, 6, 10, 6)
            };

            newBranchBtn = WarmPaperTheme.MakeButton("新建分支", false);
            newBranchBtn.SetBounds(10, 8, 82, 30);
            newBranchBtn.Click += (s, e) => DoCreateBranch();

            remoteCfgBtn = WarmPaperTheme.MakeButton("远程配置", false);
            remoteCfgBtn.SetBounds(98, 8, 82, 30);
            remoteCfgBtn.Click += (s, e) => DoConfigureRemote();

            pullBtn = WarmPaperTheme.MakeButton("拉取 Pull", false);
            pullBtn.SetBounds(186, 8, 86, 30);
            pullBtn.Click += (s, e) => DoPullRemote();

            pushBtn = WarmPaperTheme.MakeButton("推送 Push", false);
            pushBtn.SetBounds(278, 8, 88, 30);
            pushBtn.Click += (s, e) => DoPushRemote();

            bottomPanel.Controls.AddRange(new Control[] { newBranchBtn, remoteCfgBtn, pullBtn, pushBtn });

            // 4. Center Split: Commit Graph History (top) + Live Semantic Diff & Click-to-Jump (bottom)
            var centerSplit = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                Size = new Size(400, 480),
                SplitterDistance = 240,
                Padding = new Padding(10, 4, 10, 4)
            };

            // Upper: Commit Graph List + Actions
            var histHeader = new Label
            {
                Dock = DockStyle.Top,
                Height = 22,
                Font = WarmPaperTheme.FontBold(8.75f),
                ForeColor = WarmPaperTheme.Ink,
                Text = "  版本历史  ·  按住 Ctrl 选两版对比"
            };

            var histActionBar = new TableLayoutPanel {
                Dock = DockStyle.Bottom, Height = 76, ColumnCount = 3, RowCount = 2,
                BackColor = WarmPaperTheme.Canvas
            };
            for (int i = 0; i < 3; i++) histActionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f/3));
            for (int i = 0; i < 2; i++) histActionBar.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            previewBtn = WarmPaperTheme.MakeButton("只读预览", false);
            previewBtn.Click += (s, e) => DoPreviewSelected();
            diffBtn = WarmPaperTheme.MakeButton("对比当前稿", true);
            diffBtn.Click += (s, e) => DoOpenDiffDialog();
            exportBtn = WarmPaperTheme.MakeButton("另存旧版", false);
            exportBtn.Click += (s, e) => DoExportSelected();
            restoreBtn = WarmPaperTheme.MakeButton("还原此版", false);
            restoreBtn.Click += (s, e) => DoRestoreSelected();
            undoBtn = WarmPaperTheme.MakeButton("撤销还原", false);
            undoBtn.Click += (s, e) => DoUndoRestore();
            var latestBtn = WarmPaperTheme.MakeButton("回到最新", false);
            latestBtn.Click += (s,e) => RefreshState(false);
            foreach (var button in new[] {previewBtn, diffBtn, exportBtn, restoreBtn, undoBtn, latestBtn}) {
                button.Dock = DockStyle.Fill;
                histActionBar.Controls.Add(button);
            }

            commitsList = new ListBox
            {
                Dock = DockStyle.Fill,
                SelectionMode = SelectionMode.MultiExtended,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = 46,
                BackColor = WarmPaperTheme.Surface,
                BorderStyle = BorderStyle.FixedSingle
            };
            commitsList.DrawItem += DrawCommitGraphItem;
            commitsList.SelectedIndexChanged += (s, e) => RefreshSelectedCommitDiffPreview();
            commitsList.DoubleClick += (s, e) => DoOpenDiffDialog();
            UpdateHistoryButtons();

            centerSplit.Panel1.Controls.Add(commitsList);
            centerSplit.Panel1.Controls.Add(histActionBar);
            centerSplit.Panel1.Controls.Add(histHeader);

            // Lower: Semantic Changes Preview (Double-click to jump!)
            diffHeaderLbl = new Label
            {
                Dock = DockStyle.Top,
                Height = 22,
                Font = WarmPaperTheme.FontBold(8.75f),
                ForeColor = WarmPaperTheme.Ink,
                Text = "  相对当前稿语义差异（双击直接跳转定位）"
            };

            liveDiffList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                BackColor = WarmPaperTheme.Surface
            };
            liveDiffList.Columns.Add("状态", 62);
            liveDiffList.Columns.Add("位置", 118);
            liveDiffList.Columns.Add("变更内容", 220);
            liveDiffList.DoubleClick += (s, e) =>
            {
                if (host == null || liveDiffList.SelectedItems.Count == 0 || commitsList.SelectedIndices.Count != 1 || !SameDocument()) return;
                var item = liveDiffList.SelectedItems[0].Tag as SemanticDiffItem;
                if (item != null && !String.IsNullOrEmpty(item.JumpTarget))
                    host.JumpToTarget(item.JumpTarget);
            };

            centerSplit.Panel2.Controls.Add(liveDiffList);
            centerSplit.Panel2.Controls.Add(diffHeaderLbl);

            Controls.Add(centerSplit);
            Controls.Add(bottomPanel);
            Controls.Add(commitPanel);
            Controls.Add(topPanel);
        }

        private void DrawCommitGraphItem(object sender, DrawItemEventArgs e)
        {
            e.DrawBackground();
            if (e.Index < 0 || e.Index >= loadedCommits.Count) return;

            var c = loadedCommits[e.Index];
            bool selected = (e.State & DrawItemState.Selected) != 0;
            var bg = selected ? Color.FromArgb(250, 236, 231) : WarmPaperTheme.Surface;
            using (var b = new SolidBrush(bg))
                e.Graphics.FillRectangle(b, e.Bounds);

            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;

            // Vertical Git graph rail + commit node circle
            int railX = e.Bounds.Left + 16;
            int centerY = e.Bounds.Top + e.Bounds.Height / 2;
            using (var railPen = new Pen(WarmPaperTheme.Border, 2f))
            {
                int topY = e.Index == 0 ? centerY : e.Bounds.Top;
                int botY = e.Index == loadedCommits.Count - 1 ? centerY : e.Bounds.Bottom;
                e.Graphics.DrawLine(railPen, railX, topY, railX, botY);
            }
            using (var dotBrush = new SolidBrush(e.Index == 0 ? WarmPaperTheme.Accent : WarmPaperTheme.Muted))
            {
                e.Graphics.FillEllipse(dotBrush, railX - 5, centerY - 5, 10, 10);
            }

            var subjectRect = new Rectangle(e.Bounds.Left + 32, e.Bounds.Top + 5, Math.Max(40, e.Bounds.Width - 40), 20);
            TextRenderer.DrawText(e.Graphics, c.Subject, WarmPaperTheme.FontBold(8.75f), subjectRect, WarmPaperTheme.Ink,
                TextFormatFlags.Left | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

            string meta = c.ShortHash + " · " + c.DateText + " · " + c.Author;
            if (!String.IsNullOrEmpty(c.BranchDecorations))
                meta = "[" + c.BranchDecorations + "] " + meta;

            var metaRect = new Rectangle(e.Bounds.Left + 32, e.Bounds.Top + 25, Math.Max(40, e.Bounds.Width - 40), 18);
            TextRenderer.DrawText(e.Graphics, meta, WarmPaperTheme.FontRegular(7.8f), metaRect,
                e.Index == 0 ? WarmPaperTheme.Accent : WarmPaperTheme.Muted,
                TextFormatFlags.Left | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

            using (var sep = new Pen(Color.FromArgb(240, 236, 228)))
                e.Graphics.DrawLine(sep, e.Bounds.Left + 32, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);
        }

        public void RefreshState() { RefreshState(true); }

        private bool SameDocument()
        {
            return !String.IsNullOrEmpty(historyPath) && host != null &&
                String.Equals(historyPath, host.GetActiveDocumentPath(), StringComparison.OrdinalIgnoreCase);
        }

        private void RefreshState(bool preserve)
        {
            if (host == null) return;
            docTitleLbl.Text = host.BrandName + " · " + host.GetActiveDocumentName();

            var docPath = host.GetActiveDocumentPath();
            var previous = preserve && SameDocument() ? Selection().Select(c => c.Hash).ToArray() : new string[0];
            historyPath = docPath;
            if (String.IsNullOrEmpty(docPath))
            {
                branchBtn.Text = "分支: -";
                modeBtn.Text = "未落盘";
                statusBadgeLbl.Text = "请先 Ctrl+S 保存文档到磁盘，即可启用 Git 版本历史";
                SetHistory(new List<GitCommitEntry>(), new string[0]);
                liveDiffList.Items.Clear();
                return;
            }

            try
            {
                var ws = GitEngine.ResolveWorkspace(docPath);
                if (invalidateRibbon != null) invalidateRibbon(docPath, ws);
                branchBtn.Text = "分支: " + ws.CurrentBranch;
                modeBtn.Text = ws.Mode == RepoTrackingMode.ProjectRepo ? "模式: 项目Git仓" : "模式: 独立影子库";
                modeBtn.Enabled = ws.HasEnclosingProjectRepo;

                statusBadgeLbl.Text = String.Format("累计 {0} 个版本 · {1}{2}",
                    ws.CommitCount,
                    ws.HasUncommittedChanges ? "当前有未提交修改" : "与最新提交一致",
                    String.IsNullOrEmpty(ws.RemoteUrl) ? "" : " · 已绑远程");

                historyWorkspace = ws;
                SetHistory(GitEngine.ListCommits(ws, Int32.MaxValue), previous);
                if (loadedCommits.Count == 0)
                    PopulateLiveDiff(OpenXmlDiffEngine.CompareSnapshots(null, OpenXmlDiffEngine.InspectFile(docPath)), "当前草稿语义结构预览");
                else RefreshSelectedCommitDiffPreview();
            }
            catch (Exception ex)
            {
                SetHistory(new List<GitCommitEntry>(), new string[0]);
                liveDiffList.Items.Clear();
                statusBadgeLbl.Text = "状态读取异常: " + ex.Message;
            }
        }

        // The log is newest-first. Comparisons always read from older to newer.
        private GitCommitEntry[] Selection()
        {
            return commitsList.SelectedIndices.Cast<int>().OrderByDescending(i => i)
                .Select(i => loadedCommits[i]).ToArray();
        }

        private void SetHistory(List<GitCommitEntry> entries, string[] previous)
        {
            updatingList = true;
            commitsList.BeginUpdate();
            try {
                commitsList.Items.Clear();
                loadedCommits = entries;
                foreach (var c in entries) {
                    int i = commitsList.Items.Add(c.ShortHash);
                    if (previous.Contains(c.Hash)) commitsList.SetSelected(i, true);
                }
                if (entries.Count > 0 && commitsList.SelectedIndices.Count == 0)
                    commitsList.SetSelected(0, true);
            } finally {
                commitsList.EndUpdate();
                updatingList = false;
            }
            UpdateHistoryButtons();
        }

        private void UpdateHistoryButtons()
        {
            int n = commitsList.SelectedIndices.Count;
            previewBtn.Enabled = exportBtn.Enabled = restoreBtn.Enabled = n == 1;
            undoBtn.Enabled = GitEngine.CanUndoRestore(loadedCommits);
            diffBtn.Enabled = n == 1 || n == 2;
            diffBtn.Text = n == 2 ? "对比两版" : "对比当前稿";
        }

        private void RefreshSelectedCommitDiffPreview()
        {
            if (updatingList) return;
            UpdateHistoryButtons();
            liveDiffList.Items.Clear();
            var rows = Selection();
            if (!SameDocument() || rows.Length < 1 || rows.Length > 2) {
                diffHeaderLbl.Text = !SameDocument() ? "  文档已切换，请刷新" : "  请选择一个或两个历史版本";
                return;
            }
            try
            {
                var report = GitEngine.CompareHistory(historyWorkspace, historyPath, rows[0].Hash, rows.Length == 2 ? rows[1].Hash : null);
                PopulateLiveDiff(report, String.Format("  {0} → {1}    +{2} / ~{3} / -{4}", rows[0].ShortHash,
                    rows.Length == 2 ? rows[1].ShortHash : "已保存稿", report.AddedCount, report.ModifiedCount, report.RemovedCount));
            }
            catch (Exception ex) { diffHeaderLbl.Text = "  读取失败：" + ex.Message; }
        }

        private void PopulateLiveDiff(SemanticDiffReport report, string header)
        {
            diffHeaderLbl.Text = header;
            liveDiffList.BeginUpdate();
            liveDiffList.Items.Clear();
            foreach (var it in report.Items)
            {
                var row = new ListViewItem(it.TagText());
                row.SubItems.Add(it.Location);
                row.SubItems.Add(it.Summary);
                row.Tag = it;
                if (it.Kind == DiffChangeKind.Added) row.ForeColor = WarmPaperTheme.Added;
                else if (it.Kind == DiffChangeKind.Removed) row.ForeColor = WarmPaperTheme.Removed;
                else row.ForeColor = WarmPaperTheme.Modified;
                liveDiffList.Items.Add(row);
            }
            if (report.Items.Count == 0)
            {
                var clean = new ListViewItem("一致");
                clean.SubItems.Add("-");
                clean.SubItems.Add("未检测到语义差异");
                clean.ForeColor = WarmPaperTheme.Muted;
                liveDiffList.Items.Add(clean);
            }
            liveDiffList.EndUpdate();
        }

        private string SaveForAction()
        {
            string path = host.GetActiveDocumentPath();
            if (String.IsNullOrEmpty(path) || !host.SaveActiveDocument() ||
                !String.Equals(path, host.GetActiveDocumentPath(), StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(this, "请先确认文档可写，并按 Ctrl+S 将当前稿保存到本地磁盘。", host.BrandName);
                return null;
            }
            return path;
        }

        public void FillSmartCommitSummary()
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (docPath == null) return;
            try {
                var report = GitEngine.CompareWorkingWithCommit(docPath, "HEAD");
                commitMsgBox.Text = report.AutoCommitMessage(Path.GetExtension(docPath));
            }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, host.BrandName); }
        }

        public void DoCommit(bool autoGenerateIfEmpty)
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (docPath == null) return;
            try
            {
                string msg = commitMsgBox.Text.Trim();
                var res = GitEngine.CommitSnapshot(docPath, msg);
                commitMsgBox.Text = "";
                RefreshState(false);
                statusBadgeLbl.Text = res;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void WithHistory(Action<string,GitCommitEntry[]> action, bool pair = false)
        {
            try {
                if (!SameDocument()) {
                    RefreshState(false);
                    throw new InvalidOperationException("已更新文档，请重新选择历史版本。");
                }
                var rows = Selection();
                if (rows.Length != 1 && !(pair && rows.Length == 2))
                    throw new InvalidOperationException(pair ? "请选择一个版本，或按住 Ctrl 选择两个版本。" : "请只选择一个历史版本。");
                action(historyPath, rows);
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        public void DoPreviewSelected()
        {
            WithHistory((path, rows) => {
                var row = rows[0];
                var snap = GitEngine.Preview(path, row.Hash);
                using (var dlg = new Form {
                    Text = host.BrandName + "   /   只读预览   ·   " + row.ShortHash + "   " + row.Subject,
                    Size = new Size(920,640), StartPosition = FormStartPosition.CenterScreen,
                    BackColor = WarmPaperTheme.Canvas, Font = WarmPaperTheme.FontRegular(10f)
                }) {
                    var body = new RichTextBox { ReadOnly = true, DetectUrls = false, Dock = DockStyle.Fill,
                        BorderStyle = BorderStyle.None, BackColor = Color.White, ForeColor = WarmPaperTheme.Ink,
                        Text = String.Join("\n\n", snap.OrderedKeys.Select(k => snap.Labels[k] + "\n" + snap.Units[k])) };
                    dlg.Padding = new Padding(20);
                    dlg.Controls.Add(body);
                    dlg.Controls.Add(new Label { Dock = DockStyle.Top, Height = 50, AutoEllipsis = true,
                        Text = row.DateText + "   ·   " + row.Author + "   ·   " + snap.SummaryLine });
                    dlg.ShowDialog(this);
                }
            });
        }

        public void DoOpenDiffDialog()
        {
            WithHistory((path, rows) => {
                bool pair = rows.Length == 2;
                if (!pair && (!host.SaveActiveDocument() || !SameDocument()))
                    throw new IOException("当前稿未保存成功，已取消对比。");
                var report = pair ? GitEngine.CompareTwoCommits(path, rows[0].Hash, rows[1].Hash)
                                  : GitEngine.CompareWorkingWithCommit(path, rows[0].Hash);
                string title = host.BrandName + "   /   " + Path.GetFileName(path) + "   ·   " +
                    rows[0].ShortHash + " → " + (pair ? rows[1].ShortHash : "当前稿");
                Action<string> jump = null;
                if (!pair) jump = target => { if (SameDocument()) host.JumpToTarget(target); };
                using (var dlg = new DiffViewerForm(title, report, jump)) dlg.ShowDialog(this);
            }, true);
        }

        public void DoRestoreSelected() { Restore(false); }
        public void DoUndoRestore() { Restore(true); }

        private void Restore(bool undo)
        {
            if (undo && GitEngine.CanUndoRestore(loadedCommits)) {
                updatingList = true;
                try { commitsList.ClearSelected(); commitsList.SetSelected(1, true); }
                finally { updatingList = false; }
                RefreshSelectedCommitDiffPreview();
            }
            WithHistory((path, rows) => {
                if (undo && !GitEngine.CanUndoRestore(loadedCommits))
                    throw new InvalidOperationException("没有可撤销的还原。");
                var target = rows[0];
                string title = undo ? "撤销上次还原" : "还原历史版本";
                string prompt = Path.GetFileName(path) + "\r\n\r\n目标版本  " + target.ShortHash + "  ·  " + target.DateText +
                    "\r\n" + target.Subject + "\r\n\r\n将保存并重新打开当前文档。未提交的修改会先存为保护快照，" +
                    "还原结果会成为新版本，已有记录全部保留。";
                if (MessageBox.Show(this, prompt, title, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                if (!SameDocument()) throw new IOException("文档已切换，已取消还原。");
                string result = "";
                host.ReplaceActiveDocumentSafely(closed => {
                    if (!String.Equals(closed, path, StringComparison.OrdinalIgnoreCase))
                        throw new IOException("文档路径变化，已取消还原。");
                    result = GitEngine.RestoreClosed(closed, target.Hash, undo);
                });
                if (!IsDisposed && !Disposing) {
                    RefreshState(false);
                    statusBadgeLbl.Text = result;
                }
            });
        }

        public void DoExportSelected()
        {
            WithHistory((path, rows) => {
                using (var sfd = new SaveFileDialog()) {
                    sfd.Title = "另存历史版本到新文件";
                    sfd.Filter = host.FileFilter;
                    sfd.FileName = Path.GetFileNameWithoutExtension(path) + "_" + rows[0].ShortHash + Path.GetExtension(path);
                    if (sfd.ShowDialog(this) != DialogResult.OK) return;
                    GitEngine.ExportVersion(path, rows[0].Hash, sfd.FileName);
                    statusBadgeLbl.Text = "已另存为 " + Path.GetFileName(sfd.FileName);
                }
            });
        }

        public void DoCreateBranch()
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (docPath == null) return;
            var name = SimplePrompts.AskText(this, host.BrandName + " · 新建分支", "请输入新分支名称（如 review-advisor 或 exp-v2）：", "");
            if (String.IsNullOrEmpty(name)) return;
            try
            {
                GitEngine.CreateBranch(docPath, name, true);
                RefreshState();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void DoSwitchBranch()
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (String.IsNullOrEmpty(docPath)) return;

            var ws = GitEngine.ResolveWorkspace(docPath);
            var branches = GitEngine.ListBranches(docPath);
            if (branches.Count <= 1)
            {
                MessageBox.Show(this, "当前仅有分支 [" + (ws != null ? ws.CurrentBranch : "main") + "]，可先点击「新建分支」创建并行版本线。", host.BrandName);
                return;
            }

            var target = SimplePrompts.PickFromList(this, host.BrandName + " · 切换分支", "选择要切换并加载的分支：", branches, ws.CurrentBranch);
            if (String.IsNullOrEmpty(target) || target == ws.CurrentBranch) return;

            try
            {
                if (ws.HasUncommittedChanges && ws.Mode == RepoTrackingMode.ShadowRepo)
                    GitEngine.CommitSnapshot(docPath, "切换分支前自动快照");

                host.ReplaceActiveDocumentSafely(closedPath =>
                {
                    GitEngine.SwitchBranchWhileClosed(closedPath, target);
                });
                RefreshState();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void DoToggleRepoMode()
        {
            if (host == null) return;
            var docPath = host.GetActiveDocumentPath();
            if (String.IsNullOrEmpty(docPath)) return;
            var ws = GitEngine.ResolveWorkspace(docPath);
            if (ws == null || !ws.HasEnclosingProjectRepo)
            {
                MessageBox.Show(this, "当前文档不在任何外部项目 Git 仓库内，将自动使用「独立影子库」模式进行完整版本跟踪。", host.BrandName);
                return;
            }

            var nextMode = ws.Mode == RepoTrackingMode.ShadowRepo ? RepoTrackingMode.ProjectRepo : RepoTrackingMode.ShadowRepo;
            GitEngine.SetPreferredMode(docPath, nextMode);
            RefreshState();
        }

        public void DoConfigureRemote()
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (docPath == null) return;
            var ws = GitEngine.ResolveWorkspace(docPath);
            var url = SimplePrompts.AskText(this, host.BrandName + " · 绑定远程 Git 仓库",
                "输入 Gitee / GitHub / 自建 Git 仓库地址 (origin)：", ws != null ? ws.RemoteUrl : "");
            if (String.IsNullOrEmpty(url)) return;
            try
            {
                GitEngine.ConfigureRemote(docPath, url);
                RefreshState();
                MessageBox.Show(this, "已绑定远程仓库：\r\n" + url, host.BrandName);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void DoPullRemote()
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (String.IsNullOrEmpty(docPath)) return;
            try
            {
                host.ReplaceActiveDocumentSafely(closedPath =>
                {
                    GitEngine.PullFromRemoteWhileClosed(closedPath);
                });
                RefreshState();
                MessageBox.Show(this, "已从远程仓库拉取并刷新当前文档。", host.BrandName);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void DoPushRemote()
        {
            if (host == null) return;
            var docPath = SaveForAction();
            if (String.IsNullOrEmpty(docPath)) return;
            try
            {
                var msg = GitEngine.PushToRemote(docPath);
                RefreshState();
                MessageBox.Show(this, msg, host.BrandName);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, host.BrandName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void DoOpenRepoFolder()
        {
            if (host == null) return;
            var docPath = host.GetActiveDocumentPath();
            string dir = GitEngine.BaseDataDir;
            if (!String.IsNullOrEmpty(docPath))
            {
                var ws = GitEngine.ResolveWorkspace(docPath);
                if (ws != null) dir = ws.ActiveRepoRoot;
            }
            Directory.CreateDirectory(dir);
            Process.Start("explorer.exe", dir);
        }
    }

    // ==================== Modeless Right-Docked ToolWindow Fallback (for Visio!) ====================
    public sealed class VisioSidebarForm : Form
    {
        public readonly HistorySidebarControl Sidebar;

        public VisioSidebarForm(string title)
        {
            Text = title;
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            StartPosition = FormStartPosition.Manual;
            Size = new Size(400, 760);
            MinimumSize = new Size(340, 480);
            BackColor = WarmPaperTheme.Canvas;

            var workArea = Screen.PrimaryScreen.WorkingArea;
            Location = new Point(Math.Max(0, workArea.Right - Width - 16), workArea.Top + 72);

            Sidebar = new HistorySidebarControl { Dock = DockStyle.Fill };
            Controls.Add(Sidebar);

            FormClosing += (s, e) =>
            {
                if (e.CloseReason == CloseReason.UserClosing)
                {
                    e.Cancel = true;
                    Hide();
                }
            };
        }
    }
}
