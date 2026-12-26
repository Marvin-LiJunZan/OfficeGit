using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficeGit
{
    internal sealed class Win32WindowWrap : IWin32Window
    {
        private readonly IntPtr handle;
        public Win32WindowWrap(IntPtr h) { handle = h; }
        public IntPtr Handle { get { return handle; } }
    }

    // ActiveX CustomTaskPane UserControls (unique CLSID/ProgId per host so Office caches cleanly)
    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40102"), ProgId("PPTGit.HistoryPane")]
    public sealed class PptHistoryPaneControl : HistorySidebarControl { }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40202"), ProgId("ExcelGit.HistoryPane")]
    public sealed class ExcelHistoryPaneControl : HistorySidebarControl { }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40302"), ProgId("VisioGit.HistoryPane")]
    public sealed class VisioHistoryPaneControl : HistorySidebarControl { }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40402"), ProgId("DocGit.HistoryPane")]
    public sealed class WordHistoryPaneControl : HistorySidebarControl { }

    public abstract class OfficeGitConnectBase : IDTExtensibility2, IRibbonExtensibility, IOfficeGitActions, ICustomTaskPaneConsumer
    {
        private const int MsoCTPDockPositionRight = 2;

        protected IOfficeHostAdapter host;
        private dynamic ribbonUi;
        private ICTPFactory ctpFactory;
        private readonly Dictionary<string, object> taskPanesByKey = new Dictionary<string, object>(StringComparer.Ordinal);
        private VisioSidebarForm floatingSidebar;

        protected abstract OfficeHostKind HostKind { get; }
        protected abstract string PaneProgId { get; }
        protected abstract string TabTitle { get; }
        protected abstract IOfficeHostAdapter CreateAdapter(object application);

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            try { Application.EnableVisualStyles(); } catch (Exception) { }
            host = CreateAdapter(application);
            if (addInInst != null)
            {
                try { ((dynamic)addInInst).Object = this; } catch (Exception) { }
            }
        }

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            ctpFactory = CTPFactoryInst;
        }

        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { CleanupPanes(); }

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            CleanupPanes();
            host = null;
        }

        private void CleanupPanes()
        {
            if (floatingSidebar != null)
            {
                try { floatingSidebar.Dispose(); } catch (Exception) { }
                floatingSidebar = null;
            }
            taskPanesByKey.Clear();
            ctpFactory = null;
        }

        public string GetCustomUI(string ribbonId)
        {
            return BuildRibbonXml(TabTitle);
        }

        public void OnRibbonLoad(object ribbon)
        {
            ribbonUi = ribbon;
        }

        public void ActivateOfficeGitTab()
        {
            if (ribbonUi != null)
            {
                try { ribbonUi.ActivateTab("OfficeGitTab"); } catch (Exception) { }
            }
            EnsureSidebar(false);
        }

        // Office can ask for both labels repeatedly while laying out its ribbon.
        // Never start Git or initialize a repository from a label callback.
        private GitWorkspaceInfo ribbonWorkspace;
        private string ribbonPath;

        private void InvalidateRibbon(string path, GitWorkspaceInfo workspace)
        {
            ribbonPath = path;
            ribbonWorkspace = workspace;
            if (ribbonUi == null) return;
            try { ribbonUi.Invalidate(); } catch (Exception) { }
        }

        private GitWorkspaceInfo CurrentRibbonWorkspace()
        {
            return host != null && ribbonWorkspace != null &&
                String.Equals(ribbonPath, host.GetActiveDocumentPath(), StringComparison.OrdinalIgnoreCase)
                ? ribbonWorkspace : null;
        }

        public string GetModeLabel(object control)
        {
            var ws = CurrentRibbonWorkspace();
            if (ws == null) return "切换仓库模式";
            return ws.Mode == RepoTrackingMode.ProjectRepo ? "项目Git仓" : "独立影子库";
        }

        public string GetBranchLabel(object control)
        {
            var ws = CurrentRibbonWorkspace();
            return ws == null ? "切换分支" : "分支: " + ws.CurrentBranch;
        }

        private HistorySidebarControl EnsureSidebar(bool toggleVisibility)
        {
            if (host == null) return null;

            // Path A: Native Office CustomTaskPane (PowerPoint & Excel)
            if (ctpFactory != null && HostKind != OfficeHostKind.Visio)
            {
                string key = "default";
                object win = host.GetActiveWindowObject();
                if (win != null)
                {
                    try { key = "win_" + RuntimeHelpersHash(win); } catch (Exception) { }
                }

                object ctp;
                if (taskPanesByKey.TryGetValue(key, out ctp) && ctp != null)
                {
                    try
                    {
                        dynamic d = ctp;
                        bool curVis = (bool)d.Visible;
                        d.Visible = toggleVisibility ? !curVis : true;
                        var ctrl = d.ContentControl as HistorySidebarControl;
                        if (ctrl != null && (bool)d.Visible) ctrl.RefreshState();
                        return ctrl;
                    }
                    catch (Exception)
                    {
                        taskPanesByKey.Remove(key);
                    }
                }

                try
                {
                    object created = HostKind == OfficeHostKind.PowerPoint && win != null
                        ? ctpFactory.CreateCTP(PaneProgId, TabTitle + " · 版本控制", win)
                        : ctpFactory.CreateCTP(PaneProgId, TabTitle + " · 版本控制", Type.Missing);
                    dynamic nativeCtp = created;
                    nativeCtp.DockPosition = MsoCTPDockPositionRight;
                    nativeCtp.Width = 400;
                    var sidebar = nativeCtp.ContentControl as HistorySidebarControl;
                    if (sidebar == null) {
                        nativeCtp.Delete();
                        throw new InvalidOperationException("任务窗格不可用。");
                    }
                    sidebar.BindHost(host, InvalidateRibbon);
                    nativeCtp.Visible = true;
                    taskPanesByKey[key] = created;
                    return sidebar;
                }
                catch (Exception)
                {
                    // Fallback to owned toolwindow if CTP fails for any reason
                }
            }

            // Path B: Owned Right-Docked Modeless ToolWindow (Visio & fallback)
            if (floatingSidebar == null || floatingSidebar.IsDisposed)
            {
                floatingSidebar = new VisioSidebarForm(TabTitle + " · Git 版本控制侧栏");
                floatingSidebar.Sidebar.BindHost(host, InvalidateRibbon, false);
            }

            if (floatingSidebar.Visible)
            {
                if (toggleVisibility)
                {
                    floatingSidebar.Hide();
                    return floatingSidebar.Sidebar;
                }
            }
            else
            {
                IntPtr hwnd = host.GetActiveWindowHandle();
                if (hwnd != IntPtr.Zero)
                    floatingSidebar.Show(new Win32WindowWrap(hwnd));
                else
                    floatingSidebar.Show();
            }
            floatingSidebar.Sidebar.RefreshState();
            return floatingSidebar.Sidebar;
        }

        private static string RuntimeHelpersHash(object o)
        {
            return System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(o).ToString();
        }

        // ==================== Ribbon Action Callbacks ====================
        public void OnTogglePane(object control) { EnsureSidebar(true); }

        public void OnQuickCommit(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoCommit(false);
        }

        public void OnSmartCommit(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.FillSmartCommitSummary();
        }

        public void OnSemanticDiff(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoOpenDiffDialog();
        }

        public void OnRestoreVersion(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoRestoreSelected();
        }

        public void OnPreviewVersion(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoPreviewSelected();
        }

        public void OnUndoRestore(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoUndoRestore();
        }

        public void OnExportVersion(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoExportSelected();
        }

        public void OnCreateBranch(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoCreateBranch();
        }

        public void OnSwitchBranch(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoSwitchBranch();
        }

        public void OnToggleRepoMode(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoToggleRepoMode();
        }

        public void OnConfigureRemote(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoConfigureRemote();
        }

        public void OnPullRemote(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoPullRemote();
        }

        public void OnPushRemote(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoPushRemote();
        }

        public void OnOpenRepoFolder(object control)
        {
            var sb = EnsureSidebar(false);
            if (sb != null) sb.DoOpenRepoFolder();
        }

        public void OnAbout(object control)
        {
            MessageBox.Show(
                TabTitle + " v1.1 (OfficeGit 四合一科研版本管理套件)\r\n\r\n" +
                "• 覆盖 Word / PowerPoint / Excel / Visio 四大科研生产力软件\r\n" +
                "• 致敬并感谢原开源项目 WordGit (@QTH1225 / Yana)：github.com/QTH1225/WordGit\r\n" +
                "• 内置 OpenXML 深度语义对比引擎（段落批注 / 幻灯片逐页 / 单元格与公式 / Visio 节点与连线拓扑）\r\n" +
                "• 支持双击差异项一键定位到具体段落、幻灯片、单元格或流程图节点\r\n" +
                "• 支持「独立影子库」与「项目 Git 仓精准单文件暂存」双模式及 Gitee/GitHub 同步",
                "关于 " + TabTitle,
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }

        private static string BuildRibbonXml(string tabTitle)
        {
            return
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon>
    <tabs>
      <tab id=""OfficeGitTab"" label=""" + tabTitle + @""">
        <group id=""OgPanelGroup"" label=""工作台"">
          <button id=""OgTogglePane"" label=""版本历史侧栏"" size=""large"" imageMso=""HistoryMenu"" onAction=""OnTogglePane""
                  screentip=""打开或隐藏 Git 版本历史侧栏"" supertip=""在右侧打开暖纸风格 Git 版本图谱、语义差异与分支面板。"" />
          <button id=""OgQuickCommit"" label=""一键提交快照"" size=""large"" imageMso=""FileCheckIn"" onAction=""OnQuickCommit""
                  screentip=""保存并提交当前文档快照"" supertip=""自动保存当前文档，提取 OpenXML 语义摘要并提交一个 Git 版本快照。"" />
          <button id=""OgSmartSummary"" label=""生成变更摘要"" size=""normal"" imageMso=""AutoSummarize"" onAction=""OnSmartCommit""
                  screentip=""根据语义差异自动生成提交说明"" />
          <button id=""OgOpenRepo"" label=""打开仓库目录"" size=""normal"" imageMso=""Folder"" onAction=""OnOpenRepoFolder"" />
        </group>
        <group id=""OgDiffGroup"" label=""版本历史"">
          <button id=""OgSemanticDiff"" label=""版本对比"" size=""large"" imageMso=""CompareVersions"" onAction=""OnSemanticDiff""
                  screentip=""单选与当前稿对比，按住 Ctrl 选择两版互相对比"" supertip=""深度解析幻灯片文本/图元、Excel 单元格/公式或 Visio 节点/连线，并支持双击直接跳转定位。"" />
          <button id=""OgRestore"" label=""还原此版"" size=""large"" imageMso=""Undo"" onAction=""OnRestoreVersion""
                  screentip=""先保护当前稿，再将选中版本还原为新提交"" />
          <button id=""OgPreview"" label=""只读预览"" size=""normal"" imageMso=""FilePrintPreview"" onAction=""OnPreviewVersion"" />
          <button id=""OgUndoRestore"" label=""撤销还原"" size=""normal"" imageMso=""Redo"" onAction=""OnUndoRestore"" />
          <button id=""OgExport"" label=""导出历史副本"" size=""normal"" imageMso=""FileSaveAs"" onAction=""OnExportVersion"" />
        </group>
        <group id=""OgBranchGroup"" label=""分支与模式"">
          <button id=""OgSwitchBranch"" getLabel=""GetBranchLabel"" size=""large"" imageMso=""OutlineSubtotals"" onAction=""OnSwitchBranch""
                  screentip=""切换并加载其他 Git 分支版本"" />
          <button id=""OgNewBranch"" label=""新建分支"" size=""normal"" imageMso=""PlusSign"" onAction=""OnCreateBranch"" />
          <button id=""OgToggleMode"" getLabel=""GetModeLabel"" size=""normal"" imageMso=""DatabasePermissionsMenu"" onAction=""OnToggleRepoMode""
                  screentip=""在独立影子库与所在项目 Git 仓库（单文件暂存）之间切换"" />
        </group>
        <group id=""OgRemoteGroup"" label=""Gitee / GitHub 同步"">
          <button id=""OgPull"" label=""拉取 Pull"" size=""large"" imageMso=""Refresh"" onAction=""OnPullRemote"" />
          <button id=""OgPush"" label=""推送 Push"" size=""large"" imageMso=""ExportSharePointList"" onAction=""OnPushRemote"" />
          <button id=""OgRemoteCfg"" label=""远程仓库配置"" size=""normal"" imageMso=""HyperlinkInsert"" onAction=""OnConfigureRemote"" />
          <button id=""OgAbout"" label=""关于 " + tabTitle + @""" size=""normal"" imageMso=""Info"" onAction=""OnAbout"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }
    }

    // ==================== 3 Concrete Registered Office COM Entry Points ====================

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40101"), ProgId("PPTGit.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IOfficeGitActions))]
    public sealed class PptGitConnect : OfficeGitConnectBase
    {
        protected override OfficeHostKind HostKind { get { return OfficeHostKind.PowerPoint; } }
        protected override string PaneProgId { get { return "PPTGit.HistoryPane"; } }
        protected override string TabTitle { get { return "PPTGit"; } }
        protected override IOfficeHostAdapter CreateAdapter(object application) { return new PowerPointHostAdapter(application); }
    }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40201"), ProgId("ExcelGit.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IOfficeGitActions))]
    public sealed class ExcelGitConnect : OfficeGitConnectBase
    {
        protected override OfficeHostKind HostKind { get { return OfficeHostKind.Excel; } }
        protected override string PaneProgId { get { return "ExcelGit.HistoryPane"; } }
        protected override string TabTitle { get { return "ExcelGit"; } }
        protected override IOfficeHostAdapter CreateAdapter(object application) { return new ExcelHostAdapter(application); }
    }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40301"), ProgId("VisioGit.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IOfficeGitActions))]
    public sealed class VisioGitConnect : OfficeGitConnectBase
    {
        protected override OfficeHostKind HostKind { get { return OfficeHostKind.Visio; } }
        protected override string PaneProgId { get { return "VisioGit.HistoryPane"; } }
        protected override string TabTitle { get { return "VisioGit"; } }
        protected override IOfficeHostAdapter CreateAdapter(object application) { return new VisioHostAdapter(application); }
    }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40401"), ProgId("DocGit.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IOfficeGitActions))]
    public sealed class WordGitFallbackConnect : OfficeGitConnectBase
    {
        protected override OfficeHostKind HostKind { get { return OfficeHostKind.Word; } }
        protected override string PaneProgId { get { return "DocGit.HistoryPane"; } }
        protected override string TabTitle { get { return "WordGit+"; } }
        protected override IOfficeHostAdapter CreateAdapter(object application) { return new WordHostAdapter(application); }
    }
}
