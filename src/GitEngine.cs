using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace OfficeGit
{
    public enum RepoTrackingMode
    {
        ShadowRepo = 0,
        ProjectRepo = 1
    }

    public sealed class GitCommitEntry
    {
        public string Hash;
        public string ShortHash;
        public string BranchDecorations;
        public string Author;
        public string DateText;
        public string Subject;
    }

    public sealed class GitWorkspaceInfo
    {
        public RepoTrackingMode Mode;
        public bool HasEnclosingProjectRepo;
        public string EnclosingProjectRoot;
        public string ActiveRepoRoot;
        public string TrackedDocRelPath;
        public string CurrentBranch;
        public string RemoteUrl;
        public bool HasUncommittedChanges;
        public int CommitCount;
    }

    public sealed class GitCmdResult
    {
        public int ExitCode;
        public string StdOut;
        public string StdErr;
        public bool Ok { get { return ExitCode == 0; } }
    }

    public static class GitEngine
    {
        private static string cachedGitExe;

        public static string BaseDataDir
        {
            get
            {
                var custom = Environment.GetEnvironmentVariable("OFFICEGIT_HOME");
                if (!String.IsNullOrEmpty(custom)) return custom;
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeGit");
            }
        }

        public static string FindGitExecutable()
        {
            if (!String.IsNullOrEmpty(cachedGitExe) && File.Exists(cachedGitExe))
                return cachedGitExe;

            var explicitGit = Environment.GetEnvironmentVariable("OFFICEGIT_GIT");
            if (!String.IsNullOrEmpty(explicitGit) && File.Exists(explicitGit))
            {
                cachedGitExe = explicitGit;
                return cachedGitExe;
            }

            var candidates = new List<string>();
            var pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
            foreach (var dir in pathEnv.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                try
                {
                    var p = Path.Combine(dir.Trim(), "git.exe");
                    if (File.Exists(p)) { cachedGitExe = p; return p; }
                }
                catch (Exception) { }
            }

            candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Git\cmd\git.exe"));
            candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Git\cmd\git.exe"));
            candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Programs\Git\cmd\git.exe"));
            candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"WordGit\git\cmd\git.exe"));

            foreach (var c in candidates)
            {
                if (!String.IsNullOrEmpty(c) && File.Exists(c))
                {
                    cachedGitExe = c;
                    return c;
                }
            }
            throw new InvalidOperationException("未检测到 Git (git.exe)。请先安装 Git for Windows。");
        }

        private static ProcessStartInfo GitStart(string workingDir, params string[] args)
        {
            var gitExe = FindGitExecutable();
            var psi = new ProcessStartInfo();
            psi.FileName = gitExe;
            psi.WorkingDirectory = workingDir;
            psi.Arguments = BuildArgumentString(args);
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;

            // Clean inherited GIT_* variables just like WordGit for deterministic repo isolation
            var toRemove = new List<string>();
            foreach (System.Collections.DictionaryEntry kv in psi.EnvironmentVariables)
            {
                var k = Convert.ToString(kv.Key);
                if (k != null && k.StartsWith("GIT_", StringComparison.OrdinalIgnoreCase))
                    toRemove.Add(k);
            }
            foreach (var k in toRemove) psi.EnvironmentVariables.Remove(k);
            psi.EnvironmentVariables["GIT_LITERAL_PATHSPECS"] = "1";
            psi.EnvironmentVariables["GIT_TERMINAL_PROMPT"] = "0";
            psi.EnvironmentVariables["LC_ALL"] = "C.UTF-8";

            return psi;
        }

        public static GitCmdResult RunGit(string workingDir, params string[] args)
        {
            using (var proc = Process.Start(GitStart(workingDir, args)))
            {
                var stdout = proc.StandardOutput.ReadToEndAsync();
                var stderr = proc.StandardError.ReadToEndAsync();
                if (!proc.WaitForExit(30000))
                {
                    try { proc.Kill(); } catch (Exception) { }
                    return new GitCmdResult { ExitCode = -1, StdOut = "", StdErr = "Git 命令执行超时。" };
                }
                return new GitCmdResult
                {
                    ExitCode = proc.ExitCode,
                    StdOut = stdout.Result.Trim(),
                    StdErr = stderr.Result.Trim()
                };
            }
        }

        private static string BuildArgumentString(string[] args)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < args.Length; i++)
            {
                if (i > 0) sb.Append(' ');
                sb.Append(QuoteArg(args[i] ?? ""));
            }
            return sb.ToString();
        }

        private static string QuoteArg(string arg)
        {
            if (arg.Length > 0 && arg.IndexOfAny(new[] { ' ', '\t', '\n', '\v', '\"' }) < 0)
                return arg;
            var sb = new StringBuilder();
            sb.Append('\"');
            int backslashes = 0;
            foreach (char ch in arg)
            {
                if (ch == '\\') backslashes++;
                else if (ch == '\"')
                {
                    sb.Append('\\', backslashes * 2 + 1);
                    sb.Append('\"');
                    backslashes = 0;
                }
                else
                {
                    if (backslashes > 0) { sb.Append('\\', backslashes); backslashes = 0; }
                    sb.Append(ch);
                }
            }
            if (backslashes > 0) sb.Append('\\', backslashes * 2);
            sb.Append('\"');
            return sb.ToString();
        }

        // Mode preference per document path stored in %LOCALAPPDATA%\OfficeGit\modes.txt
        private static string ModeStoreFile { get { return Path.Combine(BaseDataDir, "repo_modes.tsv"); } }

        public static RepoTrackingMode GetPreferredMode(string docPath, out string enclosingGitRoot)
        {
            enclosingGitRoot = DetectEnclosingGitRoot(docPath);
            if (String.IsNullOrEmpty(enclosingGitRoot))
                return RepoTrackingMode.ShadowRepo;

            try
            {
                if (File.Exists(ModeStoreFile))
                {
                    var full = Path.GetFullPath(docPath);
                    foreach (var line in File.ReadAllLines(ModeStoreFile, Encoding.UTF8))
                    {
                        var parts = line.Split('\t');
                        if (parts.Length >= 2 && String.Equals(parts[0], full, StringComparison.OrdinalIgnoreCase))
                            return parts[1] == "project" ? RepoTrackingMode.ProjectRepo : RepoTrackingMode.ShadowRepo;
                    }
                }
            }
            catch (Exception) { }
            // Default to ShadowRepo so standalone commits/branches never disturb dirty code repos unless toggled!
            return RepoTrackingMode.ShadowRepo;
        }

        public static void SetPreferredMode(string docPath, RepoTrackingMode mode)
        {
            Directory.CreateDirectory(BaseDataDir);
            var full = Path.GetFullPath(docPath);
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (File.Exists(ModeStoreFile))
            {
                foreach (var line in File.ReadAllLines(ModeStoreFile, Encoding.UTF8))
                {
                    var parts = line.Split('\t');
                    if (parts.Length >= 2) dict[parts[0]] = parts[1];
                }
            }
            dict[full] = mode == RepoTrackingMode.ProjectRepo ? "project" : "shadow";
            var outLines = dict.Select(kv => kv.Key + "\t" + kv.Value).ToArray();
            File.WriteAllLines(ModeStoreFile, outLines, Encoding.UTF8);
        }

        public static string DetectEnclosingGitRoot(string docPath)
        {
            if (String.IsNullOrEmpty(docPath)) return null;
            var dir = Path.GetDirectoryName(Path.GetFullPath(docPath));
            if (String.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return null;
            var res = RunGit(dir, "rev-parse", "--show-toplevel");
            if (!res.Ok || String.IsNullOrEmpty(res.StdOut)) return null;
            var root = res.StdOut.Replace('/', '\\').Trim();
            // Do not treat OfficeGit's own shadow repo folder as a project repo
            if (root.StartsWith(BaseDataDir, StringComparison.OrdinalIgnoreCase)) return null;
            return root;
        }

        public static string GetShadowRepoDir(string docPath)
        {
            var full = Path.GetFullPath(docPath);
            var safeName = Path.GetFileNameWithoutExtension(full);
            foreach (var bad in Path.GetInvalidFileNameChars())
                safeName = safeName.Replace(bad, '_');
            if (safeName.Length > 24) safeName = safeName.Substring(0, 24);

            string hash10;
            using (var sha = SHA1.Create())
            {
                var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(full.ToLowerInvariant()));
                var sb = new StringBuilder();
                for (int i = 0; i < 5; i++) sb.Append(bytes[i].ToString("x2"));
                hash10 = sb.ToString();
            }

            var dir = Path.Combine(BaseDataDir, "repos", safeName + "-" + hash10);
            EnsureInitializedRepo(dir);
            return dir;
        }

        private static void EnsureInitializedRepo(string repoDir)
        {
            if (!Directory.Exists(repoDir))
                Directory.CreateDirectory(repoDir);
            if (!Directory.Exists(Path.Combine(repoDir, ".git")))
            {
                RunGit(repoDir, "init");
                RunGit(repoDir, "config", "core.longpaths", "true");
                RunGit(repoDir, "config", "core.quotepath", "false");
                EnsureRepoIdentity(repoDir);
            }
        }

        private static void EnsureRepoIdentity(string repoDir)
        {
            var nameRes = RunGit(repoDir, "config", "user.name");
            if (!nameRes.Ok || String.IsNullOrEmpty(nameRes.StdOut))
                RunGit(repoDir, "config", "user.name", Environment.UserName);
            var mailRes = RunGit(repoDir, "config", "user.email");
            if (!mailRes.Ok || String.IsNullOrEmpty(mailRes.StdOut))
                RunGit(repoDir, "config", "user.email", Environment.UserName + "@officegit.local");
        }

        public static GitWorkspaceInfo ResolveWorkspace(string docPath)
        {
            if (String.IsNullOrEmpty(docPath) || !File.Exists(docPath))
                return null;

            string projectRoot;
            var mode = GetPreferredMode(docPath, out projectRoot);
            var info = new GitWorkspaceInfo();
            info.HasEnclosingProjectRepo = !String.IsNullOrEmpty(projectRoot);
            info.EnclosingProjectRoot = projectRoot;
            info.Mode = info.HasEnclosingProjectRepo ? mode : RepoTrackingMode.ShadowRepo;

            if (info.Mode == RepoTrackingMode.ProjectRepo)
            {
                info.ActiveRepoRoot = projectRoot;
                info.TrackedDocRelPath = MakeRelativePath(projectRoot, Path.GetFullPath(docPath));
            }
            else
            {
                info.ActiveRepoRoot = GetShadowRepoDir(docPath);
                info.TrackedDocRelPath = Path.GetFileName(docPath);
            }

            EnsureRepoIdentity(info.ActiveRepoRoot);

            var br = RunGit(info.ActiveRepoRoot, "symbolic-ref", "--short", "HEAD");
            info.CurrentBranch = br.Ok && !String.IsNullOrEmpty(br.StdOut) ? br.StdOut : "main";

            var rem = RunGit(info.ActiveRepoRoot, "remote", "get-url", "origin");
            info.RemoteUrl = rem.Ok ? rem.StdOut : "";

            var cnt = RunGit(info.ActiveRepoRoot, "rev-list", "--count", "HEAD", "--", info.TrackedDocRelPath);
            int parsedCount;
            info.CommitCount = (cnt.Ok && Int32.TryParse(cnt.StdOut, out parsedCount)) ? parsedCount : 0;

            info.HasUncommittedChanges = CheckDirtyAgainstHead(docPath, info);
            return info;
        }

        private static bool CheckDirtyAgainstHead(string docPath, GitWorkspaceInfo info)
        {
            if (info.CommitCount == 0) return true;
            if (info.Mode == RepoTrackingMode.ProjectRepo)
            {
                var st = RunGit(info.ActiveRepoRoot, "status", "--porcelain", "--", info.TrackedDocRelPath);
                return !String.IsNullOrEmpty(st.StdOut);
            }
            var shadowCopy = Path.Combine(info.ActiveRepoRoot, info.TrackedDocRelPath);
            if (!File.Exists(shadowCopy)) return true;
            var a = new FileInfo(docPath);
            var b = new FileInfo(shadowCopy);
            if (a.Length != b.Length) return true;
            return !FilesByteEqual(docPath, shadowCopy);
        }

        private static bool FilesByteEqual(string pathA, string pathB)
        {
            using (var fa = new FileStream(pathA, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var fb = new FileStream(pathB, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                if (fa.Length != fb.Length) return false;
                var ba = new byte[16384];
                var bb = new byte[16384];
                while (true)
                {
                    int ra = fa.Read(ba, 0, ba.Length);
                    int rb = fb.Read(bb, 0, bb.Length);
                    if (ra != rb) return false;
                    if (ra == 0) return true;
                    for (int i = 0; i < ra; i++)
                        if (ba[i] != bb[i]) return false;
                }
            }
        }

        private static void CopyUnlocked(string src, string dst)
        {
            var dir = Path.GetDirectoryName(dst);
            if (!String.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);
            using (var fsIn = new FileStream(src, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var fsOut = new FileStream(dst, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                fsIn.CopyTo(fsOut);
            }
        }

        private static string MakeRelativePath(string rootDir, string fullFile)
        {
            var root = rootDir.TrimEnd('\\', '/') + "\\";
            if (fullFile.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                return fullFile.Substring(root.Length).Replace('\\', '/');
            return Path.GetFileName(fullFile);
        }

        public static string CommitSnapshot(string docPath, string message)
        {
            var info = ResolveWorkspace(docPath);
            if (info == null) throw new InvalidOperationException("请先保存当前文档再提交 Git 快照。");

            var snap = OpenXmlDiffEngine.InspectFile(docPath);
            if (String.IsNullOrWhiteSpace(message))
            {
                SemanticDiffReport autoDiff = CompareWorkingWithCommit(docPath, "HEAD");
                message = autoDiff.AutoCommitMessage(Path.GetExtension(docPath));
            }

            if (info.Mode == RepoTrackingMode.ShadowRepo)
            {
                var destFile = Path.Combine(info.ActiveRepoRoot, info.TrackedDocRelPath);
                CopyUnlocked(docPath, destFile);
                var twinFile = destFile + ".semantic.md";
                File.WriteAllText(twinFile, snap.ToMarkdownTwin(info.TrackedDocRelPath), Encoding.UTF8);
            }

            // Keep unrelated staged files out of both the change check and the commit.
            var paths = new List<string> { "--", info.TrackedDocRelPath };
            if (info.Mode == RepoTrackingMode.ShadowRepo)
                paths.Add(info.TrackedDocRelPath + ".semantic.md");
            var addRes = RunGit(info.ActiveRepoRoot, new[] { "add" }.Concat(paths).ToArray());
            if (!addRes.Ok) throw new InvalidOperationException("Git add 失败: " + addRes.StdErr);
            var diffCached = RunGit(info.ActiveRepoRoot, new[] { "diff", "--cached", "--name-only" }.Concat(paths).ToArray());
            if (!diffCached.Ok) throw new InvalidOperationException("Git diff 失败: " + diffCached.StdErr);
            if (String.IsNullOrWhiteSpace(diffCached.StdOut))
                return "当前内容与最新提交完全一致，无需重复提交。";

            var commitRes = RunGit(info.ActiveRepoRoot, new[] { "commit", "--only", "-m", message.Trim() }.Concat(paths).ToArray());
            if (!commitRes.Ok)
                throw new InvalidOperationException("Git commit 失败: " + (String.IsNullOrEmpty(commitRes.StdErr) ? commitRes.StdOut : commitRes.StdErr));

            var headRes = RunGit(info.ActiveRepoRoot, "rev-parse", "--short", "HEAD");
            return "已提交版本 [" + (headRes.Ok ? headRes.StdOut : "HEAD") + "]：" + message.Trim();
        }

        public static List<GitCommitEntry> ListCommits(string docPath, int limit)
        {
            return ListCommits(ResolveWorkspace(docPath), limit);
        }

        internal static List<GitCommitEntry> ListCommits(GitWorkspaceInfo info, int limit)
        {
            var list = new List<GitCommitEntry>();
            if (info == null || info.CommitCount == 0) return list;

            var res = RunGit(info.ActiveRepoRoot,
                "log", "--diff-filter=AMT", "-n", limit.ToString(),
                "--date=format:%Y-%m-%d %H:%M",
                "--pretty=format:%H%x09%h%x09%D%x09%an%x09%ad%x09%s",
                "--", info.TrackedDocRelPath);
            if (!res.Ok) throw new InvalidOperationException(res.StdErr);
            if (String.IsNullOrEmpty(res.StdOut)) return list;

            foreach (var line in res.StdOut.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var cols = line.Split('\t');
                if (cols.Length < 6) continue;
                list.Add(new GitCommitEntry
                {
                    Hash = cols[0],
                    ShortHash = cols[1],
                    BranchDecorations = cols[2],
                    Author = cols[3],
                    DateText = cols[4],
                    Subject = cols[5]
                });
            }
            return list;
        }

        public static string ExtractCommitToTempFile(string docPath, string commitRef)
        {
            var info = ResolveWorkspace(docPath);
            return Extract(info, docPath, commitRef);
        }

        private static string Extract(GitWorkspaceInfo info, string path, string revision)
        {
            if (info == null || info.CommitCount == 0)
                throw new InvalidOperationException("此文档还没有可读取的历史版本。");
            if (revision != "HEAD" && !System.Text.RegularExpressions.Regex.IsMatch(revision ?? "", @"\A[0-9a-fA-F]{4,64}\z"))
                throw new ArgumentException("请选择历史列表中的版本编号。");
            var dir = Path.Combine(BaseDataDir, "temp");
            Directory.CreateDirectory(dir);
            var file = Path.Combine(dir, Guid.NewGuid().ToString("N") + Path.GetExtension(path));
            var spec = revision + ":" + info.TrackedDocRelPath.Replace('\\','/');
            try
            {
                using (var proc = Process.Start(GitStart(info.ActiveRepoRoot, "cat-file", "blob", spec)))
                using (var output = new FileStream(file, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var errors = proc.StandardError.ReadToEndAsync();
                    var copy = proc.StandardOutput.BaseStream.CopyToAsync(output);
                    if (!proc.WaitForExit(60000))
                    {
                        try { proc.Kill(); } catch (Exception) { }
                        throw new TimeoutException("读取版本超时。");
                    }
                    copy.GetAwaiter().GetResult();
                    if (proc.ExitCode != 0)
                        throw new InvalidOperationException("无法读取版本 " + revision + "。 " + errors.Result.Trim());
                }
                return file;
            }
            catch { DeleteTemporary(file); throw; }
        }

        private static void DeleteTemporary(string file)
        {
            if (String.IsNullOrEmpty(file)) return;
            try { File.Delete(file); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }

        public static SemanticSnapshot Preview(string path, string revision)
        {
            string tmp = ExtractCommitToTempFile(path, revision);
            try { return OpenXmlDiffEngine.InspectFile(tmp); }
            finally { DeleteTemporary(tmp); }
        }

        public static void ExportVersion(string path, string revision, string destination)
        {
            if (String.Equals(Path.GetFullPath(path), Path.GetFullPath(destination), StringComparison.OrdinalIgnoreCase)
                || !String.Equals(Path.GetExtension(path), Path.GetExtension(destination), StringComparison.OrdinalIgnoreCase))
                throw new IOException("请选择同格式的新文件，不能覆盖当前文档。");
            var tmp = ExtractCommitToTempFile(path, revision);
            try { File.Copy(tmp, destination, false); }
            finally { DeleteTemporary(tmp); }
        }

        public static SemanticDiffReport CompareWorkingWithCommit(string docPath, string commitRef)
        {
            var info = ResolveWorkspace(docPath);
            if (commitRef == "HEAD" && info != null && info.CommitCount == 0)
                return OpenXmlDiffEngine.CompareFiles(null, docPath);
            return CompareHistory(info, docPath, commitRef, null);
        }

        public static SemanticDiffReport CompareTwoCommits(string docPath, string olderRef, string newerRef)
        {
            return CompareHistory(ResolveWorkspace(docPath), docPath, olderRef, newerRef);
        }

        internal static SemanticDiffReport CompareHistory(GitWorkspaceInfo info, string docPath, string olderRef, string newerRef)
        {
            string before = null, after = null;
            try
            {
                before = Extract(info, docPath, olderRef);
                if (newerRef == null) return OpenXmlDiffEngine.CompareFiles(before, docPath);
                after = Extract(info, docPath, newerRef);
                return OpenXmlDiffEngine.CompareFiles(before, after);
            }
            finally { DeleteTemporary(before); DeleteTemporary(after); }
        }

        public static List<string> ListBranches(string docPath)
        {
            var branches = new List<string>();
            var info = ResolveWorkspace(docPath);
            if (info == null) return branches;
            var res = RunGit(info.ActiveRepoRoot, "branch", "--format=%(refname:short)");
            if (res.Ok && !String.IsNullOrEmpty(res.StdOut))
            {
                foreach (var b in res.StdOut.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                    branches.Add(b.Trim());
            }
            if (branches.Count == 0 && !String.IsNullOrEmpty(info.CurrentBranch))
                branches.Add(info.CurrentBranch);
            return branches;
        }

        public static void CreateBranch(string docPath, string branchName, bool switchNow)
        {
            var info = ResolveWorkspace(docPath);
            if (info == null) throw new InvalidOperationException("文档尚未保存。");
            if (info.CommitCount == 0)
                CommitSnapshot(docPath, "初始基线快照");

            var args = switchNow ? new[] { "checkout", "-b", branchName } : new[] { "branch", branchName };
            var res = RunGit(info.ActiveRepoRoot, args);
            if (!res.Ok)
                throw new InvalidOperationException("创建分支失败: " + res.StdErr);
        }

        private const string RestorePrefix = "还原版本 [";

        public static bool CanUndoRestore(IList<GitCommitEntry> entries)
        {
            return entries.Count >= 2 && entries[0].Subject.StartsWith(RestorePrefix, StringComparison.Ordinal)
                && entries[0].Subject.EndsWith("还原前 " + entries[1].Hash, StringComparison.Ordinal);
        }

        private static string UndoRestoreStaging(GitWorkspaceInfo info)
        {
            // Only these paths were clean at entry. Keep unrelated staged work intact.
            var rel = info.TrackedDocRelPath;
            var paths = new List<string> { "restore", "--staged", "--", rel };
            if (info.Mode == RepoTrackingMode.ShadowRepo) {
                paths.Insert(2, "--worktree");
                paths.Add(rel + ".semantic.md");
            }
            var result = RunGit(info.ActiveRepoRoot, paths.ToArray());
            return result.Ok ? "" : " 请检查暂存区。" + result.StdErr;
        }

        // Called after the host has saved and released this document. Never move a branch pointer.
        public static string RestoreClosed(string path, string revision, bool undo)
        {
            path = Path.GetFullPath(path);
            var info = ResolveWorkspace(path);
            if (info == null) throw new FileNotFoundException("未找到文档。", path);
            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
            var entries = ListCommits(info, Int32.MaxValue);
            if (undo && !CanUndoRestore(entries)) throw new InvalidOperationException("最近一次文档提交不是可撤销的还原。");
            if (undo && !String.IsNullOrEmpty(revision) && revision != entries[1].Hash)
                throw new InvalidOperationException("还原记录已变化，请刷新后重试。");
            var target = undo ? entries[1] : entries.SingleOrDefault(e =>
                e.Hash.StartsWith(revision ?? "", StringComparison.OrdinalIgnoreCase) && (revision ?? "").Length >= 4);
            if (target == null) throw new InvalidOperationException("所选版本不在当前文档的历史中。请刷新后重试。");
            var root = info.ActiveRepoRoot;
            var rel = info.TrackedDocRelPath;
            var stage = info.Mode == RepoTrackingMode.ShadowRepo
                ? RunGit(root, "diff", "--cached", "--quiet", "--", rel, rel + ".semantic.md")
                : RunGit(root, "diff", "--cached", "--quiet", "--", rel);
            if (!stage.Ok) throw new InvalidOperationException("该文档已有暂存修改，请先提交或取消暂存后还原。");
            var temp = Extract(info, path, target.Hash);
            string token = Guid.NewGuid().ToString("N");
            string pending = Path.Combine(Path.GetDirectoryName(path), ".officegit-" + token + ".tmp");
            string backup = pending + ".bak";
            try
            {
                // Reject a missing payload (e.g. a Git LFS pointer) before replacing an Office document.
                using (var zip = System.IO.Compression.ZipFile.OpenRead(temp)) {
                    string ext = Path.GetExtension(path).ToLowerInvariant();
                    string prefix = ext.StartsWith(".ppt") ? "ppt/" : ext.StartsWith(".xls") ? "xl/" :
                        ext.StartsWith(".vsd") ? "visio/" : "word/";
                    if (!zip.Entries.Any(e => e.FullName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException("所选版本与当前文档格式不符。");
                }
                if (FilesByteEqual(path, temp)) return "当前文件已与该版本一致。";
                // Work from HEAD, not the shadow working file, which can be left dirty by a failed commit.
                var previous = Extract(info, path, entries[0].Hash);
                bool protect;
                try { protect = !FilesByteEqual(previous, path); }
                finally { DeleteTemporary(previous); }
                if (protect) {
                    try { CommitSnapshot(path, undo ? "撤销还原前自动保护快照" : "还原前自动保护快照"); }
                    catch (Exception ex) {
                        throw new IOException("保护快照未能提交，原稿未替换。" + ex.Message + UndoRestoreStaging(info), ex);
                    }
                }
                var prior = ListCommits(info, 1).Single();
                var verified = Extract(info, path, prior.Hash);
                try
                {
                    if (!FilesByteEqual(path, verified))
                        throw new InvalidOperationException("保护快照与当前文件不一致，已停止还原。");
                }
                finally { DeleteTemporary(verified); }

                File.Copy(temp, pending, false);
                File.Replace(pending, path, backup);
                try
                {
                    // A writer may have changed the file while the protection snapshot was being checked.
                    var saved = Extract(info, path, prior.Hash);
                    try {
                        if (!FilesByteEqual(backup, saved))
                            throw new IOException("写入期间原稿已变化，请重新确认。");
                    }
                    finally { DeleteTemporary(saved); }
                    string message = undo ? "撤销还原 · 恢复至 " + target.ShortHash :
                        RestorePrefix + target.ShortHash + "] · 还原前 " + prior.Hash;
                    var result = CommitSnapshot(path, message);
                    DeleteTemporary(backup);
                    return result;
                }
                catch (Exception ex)
                {
                    try { File.Replace(backup, path, null); }
                    catch (Exception err) {
                        throw new IOException("还原未完成，已保留原文件：" + backup, err);
                    }
                    throw new IOException("已恢复原稿。" + ex.Message + UndoRestoreStaging(info), ex);
                }
            }
            finally { DeleteTemporary(temp); DeleteTemporary(pending); }
        }

        public static void SwitchBranchWhileClosed(string docPath, string targetBranch)
        {
            var info = ResolveWorkspace(docPath);
            if (info == null) throw new InvalidOperationException("文档尚未关联工作区。");

            if (info.Mode == RepoTrackingMode.ProjectRepo)
            {
                var co = RunGit(info.ActiveRepoRoot, "checkout", targetBranch);
                if (!co.Ok)
                    throw new InvalidOperationException("切换项目分支失败（可能存在其他未提交冲突）: " + co.StdErr);
            }
            else
            {
                var co = RunGit(info.ActiveRepoRoot, "checkout", "-f", targetBranch);
                if (!co.Ok)
                    throw new InvalidOperationException("切换文档分支失败: " + co.StdErr);
                var shadowFile = Path.Combine(info.ActiveRepoRoot, info.TrackedDocRelPath);
                if (File.Exists(shadowFile))
                    File.Copy(shadowFile, docPath, true);
            }
        }

        public static void ConfigureRemote(string docPath, string remoteUrl)
        {
            var info = ResolveWorkspace(docPath);
            if (info == null) throw new InvalidOperationException("请先保存文档。");
            var existing = RunGit(info.ActiveRepoRoot, "remote", "get-url", "origin");
            var res = existing.Ok
                ? RunGit(info.ActiveRepoRoot, "remote", "set-url", "origin", remoteUrl.Trim())
                : RunGit(info.ActiveRepoRoot, "remote", "add", "origin", remoteUrl.Trim());
            if (!res.Ok)
                throw new InvalidOperationException("配置远程仓库失败: " + res.StdErr);
        }

        public static string PushToRemote(string docPath)
        {
            var info = ResolveWorkspace(docPath);
            if (info == null) throw new InvalidOperationException("请先保存文档。");
            if (String.IsNullOrEmpty(info.RemoteUrl))
                throw new InvalidOperationException("尚未配置远程 Git 仓库地址（Gitee / GitHub），请先点击「远程配置」。");
            var res = RunGit(info.ActiveRepoRoot, "push", "-u", "origin", info.CurrentBranch);
            if (!res.Ok)
                throw new InvalidOperationException("推送失败: " + res.StdErr);
            return "已成功推送分支 " + info.CurrentBranch + " 到远程仓库。";
        }

        public static void PullFromRemoteWhileClosed(string docPath)
        {
            var info = ResolveWorkspace(docPath);
            if (info == null) throw new InvalidOperationException("请先保存文档。");
            if (String.IsNullOrEmpty(info.RemoteUrl))
                throw new InvalidOperationException("尚未配置远程 Git 仓库地址。");
            var res = RunGit(info.ActiveRepoRoot, "pull", "--rebase", "origin", info.CurrentBranch);
            if (!res.Ok)
                throw new InvalidOperationException("拉取失败: " + res.StdErr);
            if (info.Mode == RepoTrackingMode.ShadowRepo)
            {
                var shadowFile = Path.Combine(info.ActiveRepoRoot, info.TrackedDocRelPath);
                if (File.Exists(shadowFile))
                    File.Copy(shadowFile, docPath, true);
            }
        }
    }
}
