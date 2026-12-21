using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace NoteRAG.App
{
    public class GitHubReleaseInfo
    {
        public string Repo = "";
        public string CurrentVersion = "";
        public string LatestVersion = "";
        public bool Available;
        public string ReleaseUrl = "";
        public string AssetName = "";
        public string DownloadUrl = "";
        public string FullAssetName = "";
        public string FullDownloadUrl = "";
        public string LiteAssetName = "";
        public string LiteDownloadUrl = "";
        public bool IsLitePackage;
        public string Sha256AssetUrl = "";
        public string Notes = "";
        public string CheckedAt = "";
        public string Error = "";
    }

    /// <summary>
    /// 在线更新服务（对齐 ChatXterm 模式）：
    /// 私有源码仓库与公开 Release 分发仓库分离，客户端仅访问公开 Release API，
    /// 下载安装包至用户数据目录，支持轻量增量包自动优选、SHA-256 校验与断点重试。
    /// </summary>
    public static class UpdateService
    {
        public const string DefaultReleaseRepo = "kalen2482/NoteRAG-Releases";
        public const string FallbackVersion = "1.0.8";

        private static readonly string[] TrustedDownloadPrefixes = new string[]
        {
            "https://github.com/",
            "https://objects.githubusercontent.com/",
            "https://release-assets.githubusercontent.com/"
        };

        private static void EnsureTls12()
        {
            try
            {
                ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072;
            }
            catch { }
        }

        public static bool IsTrustedDownloadUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return false;
            string trimmed = url.Trim();
            for (int i = 0; i < TrustedDownloadPrefixes.Length; i++)
            {
                if (trimmed.StartsWith(TrustedDownloadPrefixes[i], StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        public static int CompareVersion(string a, string b)
        {
            int[] pa = ParseVersionParts(a);
            int[] pb = ParseVersionParts(b);
            int max = Math.Max(pa.Length, pb.Length);
            for (int i = 0; i < max; i++)
            {
                int va = i < pa.Length ? pa[i] : 0;
                int vb = i < pb.Length ? pb[i] : 0;
                if (va > vb) return 1;
                if (va < vb) return -1;
            }
            return 0;
        }

        private static int[] ParseVersionParts(string version)
        {
            if (string.IsNullOrWhiteSpace(version)) return new int[] { 0 };
            string v = version.Trim();
            if (v.StartsWith("v", StringComparison.OrdinalIgnoreCase))
                v = v.Substring(1).Trim();
            int dash = v.IndexOf('-');
            if (dash >= 0) v = v.Substring(0, dash);
            int plus = v.IndexOf('+');
            if (plus >= 0) v = v.Substring(0, plus);
            string[] segs = v.Split('.');
            List<int> nums = new List<int>();
            for (int i = 0; i < segs.Length; i++)
            {
                int val;
                if (int.TryParse(segs[i].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out val) && val >= 0)
                    nums.Add(val);
                else
                    nums.Add(0);
            }
            return nums.Count == 0 ? new int[] { 0 } : nums.ToArray();
        }

        public static GitHubReleaseInfo ParseLatestReleaseJson(string repo, string currentVersion, string json)
        {
            return ParseLatestReleaseJson(repo, currentVersion, json, false);
        }

        public static GitHubReleaseInfo ParseLatestReleaseJson(string repo, string currentVersion, string json, bool preferLiteUpdate)
        {
            if (string.IsNullOrWhiteSpace(json))
                throw new InvalidDataException("更新服务返回空响应");

            JavaScriptSerializer ser = new JavaScriptSerializer();
            Dictionary<string, object> root = ser.Deserialize<Dictionary<string, object>>(json);
            if (root == null)
                throw new InvalidDataException("无法解析 GitHub Release JSON");

            string tagName = ReadStr(root, "tag_name").Trim();
            string latest = tagName.StartsWith("v", StringComparison.OrdinalIgnoreCase)
                ? tagName.Substring(1).Trim() : tagName;
            if (string.IsNullOrEmpty(latest))
                throw new InvalidDataException("GitHub Release 缺少 tag_name 版本号");

            string htmlUrl = ReadStr(root, "html_url").Trim();
            string notes = ReadStr(root, "body").Trim();
            if (notes.Length > 2400) notes = notes.Substring(0, 2400) + "…";

            string fullName = "";
            string fullUrl = "";
            string liteName = "";
            string liteUrl = "";
            string fallbackExeName = "";
            string fallbackExeUrl = "";
            string shaUrl = "";

            if (root.ContainsKey("assets") && root["assets"] is ArrayList)
            {
                ArrayList assets = (ArrayList)root["assets"];
                for (int i = 0; i < assets.Count; i++)
                {
                    Dictionary<string, object> a = assets[i] as Dictionary<string, object>;
                    if (a == null) continue;
                    string name = ReadStr(a, "name").Trim();
                    string url = ReadStr(a, "browser_download_url").Trim();
                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(url)) continue;

                    string lower = name.ToLowerInvariant();
                    if (lower == "sha256sums.txt" && string.IsNullOrEmpty(shaUrl))
                    {
                        shaUrl = url;
                    }
                    else if (lower.EndsWith(".exe"))
                    {
                        if (lower.StartsWith("noterag-update") && string.IsNullOrEmpty(liteUrl))
                        {
                            liteName = name;
                            liteUrl = url;
                        }
                        else if (lower.StartsWith("noterag-setup") && string.IsNullOrEmpty(fullUrl))
                        {
                            fullName = name;
                            fullUrl = url;
                        }
                        else if (string.IsNullOrEmpty(fallbackExeUrl))
                        {
                            fallbackExeName = name;
                            fallbackExeUrl = url;
                        }
                    }
                }
            }

            if (string.IsNullOrEmpty(fullUrl) && !string.IsNullOrEmpty(fallbackExeUrl))
            {
                fullName = fallbackExeName;
                fullUrl = fallbackExeUrl;
            }

            bool useLite = preferLiteUpdate && !string.IsNullOrEmpty(liteUrl);
            string chosenName = useLite ? liteName : fullName;
            string chosenUrl = useLite ? liteUrl : fullUrl;
            if (string.IsNullOrEmpty(chosenUrl) && !string.IsNullOrEmpty(liteUrl))
            {
                chosenName = liteName;
                chosenUrl = liteUrl;
                useLite = true;
            }

            string cur = string.IsNullOrWhiteSpace(currentVersion) ? FallbackVersion : currentVersion.Trim();
            GitHubReleaseInfo info = new GitHubReleaseInfo();
            info.Repo = string.IsNullOrWhiteSpace(repo) ? DefaultReleaseRepo : repo.Trim();
            info.CurrentVersion = cur;
            info.LatestVersion = latest;
            info.Available = CompareVersion(latest, cur) > 0;
            info.ReleaseUrl = htmlUrl;
            info.FullAssetName = fullName;
            info.FullDownloadUrl = fullUrl;
            info.LiteAssetName = liteName;
            info.LiteDownloadUrl = liteUrl;
            info.IsLitePackage = useLite;
            info.AssetName = chosenName;
            info.DownloadUrl = chosenUrl;
            info.Sha256AssetUrl = shaUrl;
            info.Notes = notes;
            info.CheckedAt = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
            return info;
        }

        public static bool CanUseLiteUpdate(AppSettings settings)
        {
            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory ?? "";
                string engExe = settings != null ? (settings.EngineExePath ?? "") : "";
                if (string.IsNullOrEmpty(engExe) || !File.Exists(engExe))
                {
                    AppSettings probe = new AppSettings();
                    if (PathResolver.TryFixEnginePath(probe)) engExe = probe.EngineExePath;
                }
                if (string.IsNullOrEmpty(engExe) || !File.Exists(engExe)) return false;

                string engDir = Path.GetDirectoryName(engExe);
                if (string.IsNullOrEmpty(EngineManager.ResolveJiebaDictDir(engDir))) return false;

                bool hasBge = LocalEmbeddingSetup.IsBundledBgeAvailable() ||
                    (!string.IsNullOrEmpty(baseDir) && File.Exists(Path.Combine(baseDir, "bge-base-zh-v1.5-q8_0.gguf")));
                if (!hasBge) return false;

                bool hasLlama = !string.IsNullOrEmpty(baseDir) && File.Exists(Path.Combine(baseDir, "llama-b10938-bin-win-cpu-x64.zip"));
                if (!hasLlama)
                {
                    string localApp = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");
                    if (Directory.Exists(localApp))
                    {
                        string[] hits = Directory.GetFiles(localApp, "llama-server.exe", SearchOption.AllDirectories);
                        hasLlama = hits.Length > 0;
                    }
                }
                return hasLlama;
            }
            catch { return false; }
        }

        public static GitHubReleaseInfo CheckLatestRelease(string currentVersion, string repo)
        {
            return CheckLatestRelease(currentVersion, repo, false);
        }

        public static GitHubReleaseInfo CheckLatestRelease(string currentVersion, string repo, bool preferLiteUpdate)
        {
            string targetRepo = string.IsNullOrWhiteSpace(repo) ? DefaultReleaseRepo : repo.Trim();
            int slash = targetRepo.IndexOf('/');
            if (slash <= 0 || slash == targetRepo.Length - 1 || targetRepo.IndexOf('/', slash + 1) >= 0)
                throw new ArgumentException("GitHub 仓库格式无效，应为 owner/repo");

            EnsureTls12();
            string cur = string.IsNullOrWhiteSpace(currentVersion) ? FallbackVersion : currentVersion.Trim();
            string apiUrl = "https://api.github.com/repos/" + targetRepo + "/releases/latest";

            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(apiUrl);
            req.Method = "GET";
            req.Accept = "application/vnd.github+json";
            req.UserAgent = "NoteRAG/" + cur;
            req.Timeout = 20000;
            req.ReadWriteTimeout = 20000;

            try
            {
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    string json = sr.ReadToEnd();
                    return ParseLatestReleaseJson(targetRepo, cur, json, preferLiteUpdate);
                }
            }
            catch (WebException wex)
            {
                HttpWebResponse r = wex.Response as HttpWebResponse;
                if (r != null)
                {
                    int code = (int)r.StatusCode;
                    if (code == 404)
                        throw new InvalidOperationException("暂未发现已发布的版本信息");
                    throw new InvalidOperationException("更新服务返回异常（HTTP " + code + "）");
                }
                throw new InvalidOperationException("检查更新失败，请检查网络连接：" + wex.Message, wex);
            }
        }

        public static bool VerifySha256FromSumsText(string sumsText, string assetName, string actualSha256Hex)
        {
            if (string.IsNullOrWhiteSpace(sumsText) || string.IsNullOrWhiteSpace(assetName) || string.IsNullOrWhiteSpace(actualSha256Hex))
                return false;
            string expected = "";
            string targetBase = Path.GetFileName(assetName.Trim());
            string[] lines = sumsText.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i].Trim();
                if (string.IsNullOrEmpty(line)) continue;
                int ws = -1;
                for (int c = 0; c < line.Length; c++)
                {
                    if (char.IsWhiteSpace(line[c])) { ws = c; break; }
                }
                if (ws <= 0) continue;
                string hashPart = line.Substring(0, ws).Trim();
                string filePart = line.Substring(ws).Trim();
                if (filePart.StartsWith("*")) filePart = filePart.Substring(1).Trim();
                string fileBase = Path.GetFileName(filePart);
                if (string.Equals(fileBase, targetBase, StringComparison.OrdinalIgnoreCase))
                {
                    expected = hashPart;
                    break;
                }
            }
            if (string.IsNullOrEmpty(expected)) return false;
            return string.Equals(expected, actualSha256Hex.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        public static string ComputeFileSha256Hex(string filePath)
        {
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (SHA256 sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(fs);
                StringBuilder sb = new StringBuilder(hash.Length * 2);
                for (int i = 0; i < hash.Length; i++)
                    sb.Append(hash[i].ToString("x2", CultureInfo.InvariantCulture));
                return sb.ToString();
            }
        }

        public static string DownloadInstaller(
            string downloadUrl,
            string assetName,
            string sha256AssetUrl,
            Action<int, string> onProgress,
            CancellationToken cancel)
        {
            string url = (downloadUrl ?? "").Trim();
            if (!IsTrustedDownloadUrl(url))
                throw new InvalidOperationException("安装包下载地址不受信任，已拒绝下载");
            if (string.IsNullOrWhiteSpace(sha256AssetUrl))
                throw new InvalidOperationException("该版本缺少 SHA256SUMS.txt 校验文件，已拒绝自动安装，请前往 Release 页面核对后再手动下载");
            if (!IsTrustedDownloadUrl(sha256AssetUrl))
                throw new InvalidOperationException("校验文件地址不受信任，已拒绝更新");

            EnsureTls12();
            string safeBase = Path.GetFileName((assetName ?? "").Trim());
            if (string.IsNullOrEmpty(safeBase) || safeBase == "." || safeBase.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                safeBase = "NoteRAG-Update.exe";

            string dir = Path.Combine(
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"),
                "updates");
            Directory.CreateDirectory(dir);
            string dest = Path.Combine(dir, safeBase);
            string tmp = dest + ".part";

            Exception lastErr = null;
            for (int attempt = 0; attempt < 3; attempt++)
            {
                cancel.ThrowIfCancellationRequested();
                if (attempt > 0) Thread.Sleep(attempt * 1000);
                try
                {
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                    req.Method = "GET";
                    req.Accept = "application/octet-stream";
                    req.UserAgent = "NoteRAG/" + FallbackVersion;
                    req.Timeout = 30000;
                    req.ReadWriteTimeout = 60000;

                    using (CancellationTokenRegistration reg = cancel.Register(delegate { try { req.Abort(); } catch { } }))
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    {
                        if (resp.ResponseUri != null &&
                            !string.Equals(resp.ResponseUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("更新下载跳转到非 HTTPS 地址，已拒绝");

                        long total = resp.ContentLength;
                        long written = 0;
                        int lastPct = -1;
                        if (onProgress != null) onProgress(0, "正在连接下载服务器…");

                        using (Stream netStream = resp.GetResponseStream())
                        using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                        {
                            byte[] buf = new byte[65536];
                            int read;
                            while ((read = netStream.Read(buf, 0, buf.Length)) > 0)
                            {
                                cancel.ThrowIfCancellationRequested();
                                fs.Write(buf, 0, read);
                                written += read;
                                if (total > 0)
                                {
                                    int pct = (int)Math.Max(1, Math.Min(99, (written * 100L) / total));
                                    if (pct != lastPct && (pct == 1 || pct - lastPct >= 2))
                                    {
                                        lastPct = pct;
                                        if (onProgress != null)
                                        {
                                            double mb = written / (1024.0 * 1024.0);
                                            double totMb = total / (1024.0 * 1024.0);
                                            onProgress(pct, string.Format(CultureInfo.InvariantCulture,
                                                "正在下载安装包：{0:F1} / {1:F1} MB ({2}%)", mb, totMb, pct));
                                        }
                                    }
                                }
                            }
                            fs.Flush(true);
                        }
                    }

                    if (string.IsNullOrWhiteSpace(sha256AssetUrl))
                        throw new InvalidOperationException("该版本缺少 SHA256SUMS.txt 校验文件，已拒绝自动安装");
                    if (!IsTrustedDownloadUrl(sha256AssetUrl))
                        throw new InvalidOperationException("校验文件地址不受信任，已拒绝更新");
                    if (onProgress != null) onProgress(99, "正在校验安装包 SHA-256…");
                    string sumsText = DownloadText(sha256AssetUrl);
                    string actualHash = ComputeFileSha256Hex(tmp);
                    if (!VerifySha256FromSumsText(sumsText, safeBase, actualHash))
                    {
                        try { File.Delete(tmp); } catch { }
                        throw new InvalidOperationException("安装包 SHA-256 校验不匹配，已终止安装");
                    }

                    if (File.Exists(dest))
                    {
                        try { File.Delete(dest); } catch { }
                    }
                    File.Move(tmp, dest);
                    if (onProgress != null) onProgress(100, "下载完成，正在启动安装程序…");
                    return dest;
                }
                catch (OperationCanceledException)
                {
                    try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                    throw;
                }
                catch (WebException wex)
                {
                    try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                    HttpWebResponse r = wex.Response as HttpWebResponse;
                    if (r != null)
                    {
                        int code = (int)r.StatusCode;
                        lastErr = new InvalidOperationException("下载安装包失败（HTTP " + code + "）", wex);
                        if (code >= 400 && code < 500 && code != 429) break;
                    }
                    else
                    {
                        lastErr = wex;
                    }
                }
                catch (Exception ex)
                {
                    try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                    lastErr = ex;
                    if (ex is InvalidOperationException) break;
                }
            }

            if (lastErr is InvalidOperationException) throw lastErr;
            throw new InvalidOperationException("下载安装包失败：" + (lastErr == null ? "网络连接中断" : lastErr.Message), lastErr);
        }

        private static string DownloadText(string url)
        {
            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url.Trim());
            req.Method = "GET";
            req.UserAgent = "NoteRAG/" + FallbackVersion;
            req.Timeout = 15000;
            using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
            using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
            {
                return sr.ReadToEnd();
            }
        }

        public static void LaunchInstallerDetached(string installerPath)
        {
            if (string.IsNullOrWhiteSpace(installerPath) || !File.Exists(installerPath))
                throw new FileNotFoundException("找不到已下载的安装包");
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = installerPath;
            psi.UseShellExecute = true;
            Process.Start(psi);
        }

        public static void OpenExternalUrl(string url)
        {
            string trimmed = (url ?? "").Trim();
            if (!trimmed.StartsWith("https://", StringComparison.OrdinalIgnoreCase) &&
                !trimmed.StartsWith("http://", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("仅支持 http/https 链接");
            Process.Start(new ProcessStartInfo { FileName = trimmed, UseShellExecute = true });
        }

        private static string ReadStr(Dictionary<string, object> d, string key)
        {
            if (d == null || !d.ContainsKey(key) || d[key] == null) return "";
            return Convert.ToString(d[key]) ?? "";
        }

        public static string ExtractChangelogMarkdown(string releaseBody)
        {
            if (string.IsNullOrWhiteSpace(releaseBody)) return "";
            string normalized = releaseBody.Replace("\r\n", "\n").Replace("\r", "\n").Trim();
            if (string.IsNullOrEmpty(normalized)) return "";

            string[] rawLines = normalized.Split('\n');
            List<string> kept = new List<string>();
            int skipHeadingLevel = 0;
            bool strippedAnySection = false;

            for (int i = 0; i < rawLines.Length; i++)
            {
                string line = rawLines[i];
                int hLevel;
                string hTitle;
                bool isHeading = TryParseAtxHeading(line, out hLevel, out hTitle);

                if (skipHeadingLevel > 0)
                {
                    if (isHeading && hLevel <= skipHeadingLevel)
                    {
                        skipHeadingLevel = 0;
                    }
                    else
                    {
                        continue;
                    }
                }

                if (isHeading)
                {
                    if (hTitle.IndexOf("下载说明", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        hTitle.IndexOf("安装包说明", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        skipHeadingLevel = hLevel;
                        strippedAnySection = true;
                        continue;
                    }
                    if (kept.Count == 0 && hLevel <= 2 &&
                        hTitle.IndexOf("NoteRAG", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        strippedAnySection = true;
                        continue;
                    }
                }

                if (string.IsNullOrWhiteSpace(line))
                {
                    if (kept.Count == 0 || string.IsNullOrWhiteSpace(kept[kept.Count - 1])) continue;
                    kept.Add("");
                    continue;
                }

                if (IsHorizontalRuleLine(line) &&
                    (kept.Count == 0 || IsHorizontalRuleLine(kept[kept.Count - 1])))
                {
                    continue;
                }

                kept.Add(line.TrimEnd());
            }

            while (kept.Count > 0 && (string.IsNullOrWhiteSpace(kept[kept.Count - 1]) || IsHorizontalRuleLine(kept[kept.Count - 1])))
            {
                kept.RemoveAt(kept.Count - 1);
            }
            while (kept.Count > 0 && (string.IsNullOrWhiteSpace(kept[0]) || IsHorizontalRuleLine(kept[0])))
            {
                kept.RemoveAt(0);
            }

            string result = kept.Count > 0 ? string.Join("\n", kept.ToArray()).Trim() : (strippedAnySection ? "" : normalized);
            if (result.Length > 2000)
            {
                int cut = result.LastIndexOf('\n', 2000);
                if (cut < 200) cut = 2000;
                result = result.Substring(0, cut).TrimEnd() + "\n…";
            }
            return result;
        }

        private static bool TryParseAtxHeading(string line, out int level, out string title)
        {
            level = 0;
            title = "";
            if (string.IsNullOrEmpty(line)) return false;
            string t = line.TrimStart();
            int count = 0;
            while (count < t.Length && count < 7 && t[count] == '#') count++;
            if (count == 0 || count > 6 || count >= t.Length || !char.IsWhiteSpace(t[count])) return false;
            level = count;
            title = t.Substring(count).Trim();
            return true;
        }

        private static bool IsHorizontalRuleLine(string line)
        {
            if (string.IsNullOrWhiteSpace(line)) return false;
            string t = line.Trim();
            if (t.Length < 3) return false;
            char ch = t[0];
            if (ch != '-' && ch != '*') return false;
            for (int i = 1; i < t.Length; i++)
            {
                if (t[i] != ch) return false;
            }
            return true;
        }
    }
}
