using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Threading;

namespace Chage {
    // Separate process so closing Excel during a download does not interrupt the update.
    internal static class UpdateWorker {
        const string Repository = "https://github.com/demon8288/ExcelTools";
        const int MaxPackageBytes = 128 * 1024 * 1024;

        [DataContract]
        internal sealed class Asset {
            [DataMember(IsRequired = true)] public string name;
            [DataMember(IsRequired = true)] public string state;
            [DataMember(IsRequired = true)] public string browser_download_url;
            [DataMember(IsRequired = true)] public string digest;
            [DataMember(IsRequired = true)] public long size;
        }
        [DataContract]
        sealed class Release {
            [DataMember(IsRequired = true)] public string tag_name;
            [DataMember(IsRequired = true)] public bool draft;
            [DataMember(IsRequired = true)] public bool prerelease;
            [DataMember(IsRequired = true)] public Asset[] assets;
        }

        internal static Asset SelectAsset(byte[] json, Version version) {
            Release release;
            using (var stream = new MemoryStream(json))
                release = (Release)new DataContractJsonSerializer(typeof(Release)).ReadObject(stream);
            string tag = "v" + version;
            string name = "ExcelTools-" + tag + ".exe";
            if (release == null || release.draft || release.prerelease || release.tag_name != tag || release.assets == null)
                throw new InvalidDataException("正式版发布信息与所选版本不一致。");
            var asset = release.assets.SingleOrDefault(a => a != null && a.name == name);
            if (asset == null || asset.state != "uploaded" || asset.size <= 0 || asset.size > MaxPackageBytes ||
                asset.browser_download_url != Repository + "/releases/download/" + tag + "/" + name ||
                !Regex.IsMatch(asset.digest ?? "", @"\Asha256:[a-fA-F0-9]{64}\z"))
                throw new InvalidDataException("正式版附件或 SHA-256 校验信息不完整。");
            return asset;
        }

        internal static bool AllowedDownload(Uri url) {
            return url.IsAbsoluteUri && url.Scheme == Uri.UriSchemeHttps && url.IsDefaultPort &&
                url.UserInfo.Length == 0 && (url.Host == "github.com" || url.Host == "release-assets.githubusercontent.com" ||
                url.Host == "objects.githubusercontent.com");
        }

        // The public release page exposes GitHub's own digest even when its anonymous API quota is exhausted.
        internal static Asset SelectPageAsset(string html, Version version) {
            string name = "ExcelTools-v" + version + ".exe";
            string path = "/demon8288/ExcelTools/releases/download/v" + version + "/" + name;
            if (html.Length > 2 * 1024 * 1024) throw new InvalidDataException("附件列表过大。");
            foreach (Match row in Regex.Matches(html, @"<li\b[^>]*>(.*?)</li>", RegexOptions.Singleline)) {
                if (!Regex.IsMatch(row.Value, "<a\\b[^>]*\\shref=\"" + Regex.Escape(path) + "\"")) continue;
                foreach (Match control in Regex.Matches(row.Value, @"<clipboard-copy\b[^>]*>")) {
                    if (!control.Value.Contains("aria-label=\"Copy to clipboard digest for " + name + "\"")) continue;
                    var hash = Regex.Match(control.Value, "\\svalue=\"(sha256:[a-fA-F0-9]{64})\"");
                    if (hash.Success) return new Asset {name = name, size = -1, digest = hash.Groups[1].Value,
                        browser_download_url = "https://github.com" + path};
                }
            }
            throw new InvalidDataException("发布页未提供该安装包的 SHA-256，已停止更新。");
        }

        static Asset GetAsset(HttpClient client, Version version) {
            string tag = "v" + version;
            string api = "https://api.github.com/repos/demon8288/ExcelTools/releases/tags/" + tag;
            using (var metadata = client.GetAsync(api).GetAwaiter().GetResult()) {
                if ((int)metadata.StatusCode != 403 && (int)metadata.StatusCode != 429) {
                    metadata.EnsureSuccessStatusCode();
                    return SelectAsset(metadata.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult(), version);
                }
            }
            using (var head = new HttpRequestMessage(HttpMethod.Head, Repository + "/releases/latest"))
            using (var latest = client.SendAsync(head).GetAwaiter().GetResult()) {
                Uri page = latest.Headers.Location;
                if ((int)latest.StatusCode / 100 != 3 || page == null ||
                    new Uri(new Uri(Repository), page).AbsoluteUri != Repository + "/releases/tag/" + tag)
                    throw new InvalidDataException("最新正式版已变化，请重新检查更新。");
            }
            string html = client.GetStringAsync(Repository + "/releases/expanded_assets/" + tag).GetAwaiter().GetResult();
            return SelectPageAsset(html, version);
        }

        internal static byte[] Download(HttpClient client, Asset asset) {
            var url = new Uri(asset.browser_download_url);
            for (int redirects = 0; redirects <= 5 && AllowedDownload(url); redirects++) {
                using (var response = client.GetAsync(url).GetAwaiter().GetResult()) {
                    int status = (int)response.StatusCode;
                    if (status == 301 || status == 302 || status == 303 || status == 307 || status == 308) {
                        if (response.Headers.Location == null) break;
                        url = new Uri(url, response.Headers.Location);
                        continue;
                    }
                    response.EnsureSuccessStatusCode();
                    return response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                }
            }
            throw new InvalidDataException("安装包下载地址无效。");
        }

        internal static void VerifyPackage(Stream stream, Asset asset) {
            using (var sha = SHA256.Create()) {
                if (stream.Length == 0 || stream.Length > MaxPackageBytes ||
                    (asset.size >= 0 && stream.Length != asset.size) || !string.Equals(asset.digest,
                    "sha256:" + BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", ""), StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("安装包校验失败，请稍后重试。");
            }
        }

        internal static byte[] FetchInstaller(Version version, out Asset asset) {
            var handler = new HttpClientHandler {AllowAutoRedirect = false, UseCookies = false, SslProtocols = SslProtocols.Tls12};
            using (var client = new HttpClient(handler) {Timeout = TimeSpan.FromMinutes(2), MaxResponseContentBufferSize = MaxPackageBytes}) {
                client.DefaultRequestHeaders.UserAgent.ParseAdd("ChageExcelToolbox/" + ToolboxVersion.Number);
                client.DefaultRequestHeaders.AcceptLanguage.ParseAdd("en");
                asset = GetAsset(client, version);
                byte[] bytes = Download(client, asset);
                using (var stream = new MemoryStream(bytes)) VerifyPackage(stream, asset);
                return bytes;
            }
        }

        static void Prepare(Version version) {
            Asset asset;
            byte[] bytes = FetchInstaller(version, out asset);
            string directory = Path.Combine(Path.GetTempPath(), "ChageExcelUpdates", asset.digest.Substring(7));
            Directory.CreateDirectory(directory);
            string path = Path.Combine(directory, asset.name);
            File.WriteAllBytes(path, bytes);
            // Keep a read lock from the final hash check through process creation.
            using (var locked = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                VerifyPackage(locked, asset);
                Version fileVersion;
                if (!Version.TryParse(FileVersionInfo.GetVersionInfo(path).FileVersion, out fileVersion) ||
                    fileVersion.ToString() != version + ".0")
                    throw new InvalidDataException("安装包内部版本与正式版标签不一致。");
                using (var current = Process.GetCurrentProcess())
                using (var process = Process.Start(new ProcessStartInfo(path, "--after-excel-exit " + current.Id) {
                    UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = directory
                })) {
                    // The new installer takes the queue lock before waiting for this worker to exit.
                    var watch = Stopwatch.StartNew();
                    while (!UpdateState.Active(UpdateState.InstallLock) && !process.WaitForExit(100) &&
                           watch.Elapsed < TimeSpan.FromSeconds(20)) { }
                    if (process.HasExited && process.ExitCode != 0)
                        throw new InvalidOperationException("更新安装程序未能启动。");
                }
            }
        }

        static int Main(string[] args) {
            try {
                Version version;
                if (args.Length != 1 || !Version.TryParse(args[0], out version) || version.Build < 0 ||
                    version.Revision >= 0 || version <= new Version(ToolboxVersion.Number)) return 2;
                bool first;
                using (var gate = new Mutex(false, UpdateState.DownloadLock, out first)) {
                    if (!first || UpdateState.Active(UpdateState.InstallLock)) return 0;
                    UpdateState.LastError = "";
                    Prepare(version);
                }
                return 0;
            } catch (Exception error) {
                UpdateState.LastError = error.GetBaseException().Message;
                return 1;
            }
        }
    }
}
