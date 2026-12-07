using System;
using System.Diagnostics;
using System.Net.Http;
using System.Security.Authentication;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Chage {
    internal sealed class ToolboxRelease {
        static readonly Uri Latest = new Uri("https://github.com/demon8288/ExcelTools/releases/latest");
        internal readonly Version Version;
        internal readonly Uri Page;

        ToolboxRelease(Version version, Uri page) { Version = version; Page = page; }

        internal static ToolboxRelease FromRedirect(int status, Uri location) {
            Uri page;
            if ((status != 301 && status != 302 && status != 303 && status != 307 && status != 308)
                || location == null || !Uri.TryCreate(Latest, location, out page)
                || page.Scheme != Latest.Scheme || page.Host != Latest.Host || !page.IsDefaultPort
                || page.UserInfo.Length != 0 || page.Query.Length != 0 || page.Fragment.Length != 0)
                throw new FormatException("无法识别正式版发布页。");

            var tag = Regex.Match(page.AbsolutePath, @"^/demon8288/ExcelTools/releases/tag/v?([0-9]+\.[0-9]+\.[0-9]+)$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            Version version;
            if (!tag.Success || !System.Version.TryParse(tag.Groups[1].Value, out version))
                throw new FormatException("无法读取正式版版本号。");
            return new ToolboxRelease(version, page);
        }

        internal static async Task<ToolboxRelease> Fetch() {
            using (var handler = new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false, SslProtocols = SslProtocols.Tls12 })
            using (var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(10) })
            using (var request = new HttpRequestMessage(HttpMethod.Head, Latest)) {
                request.Headers.UserAgent.ParseAdd("ChageExcelToolbox/" + ToolboxVersion.Number);
                request.Headers.CacheControl = new System.Net.Http.Headers.CacheControlHeaderValue { NoCache = true };
                using (var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead).ConfigureAwait(false))
                    return FromRedirect((int)response.StatusCode, response.Headers.Location);
            }
        }
    }

    // The timer belongs to Excel's UI thread. Only the release lookup runs off that thread.
    internal sealed class UpdateChecks : IDisposable {
        readonly Func<bool> ready;
        readonly Func<Task<ToolboxRelease>> fetch;
        readonly Action<bool, ToolboxRelease> report;
        readonly Action refresh;
        readonly Timer timer = new Timer();
        Task<ToolboxRelease> pending;
        bool disposed;
        internal bool Manual { get; private set; }
        internal bool IsChecking { get { return pending != null; } }

        internal UpdateChecks(Func<bool> ready, Func<Task<ToolboxRelease>> fetch, Action<bool, ToolboxRelease> report, Action refresh) {
            this.ready = ready;
            this.fetch = fetch;
            this.report = report;
            this.refresh = refresh;
            timer.Interval = 1500;
            timer.Tick += delegate { Tick(); };
            timer.Start();
        }

        internal void CheckNow() {
            if (disposed || Manual) return;
            Manual = true;
            refresh();
            timer.Start();
            Tick();
        }

        internal void Tick() {
            if (disposed || !timer.Enabled || !ready()) return;
            if (pending == null) {
                pending = Lookup();
                return;
            }
            if (!pending.IsCompleted) return;
            timer.Stop();
            var release = pending.Result;
            bool manual = Manual;
            pending = null;
            Manual = false;
            if (manual) refresh();
            if (manual || (release != null && release.Version > new Version(ToolboxVersion.Number)))
                report(manual, release);
        }

        async Task<ToolboxRelease> Lookup() {
            try { return await Task.Run(fetch).ConfigureAwait(false); }
            catch (Exception) { return null; } // Offline, timed out, or no recognisable stable release.
        }

        internal static void Show(IWin32Window owner, ToolboxRelease release) {
            const string title = "查哥工具箱 · 检查更新";
            const string current = "当前版本 v" + ToolboxVersion.Number;
            if (release == null) {
                MessageBox.Show(owner, current + "。\n暂时无法获取最新版本，请检查网络连接后重试。", title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (release.Version <= new Version(ToolboxVersion.Number)) {
                MessageBox.Show(owner, current + "。\n最新正式版 v" + release.Version + "，当前无需更新。", title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string message = current + "，发现新版 v" + release.Version + "。\n\n是否打开新版下载页？\n"
                + "在发布页的 Assets（附件）中下载安装程序，保存工作并关闭 Excel 后运行。";
            if (MessageBox.Show(owner, message, title, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) == DialogResult.Yes) {
                try { Process.Start(new ProcessStartInfo(release.Page.AbsoluteUri) { UseShellExecute = true }); }
                catch (Exception) {
                    MessageBox.Show(owner, "未能打开默认浏览器。请在浏览器中访问：\n" + release.Page.AbsoluteUri, title);
                }
            }
        }

        public void Dispose() {
            disposed = true;
            timer.Dispose();
        }
    }
}
