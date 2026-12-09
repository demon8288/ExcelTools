using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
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

        internal static bool ShouldDownload(bool manual, ToolboxRelease release, bool busy, ref bool automatic,
                string lastError, Func<UpdateDialog, DialogResult> show) {
            bool newer = release != null && release.Version > new Version(ToolboxVersion.Number);
            if (!manual && (busy || !newer)) return false;
            if (!manual && automatic) return true;
            using (var dialog = new UpdateDialog(release, busy, automatic, lastError)) {
                var result = show(dialog);
                if (result == DialogResult.Cancel) return false;
                // “稍后提醒”不会开启自动更新，但可以用它关闭已有的自动更新。
                if (result == DialogResult.OK || !dialog.Automatic) automatic = dialog.Automatic;
                return result == DialogResult.OK && newer && !busy;
            }
        }

        internal static void Show(IWin32Window owner, bool manual, ToolboxRelease release) {
            const string title = "查哥工具箱 · 检查更新";
            try {
                bool busy = UpdateState.Active(UpdateState.DownloadLock) || UpdateState.Active(UpdateState.InstallLock);
                bool saved = UpdateState.Automatic, automatic = saved;
                bool download = ShouldDownload(manual, release, busy, ref automatic, UpdateState.LastError,
                    dialog => dialog.ShowDialog(owner));
                if (automatic != saved) UpdateState.Automatic = automatic;
                if (!download) return;
                var worker = Path.Combine(Path.GetDirectoryName(typeof(UpdateChecks).Assembly.Location), "ChageUpdate.exe");
                using (Process.Start(new ProcessStartInfo(worker, release.Version.ToString()) {
                    UseShellExecute = false, CreateNoWindow = true
                })) { }
            } catch (Exception error) {
                MessageBox.Show(owner, "更新任务未能启动。\n" + error.Message, title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        public void Dispose() {
            disposed = true;
            timer.Dispose();
        }
    }

    internal sealed class UpdateDialog : Form {
        readonly CheckBox automatic = new CheckBox {Text = "以后自动更新", AutoSize = true};
        internal bool Automatic { get { return automatic.Checked; } set { automatic.Checked = value; } }

        internal UpdateDialog(ToolboxRelease release, bool busy, bool enabled, string lastError) {
            Text = "查哥工具箱 · 检查更新";
            Font = new Font("Microsoft YaHei UI", 10);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = MaximizeBox = ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            var panel = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1 };
            Controls.Add(panel);
            bool offer = !busy && release != null && release.Version > new Version(ToolboxVersion.Number);
            string message = "当前版本 v" + ToolboxVersion.Number + "。";
            if (busy) message += "已有更新任务。安装会等到所有 Excel 窗口正常关闭后进行。";
            else if (release == null) message += "暂时无法获取最新版本，请检查网络连接后重试。";
            else if (offer) message += "发现新版 v" + release.Version + "。\n点击更新即可继续工作，下载完成并退出所有 Excel 窗口后自动安装。";
            else message += "最新正式版 v" + release.Version + "，当前无需更新。";
            if (!busy && lastError.Length > 0) message += "\n上次更新未完成：" + lastError;
            panel.Controls.Add(new Label {Text = message, AutoSize = true, MaximumSize = new Size(420, 0)});
            automatic.Checked = enabled;
            automatic.Margin = new Padding(3, 14, 3, 14);
            panel.Controls.Add(automatic);
            var bar = new FlowLayoutPanel {AutoSize = true, Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft};
            var accept = new Button {Text = offer ? "退出 Excel 后更新" : "确定", AutoSize = true, DialogResult = DialogResult.OK};
            bar.Controls.Add(accept);
            if (offer) {
                var later = new Button {Text = "稍后提醒", AutoSize = true, DialogResult = DialogResult.Ignore};
                bar.Controls.Add(later);
                CancelButton = later;
            }
            AcceptButton = accept;
            panel.Controls.Add(bar);
        }
    }
}
