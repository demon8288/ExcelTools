using System;
using System.Diagnostics;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

internal static class VerifyUpdates {
    static void Require(bool condition, string name) {
        if (!condition) throw new Exception(name);
    }

    static ToolboxRelease Release(string tag) {
        return ToolboxRelease.FromRedirect(302, new Uri("/demon8288/ExcelTools/releases/tag/" + tag, UriKind.Relative));
    }

    static void Invalid(int status, string url) {
        try { ToolboxRelease.FromRedirect(status, new Uri(url, UriKind.RelativeOrAbsolute)); }
        catch (FormatException) { return; }
        throw new Exception("Unexpected release accepted: " + url);
    }

    // Run the same timer ticks as Excel, with a controlled network response.
    static void Scenario(ToolboxRelease release, bool manual, bool expectNotice, bool closeDuringCheck) {
        var result = new TaskCompletionSource<ToolboxRelease>();
        bool ready = false;
        int requests = 0, notices = 0;
        using (var check = new UpdateChecks(() => ready, () => {
            Interlocked.Increment(ref requests);
            return result.Task;
        }, (wasManual, found) => {
            Require(manual == wasManual && found == release, "Incorrect notice");
            notices++;
        }, () => {})) {
            check.Tick();
            Require(requests == 0, "Opened a connection while Excel was hidden");
            ready = true;
            check.Tick();
            if (manual) { check.CheckNow(); check.CheckNow(); }
            Require(SpinWait.SpinUntil(() => Volatile.Read(ref requests) == 1, 3000), "Check did not start");
            if (closeDuringCheck) check.Dispose();
            ready = false;
            if (release == null) result.SetException(new System.Net.WebException("offline"));
            else result.SetResult(release);
            check.Tick();
            Require(notices == 0, "A busy Excel received a notice");
            ready = true;
            var watch = Stopwatch.StartNew();
            while (!closeDuringCheck && check.IsChecking && watch.ElapsedMilliseconds < 3000) {
                check.Tick();
                Thread.Sleep(5);
            }
            check.Tick();
            Require(requests == 1 && notices == (expectNotice ? 1 : 0), "Unexpected request or notice count");
            Require(closeDuringCheck || !check.IsChecking, "Check never finished");
        }
    }

    static void Choices(ToolboxRelease newer, ToolboxRelease current) {
        bool automatic = false;
        Require(!UpdateChecks.ShouldDownload(false, newer, false, ref automatic, "", d => {
            Require(!d.Automatic, "Initial preference must be unchecked");
            d.Automatic = true; return DialogResult.Ignore;
        }) && !automatic, "Later enabled an update");
        Require(UpdateChecks.ShouldDownload(false, newer, false, ref automatic, "",
            d => DialogResult.OK) && !automatic, "One-time update did not keep asking enabled");
        Require(UpdateChecks.ShouldDownload(false, newer, false, ref automatic, "", d => {
            d.Automatic = true; return DialogResult.OK;
        }) && automatic, "Opt-in did not persist");
        Func<UpdateDialog, DialogResult> unexpected = d => { throw new Exception("Unexpected prompt"); };
        Require(UpdateChecks.ShouldDownload(false, newer, false, ref automatic, "", unexpected), "Automatic mode prompted");
        Require(!UpdateChecks.ShouldDownload(false, newer, true, ref automatic, "", unexpected), "Duplicate queued");
        Require(!UpdateChecks.ShouldDownload(false, current, false, ref automatic, "", unexpected), "Same version queued");
        Require(!UpdateChecks.ShouldDownload(true, current, false, ref automatic, "", d => {
            d.Automatic = false; return DialogResult.OK;
        }) && !automatic, "Manual check could not disable opt-in");
    }

    static void Assets() {
        const string url = "https://github.com/demon8288/ExcelTools/releases/download/v2.0.0/ExcelTools-v2.0.0.exe";
        const string digest = "sha256:ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad";
        string json = "{\"tag_name\":\"v2.0.0\",\"draft\":false,\"prerelease\":false,\"assets\":[" +
            "{\"name\":\"ExcelTools-v2.0.0.exe\",\"state\":\"uploaded\",\"browser_download_url\":\"" + url +
            "\",\"size\":3,\"digest\":\"" + digest + "\"}]}";
        var ver = new Version("2.0.0");
        var asset = UpdateWorker.SelectAsset(Encoding.UTF8.GetBytes(json), ver);
        string row = "<li><a href=\"" + new Uri(url).AbsolutePath + "\">exe</a><clipboard-copy " +
            "aria-label=\"Copy to clipboard digest for ExcelTools-v2.0.0.exe\" value=\"" + digest + "\"></clipboard-copy></li>";
        Require(UpdateWorker.SelectPageAsset(row, ver).digest == digest, "Rate-limit fallback digest");
        try {
            UpdateWorker.SelectPageAsset(row.Replace("</a>", "</a></li><li>"), ver);
            throw new Exception("Digest from a different asset row accepted");
        } catch (InvalidDataException) { }
        foreach (string bad in new[] {json.Replace("false","true"), json.Replace(digest,""),
                json.Replace(url,"https://example.org/other.exe"), json.Replace("\"v2.0.0\"","\"v2.0.1\"")}) {
            try { UpdateWorker.SelectAsset(Encoding.UTF8.GetBytes(bad),ver); }
            catch (InvalidDataException) { continue; }
            throw new Exception("Invalid release metadata accepted");
        }
        using (var bytes = new MemoryStream(Encoding.ASCII.GetBytes("abc"))) UpdateWorker.VerifyPackage(bytes,asset);
        foreach (string bad in new[] {"ab", "abd"}) {
            try { using (var bytes = new MemoryStream(Encoding.ASCII.GetBytes(bad))) UpdateWorker.VerifyPackage(bytes,asset); }
            catch (InvalidDataException) { continue; }
            throw new Exception("Invalid package accepted");
        }
        Require(UpdateWorker.AllowedDownload(new Uri("https://release-assets.githubusercontent.com/package")) &&
            !UpdateWorker.AllowedDownload(new Uri("http://github.com/package")) &&
            !UpdateWorker.AllowedDownload(new Uri("https://github.com.example.org/package")), "Redirect origin validation");
        int polls = 0, waits = 0, installs = 0;
        UpdateState.AfterExcelCloses(() => ++polls <= 3, () => waits++, () => installs++);
        Require(waits == 3 && installs == 1, "Installer did not wait for Excel exit");
    }

    internal static void ExcelExit() {
        bool otherExcel = UpdateState.ExcelRunning();
        var existing = new HashSet<int>();
        foreach (var process in Process.GetProcessesByName("EXCEL")) using (process) existing.Add(process.Id);
        Excel.Application app = null;
        try {
            app = new Excel.Application();
            app.DisplayAlerts = false;
            int id;
            GetWindowThreadProcessId(new IntPtr(app.Hwnd), out id);
            if (existing.Contains(id)) {
                Marshal.FinalReleaseComObject(app);
                app = null;
                throw new InvalidOperationException("未获得独立 Excel 测试实例。");
            }
            using (var own = Process.GetProcessById(id))
            using (var waiting = new ManualResetEventSlim()) {
                var finished = Task.Run(() => UpdateState.AfterExcelCloses(
                    () => UpdateState.ExcelRunning() && (!otherExcel || !own.HasExited),
                    () => { waiting.Set(); Thread.Sleep(100); }, () => {}));
                Require(waiting.Wait(5000) && !finished.IsCompleted, "Installer did not wait for the actual Excel process");
                app.Quit();
                Marshal.FinalReleaseComObject(app);
                app = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                Require(finished.Wait(60000), "Installer did not resume after test Excel exited");
                Console.WriteLine(otherExcel ? "OK real isolated Excel exit; other open sessions excluded from test callback."
                    : "OK real Excel exit gate; install callback ran after last Excel exit.");
            }
        } finally { if (app != null) { app.Quit(); Marshal.FinalReleaseComObject(app); } }
    }
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out int processId);

    internal static void Run(bool live) {
        if (live) {
            var latest = ToolboxRelease.Fetch().GetAwaiter().GetResult();
            UpdateWorker.Asset asset;
            byte[] bytes = UpdateWorker.FetchInstaller(latest.Version, out asset);
            Console.WriteLine("OK verified public release " + asset.name + ", bytes=" + bytes.Length + ", " + asset.digest);
            return;
        }
        var current = Release("v" + ToolboxVersion.Number);
        var newer = Release("v" + (current.Version.Major + 1) + ".0.0");
        var older = Release("v0.9.0");
        Require(Release("v1.10.0").Version > Release("v1.9.9").Version, "Numeric version ordering");
        Invalid(200, "/demon8288/ExcelTools/releases/tag/v9.0.0");
        Invalid(302, "/demon8288/ExcelTools/releases/tag/v9.0.0-beta.1");
        Invalid(302, "/other/ExcelTools/releases/tag/v9.0.0");
        Invalid(302, "https://example.org/demon8288/ExcelTools/releases/tag/v9.0.0");
        Scenario(current, false, false, false);
        Scenario(older, false, false, false);
        Scenario(newer, false, true, false);
        Scenario(null, false, false, false);
        Scenario(current, true, true, false);
        Scenario(older, true, true, false);
        Scenario(newer, true, true, false);
        Scenario(null, true, true, false);
        Scenario(newer, true, false, true);
        Choices(newer, current);
        Assets();
        Console.WriteLine("OK release links, version ordering, startup/manual notices, offline, busy, concurrent clicks and shutdown.");
    }
}
