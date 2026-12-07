using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using Chage;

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

    internal static void Run(bool live) {
        if (live) {
            var latest = ToolboxRelease.Fetch().GetAwaiter().GetResult();
            Console.WriteLine("OK live stable release v" + latest.Version + " " + latest.Page);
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
        Console.WriteLine("OK release links, version ordering, startup/manual notices, offline, busy, concurrent clicks and shutdown.");
    }
}
