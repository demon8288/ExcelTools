using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using Microsoft.Win32;

namespace Chage {
    internal static class UpdateState {
        internal const string DownloadLock = @"Local\Chage.ExcelToolbox.Update.Download";
        internal const string InstallLock = @"Local\Chage.ExcelToolbox.Update.Install";
        const string Settings = @"HKEY_CURRENT_USER\Software\Chage\ExcelToolbox\Updates";

        internal static bool Automatic {
            get { return object.Equals(Registry.GetValue(Settings, "Automatic", 0), 1); }
            set { Registry.SetValue(Settings, "Automatic", value ? 1 : 0, RegistryValueKind.DWord); }
        }

        internal static string LastError {
            get { return Registry.GetValue(Settings, "LastError", "") as string ?? ""; }
            set { Registry.SetValue(Settings, "LastError", value); }
        }

        internal static bool Active(string name) {
            Mutex existing;
            if (!Mutex.TryOpenExisting(name, out existing)) return false;
            existing.Dispose();
            return true;
        }

        internal static void AfterExcelCloses(Func<bool> excelRunning, Action wait, Action install) {
            while (excelRunning()) wait();
            install();
        }

        internal static bool ExcelRunning() {
            using (var current = Process.GetCurrentProcess()) {
                int session = current.SessionId;
                bool running = false;
                foreach (var process in Process.GetProcessesByName("EXCEL")) {
                    using (process) {
                        try { if (!process.HasExited && process.SessionId == session) running = true; }
                        catch (InvalidOperationException) { } // Excel exited during enumeration.
                    }
                }
                return running;
            }
        }

        internal static string InstalledDll {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ChageExcelToolbox", "ChageToolbox.dll"); }
        }
    }
}
