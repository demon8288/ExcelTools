using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Chage {
    internal sealed class AiPanes : IDisposable {
        internal Office.ICTPFactory Factory { private get; set; }
        sealed class Entry {
            internal Excel.Window Window;
            internal Office.CustomTaskPane Pane;
            internal AiPaneControl Control;
        }
        readonly Dictionary<int, Entry> entries = new Dictionary<int, Entry>();
        Timer timer;
        Excel.Application application;

        internal void Toggle(Excel.Application app, Excel.Window window) {
            if (window == null) throw new InvalidOperationException("请先打开一个工作簿，再呼叫 AI。");
            if (Factory == null) throw new InvalidOperationException("Excel 任务窗格尚未就绪，请重新打开 Excel 后再试。");
            application = app;
            int handle = window.Hwnd;
            Entry entry;
            if (entries.TryGetValue(handle, out entry)) {
                if (BelongsToWindow(entry, handle)) {
                    entry.Pane.Visible = !entry.Pane.Visible;
                    if (entry.Pane.Visible) entry.Control.RefreshAddress();
                    return;
                }
                Remove(handle);
            }
            var pane = Factory.CreateCTP(AiPaneHost.ProgId, "查哥 AI 助手", window);
            try {
                var host = (AiPaneHost)pane.ContentControl;
                var control = host.Attach(window);
                pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                pane.Width = 355;
                pane.Visible = true;
                entries.Add(handle, new Entry { Window = window, Pane = pane, Control = control });
                if (timer == null) {
                    timer = new Timer { Interval = 750 };
                    timer.Tick += delegate { RefreshWindows(); };
                }
                timer.Start();
            } catch {
                pane.Delete();
                throw;
            }
        }

        static bool BelongsToWindow(Entry entry, int handle) {
            if (entry.Control.IsDisposed) return false;
            try {
                var owner = entry.Pane.Window as Excel.Window;
                return owner != null && owner.Hwnd == handle && entry.Window.Hwnd == handle;
            } catch (COMException) { return false; }
            catch (InvalidComObjectException) { return false; }
        }

        void RefreshWindows() {
            try {
                if (application == null || !application.Ready) return;
                // Excel has no after-close event for a single window of a multi-window workbook.
                // WorkbookBeforeClose can also be cancelled by the user.
                var live = new HashSet<int>();
                foreach (Excel.Window window in application.Windows) live.Add(window.Hwnd);
                foreach (int handle in entries.Keys.ToArray()) {
                    var entry = entries[handle];
                    if (!live.Contains(handle) || !BelongsToWindow(entry, handle))
                        Remove(handle);
                    else if (entry.Pane.Visible) entry.Control.RefreshAddress();
                }
                if (entries.Count == 0) timer.Stop();
            } catch (COMException) { } // Excel can be editing a cell or closing the last window.
        }

        void Remove(int handle) {
            var entry = entries[handle];
            entries.Remove(handle);
            entry.Control.Dispose();
            try { entry.Pane.Delete(); }
            catch (COMException) { }
            catch (InvalidComObjectException) { }
        }

        public void Dispose() {
            if (timer != null) { timer.Dispose(); timer = null; }
            foreach (int handle in entries.Keys.ToArray()) Remove(handle);
            application = null;
            Factory = null;
        }
    }
}
