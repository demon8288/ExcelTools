using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    // A click-through, non-activating overlay. No worksheet cells, shapes or rules are modified.
    internal sealed class Spotlight : IDisposable {
        readonly Excel.Application app;
        readonly Timer timer = new Timer { Interval = 140 };
        Overlay overlay;
        IntPtr owner;
        Rectangle[] previous = new Rectangle[0];
        public Color Tint { get; set; }
        public bool Enabled { get { return timer.Enabled; } }

        public Spotlight(Excel.Application application) {
            app = application;
            Tint = Color.Gold;
            timer.Tick += (s,e) => Refresh();
        }
        public void SetEnabled(bool enabled) {
            timer.Enabled = enabled;
            if (enabled) Refresh(); else Hide();
        }
        void Hide() {
            if (overlay != null && overlay.Visible) overlay.Hide();
        }

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)]
        static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string className, string caption);
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window, out NativeRect rect);
        [StructLayout(LayoutKind.Sequential)] struct NativeRect { public int Left, Top, Right, Bottom; }

        // Balance short-lived COM references obtained on each scroll/zoom poll.
        sealed class References : IDisposable {
            readonly List<object> objects = new List<object>();
            public T Keep<T>(T obj) where T:class {
                if (obj != null && Marshal.IsComObject(obj)) objects.Add(obj);
                return obj;
            }
            public void Dispose() {
                for (int i=objects.Count-1; i>=0; i--) Marshal.ReleaseComObject(objects[i]);
            }
        }
        static int Point(double value) { return (int)Math.Round(value); }
        static Rectangle Pixels(Excel.Pane pane, double left, double top, double width, double height) {
            int x1=pane.PointsToScreenPixelsX(Point(left)), x2=pane.PointsToScreenPixelsX(Point(left+width));
            int y1=pane.PointsToScreenPixelsY(Point(top)), y2=pane.PointsToScreenPixelsY(Point(top+height));
            return Rectangle.FromLTRB(Math.Min(x1,x2),Math.Min(y1,y2),Math.Max(x1,x2),Math.Max(y1,y2));
        }
        static void Clip(List<Rectangle> strips, Rectangle bounds, Rectangle band) {
            var clipped = Rectangle.Intersect(bounds,band);
            if (clipped.Width > 0 && clipped.Height > 0) strips.Add(clipped);
        }
        internal static Rectangle[] Bands(Excel.Window window, IntPtr hwnd) {
            var desk=FindWindowEx(hwnd,IntPtr.Zero,"XLDESK",null);
            var grid=desk==IntPtr.Zero ? IntPtr.Zero : FindWindowEx(desk,IntPtr.Zero,"EXCEL7",null);
            NativeRect rect;
            if (grid==IntPtr.Zero || !GetWindowRect(grid,out rect)) return new Rectangle[0];
            var viewport=Rectangle.FromLTRB(rect.Left,rect.Top,rect.Right,rect.Bottom);
            var strips=new List<Rectangle>();
            using (var refs=new References()) {
                if (!(refs.Keep(window.ActiveSheet) is Excel.Worksheet)) return strips.ToArray();
                var cell=refs.Keep(window.ActiveCell);
                if (cell==null) return strips.ToArray();
                var merged=refs.Keep(cell.MergeArea);
                double left=merged.Left, top=merged.Top, width=merged.Width, height=merged.Height;
                var panes=refs.Keep(window.Panes);
                for (int i=1;i<=panes.Count;i++) {
                    var pane=refs.Keep(panes[i]);
                    var range=refs.Keep(pane.VisibleRange);
                    var bounds=Rectangle.Intersect(viewport,Pixels(pane,range.Left,range.Top,range.Width,range.Height));
                    var focus=Pixels(pane,left,top,width,height);
                    Clip(strips,bounds,new Rectangle(bounds.Left,focus.Top,bounds.Width,focus.Height));
                    Clip(strips,bounds,new Rectangle(focus.Left,bounds.Top,focus.Width,bounds.Height));
                }
            }
            return strips.ToArray();
        }
        internal void Refresh() {
            if (!Enabled) return;
            try {
                IntPtr foreground=GetForegroundWindow();
                // Most timer ticks outside Excel need no COM calls.
                if (owner!=IntPtr.Zero && foreground!=owner && !IsExcelFrame(foreground)) { Hide(); return; }
                using (var refs=new References()) {
                    var window=refs.Keep(app.ActiveWindow);
                    if (window==null) { Hide(); return; }
                    var hwnd=new IntPtr(window.Hwnd);
                    if (foreground!=hwnd || !IsWindowEnabled(hwnd) || !app.Ready ||
                        window.WindowState==Excel.XlWindowState.xlMinimized) { Hide(); return; }
                    var bands=Bands(window,hwnd);
                    if (bands.Length==0) { Hide(); return; }
                    if (owner!=hwnd || overlay==null || overlay.IsDisposed) {
                        if (overlay!=null) overlay.Dispose();
                        overlay=new Overlay(); owner=hwnd; previous=new Rectangle[0];
                    }
                    overlay.BackColor=Tint;
                    if (!previous.SequenceEqual(bands)) { overlay.SetBands(bands); previous=bands; }
                    if (!overlay.Visible) overlay.Show(new WindowHandle(window.Hwnd));
                }
            } catch (COMException) { Hide(); } // Excel may be editing or closing a window.
        }
        [DllImport("user32.dll", CharSet=CharSet.Unicode)]
        static extern int GetClassName(IntPtr window, System.Text.StringBuilder name, int count);
        static bool IsExcelFrame(IntPtr hwnd) {
            var name=new System.Text.StringBuilder(32);
            return GetClassName(hwnd,name,name.Capacity)>0 && name.ToString()=="XLMAIN";
        }
        public void Dispose() {
            timer.Stop(); timer.Dispose();
            if (overlay!=null) overlay.Dispose();
        }
        sealed class Overlay : Form {
            public Overlay() {
                FormBorderStyle=FormBorderStyle.None; ShowInTaskbar=false;
                StartPosition=FormStartPosition.Manual; AutoScaleMode=AutoScaleMode.None; Opacity=0.24;
            }
            protected override bool ShowWithoutActivation { get { return true; } }
            protected override CreateParams CreateParams {
                get {
                    var p=base.CreateParams;
                    p.ExStyle |= 0x08000000 | 0x00000020 | 0x00000080; // NOACTIVATE, TRANSPARENT, TOOLWINDOW
                    return p;
                }
            }
            public void SetBands(Rectangle[] bands) {
                Rectangle bounds=bands.Aggregate(Rectangle.Union);
                var shape=new Region(); shape.MakeEmpty();
                foreach (var band in bands) { var local=band; local.Offset(-bounds.X,-bounds.Y); shape.Union(local); }
                Bounds=bounds;
                Region=shape;
            }
        }
    }
}
