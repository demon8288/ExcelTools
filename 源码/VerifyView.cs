using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifyView {
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hwnd);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern IntPtr WindowFromPoint(Point p);
    static void Check(bool ok,string message) {
        if (!ok) throw new Exception(message);
        Console.WriteLine("OK "+message);
    }
    static void Paint() {
        for (int i=0;i<12;i++) { Application.DoEvents(); Thread.Sleep(35); }
    }
    static Point Center(X.Pane pane, X.Range cell) {
        return new Point(pane.PointsToScreenPixelsX((int)(cell.Left+cell.Width/2)),
            pane.PointsToScreenPixelsY((int)(cell.Top+cell.Height/2)));
    }
    static Color Pixel(Point p) {
        using (var image=new Bitmap(1,1)) {
            using (var g=Graphics.FromImage(image)) g.CopyFromScreen(p,Point.Empty,image.Size);
            return image.GetPixel(0,0);
        }
    }
    public static void Run(X.Application app, string folder) {
        var book=app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        bool visible=app.Visible;
        try {
            var sheet=(X.Worksheet)book.Worksheets[1];
            sheet.Name="名单";
            var second=(X.Worksheet)book.Worksheets.Add(After:sheet);
            var third=(X.Worksheet)book.Worksheets.Add(After:second);
            second.Visible=X.XlSheetVisibility.xlSheetHidden;
            third.Visible=X.XlSheetVisibility.xlSheetVeryHidden;
            book.Protect("structure",Structure:true);
            bool refused=false;
            try { Operations.RevealSheets(book); } catch(InvalidOperationException){refused=true;}
            Check(refused && third.Visible==X.XlSheetVisibility.xlSheetVeryHidden,"protected structure retains hidden state");
            book.Unprotect("structure");
            Check(Operations.RevealSheets(book)==2 && third.Visible==X.XlSheetVisibility.xlSheetVisible &&
                second.Visible==X.XlSheetVisibility.xlSheetVisible && Operations.RevealSheets(book)==0,"reveal hidden and very hidden, repeat safely");
            sheet.Protect("native-sheet-test"); second.Protect("other"); third.Protect();
            Check(!Operations.UnprotectSheet(sheet,"") && !Operations.UnprotectSheet(sheet,"incorrect") &&
                Operations.SheetIsProtected(sheet),"incorrect and blank passwords preserve protection");
            Check(Operations.UnprotectSheet(sheet,"native-sheet-test") && !Operations.SheetIsProtected(sheet) &&
                Operations.SheetIsProtected(second),"correct password unprotects only target");
            Check(Operations.UnprotectSheet(third,"") && Operations.UnprotectSheet(third,""),"passwordless and already editable sheets");
            ((X._Worksheet)sheet).Activate();
            sheet.Range["G4"].Interior.Color=ColorTranslator.ToOle(Color.LightBlue);
            sheet.Range["G4"].FormatConditions.Add(X.XlFormatConditionType.xlExpression,Formula1:"=FALSE");
            sheet.Range["D4"].Select();
            string path=Path.Combine(folder,"视图验收-"+Guid.NewGuid().ToString("N")+".xlsx");
            book.SaveAs(path,X.XlFileFormat.xlOpenXMLWorkbook);
            app.Visible=true;
            var win=app.ActiveWindow;
            var hwnd=new IntPtr(win.Hwnd);
            win.Activate();
            SetForegroundWindow(hwnd);
            Console.WriteLine("Waiting for the Excel test workbook to be in the foreground: "+book.Name);
            var until=DateTime.UtcNow.AddMinutes(3);
            while (GetForegroundWindow()!=hwnd && DateTime.UtcNow<until) Paint();
            Paint();
            Check(GetForegroundWindow()==hwnd,"fixture Excel window is in foreground");
            var pane=win.ActivePane;
            Point row=Center(pane,sheet.Range["G4"]), col=Center(pane,sheet.Range["D8"]), other=Center(pane,sheet.Range["G8"]);
            var rowFill=Pixel(row); var colFill=Pixel(col); var otherFill=Pixel(other);
            var hit=WindowFromPoint(row);
            using (var spot=new Spotlight(app)) {
                spot.Tint=Color.Magenta; spot.SetEnabled(true); Paint();
                var magenta=Pixel(row);
                Check(magenta!=rowFill && Pixel(col)!=colFill && Pixel(other)==otherFill,"visible crosshair on row and column only");
                Check(hit==WindowFromPoint(row) && GetForegroundWindow()==hwnd,"overlay allows clicks through and leaves keyboard focus in Excel");
                spot.Tint=Color.Lime; Paint();
                Check(Pixel(row)!=magenta,"custom color repaints both bands");
                sheet.Range["B8"].Select(); Paint();
                Color movedRow=Pixel(row), movedOther=Pixel(other);
                Check(movedRow==rowFill && movedOther!=otherFill,"selection moves overlay and restores prior row ("+
                    win.ActiveCell.Address[false,false]+", foreground "+(GetForegroundWindow()==hwnd)+", row "+
                    movedRow.ToArgb()+"/"+rowFill.ToArgb()+", off-axis "+movedOther.ToArgb()+"/"+otherFill.ToArgb()+")");
                win.SplitRow=2; win.SplitColumn=2; win.FreezePanes=true;
                win.ScrollRow=12; win.ScrollColumn=4; win.Zoom=125;
                sheet.Range["F15"].Select(); Paint();
                var bands=Spotlight.Bands(win,hwnd);
                var bottomRight=win.Panes[4];
                Check(bands.Any(b=>b.Contains(Center(bottomRight,sheet.Range["J15"]))) &&
                      bands.Any(b=>b.Contains(Center(bottomRight,sheet.Range["F19"]))) &&
                      !bands.Any(b=>b.Contains(Center(bottomRight,sheet.Range["J19"]))),"scrolled, frozen, zoomed grid coordinates");
                win.FreezePanes=false; win.SplitRow=0; win.SplitColumn=0; win.Zoom=100; win.ScrollRow=1; win.ScrollColumn=1;
                sheet.Range["D4"].Select(); Paint(); book.Save();
                spot.SetEnabled(false); Paint();
                Check(Pixel(row)==rowFill && Pixel(col)==colFill && book.Saved,"toggle restores display and leaves saved workbook clean");
            }
            book.Close(false);
            book=app.Workbooks.Open(path,UpdateLinks:0);
            sheet=(X.Worksheet)book.Worksheets[1];
            Check(!Operations.SheetIsProtected(sheet) && Operations.SheetIsProtected((X.Worksheet)book.Worksheets[2]) &&
                Operations.HiddenCount(book)==0 && Convert.ToInt32(sheet.Range["G4"].Interior.Color)==ColorTranslator.ToOle(Color.LightBlue) &&
                sheet.Range["G4"].FormatConditions.Count==1 && sheet.Shapes.Count==0,"saved and reopened protection, visibility, fills and formatting");
        } finally { book.Close(false); app.Visible=visible; }
    }
}
