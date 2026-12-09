using System;
using System.IO;
using System.Linq;
using System.Xml;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifySheetTools {
    static void Check(bool pass, string label) {
        if (!pass) throw new Exception(label);
        Console.WriteLine("OK " + label);
    }
    static void Follow(X.Workbook book, X.Range cell, string expected) {
        cell.Hyperlinks[1].Follow(NewWindow:false);
        Check(((X.Worksheet)book.ActiveSheet).Name == expected, "hyperlink jumps to " + expected);
    }
    public static void RunRelease(X.Application app) {
        var xml = new XmlDocument();
        xml.LoadXml(new Ribbon().GetCustomUI(""));
        Check(xml.SelectSingleNode("//*[@id='chageSheetView']/*[@id='releaseSheets' and @label='解除' and @onAction='Click']") != null,
            "release button and click callback");
        foreach (var size in new[] {16, 32})
            using (var icon = typeof(Ribbon).Assembly.GetManifestResourceStream("releaseSheets-" + size + ".png"))
                Check(icon != null && icon.Length > 0, "release icon " + size);

        string dir = Path.Combine(Path.GetTempPath(), "ChageVerifyRelease-" + Guid.NewGuid().ToString("N").Substring(0,8));
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir, "源工作簿.xlsx");
        bool testMode = Operations.ReleaseTestMode;
        var source = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        X.Workbook released = null;
        try {
            Operations.ReleaseTestMode = true;
            var first = (X.Worksheet)source.Worksheets[1];
            first.Name = "=1+1";
            first.Range["A1"].Value2 = "原始值";
            var second = (X.Worksheet)source.Worksheets.Add(After:first);
            var third = (X.Worksheet)source.Worksheets.Add(After:second);
            second.Visible = X.XlSheetVisibility.xlSheetHidden;
            third.Visible = X.XlSheetVisibility.xlSheetVeryHidden;
            source.Charts.Add(After:third);
            first.Protect("first");
            second.Protect("second");
            source.SaveAs(path, X.XlFileFormat.xlOpenXMLWorkbook);

            int booksBefore = app.Workbooks.Count;
            Operations.RunSheetRelease(source, Operations.CustomSheetRelease);
            Check(app.Workbooks.Count == booksBefore + 1, "only the released copy opens, no log workbook");
            var names = new[] {first.Name, second.Name, third.Name};
            Check((string)first.Range["A1"].Value2 == "原始值" &&
                second.Visible == X.XlSheetVisibility.xlSheetHidden && third.Visible == X.XlSheetVisibility.xlSheetVeryHidden,
                "source contents and visibility preserved");
            Check(first.ProtectContents && second.ProtectContents, "source workbook stays protected");

            string output = Directory.GetFiles(dir, "*_已解除保护*.xlsx")
                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                .OrderBy(File.GetCreationTimeUtc).Last();
            released = app.Workbooks.Cast<X.Workbook>().FirstOrDefault(b => b.FullName == output) ?? app.Workbooks.Open(output);
            Check(released.Worksheets.Count == 3 && !((X.Worksheet)released.Worksheets[1]).ProtectContents &&
                !((X.Worksheet)released.Worksheets[2]).ProtectContents &&
                !((X.Worksheet)released.Worksheets[3]).ProtectContents, "released copy has no protected worksheets");

            int calls = 0;
            bool reported = false;
            try {
                Operations.RunSheetRelease(source, delegate(X.Workbook workbook, X.Worksheet sheet) {
                    Check(workbook.Name == source.Name && sheet.Name == names[calls++], "source parameters in tab order");
                    if (sheet.Name == second.Name) throw new InvalidOperationException("单表测试错误");
                });
            } catch (InvalidOperationException error) {
                reported = error.Message.Contains("单表测试错误");
            }
            Check(calls == 3 && reported, "all sheets visited and failure reported without log");
        } finally {
            Operations.ReleaseTestMode = testMode;
            if (released != null) released.Close(false);
            source.Close(false);
        }
    }
    public static void Run(X.Application app, string folder) {
        var asm = typeof(Ribbon).Assembly;
        var xml = new XmlDocument();
        xml.LoadXml(new Ribbon().GetCustomUI(""));
        var buttons = xml.SelectNodes("//*[local-name()='button' and @getImage='Icon']");
        Check(buttons.Count == 19 && xml.SelectSingleNode("//*[local-name()='menu']/*[@id='spotColor' and @onAction='Click']")!=null,
            "nineteen ribbon commands plus spotlight color menu");
        Check(xml.SelectSingleNode("//*[@id='unlockSheet']") == null &&
            !asm.GetManifestResourceNames().Any(name => name.StartsWith("unlockSheet-", StringComparison.Ordinal)),
            "retired worksheet protection command and icons absent");
        foreach (XmlElement b in buttons)
            foreach (int size in new[]{16,32})
                using (var image = asm.GetManifestResourceStream(b.GetAttribute("id") + "-" + size + ".png"))
                    Check(image != null && image.Length > 0, b.GetAttribute("id") + " icon " + size);
        var book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        string dir = Path.Combine(folder, "导航-" + Guid.NewGuid().ToString("N").Substring(0,8));
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir,"导出验收.xlsx");
        try {
            var original = (X.Worksheet)book.Worksheets[1];
            original.Name = "目录";
            original.Range["A1"].Value2 = "原业务目录";
            var team = (X.Worksheet)book.Worksheets.Add(After:original);
            team.Name = "南区 O'Brien";
            team.Range["A1:D1"].Merge();
            team.Range["A1"].Value2 = "南区台账";
            team.Range["B2"].NumberFormat = "00000";
            team.Range["B2"].Value2 = 23;
            team.Range["C2"].Formula = "=B2*2";
            var hidden = (X.Worksheet)book.Worksheets.Add(After:team);
            hidden.Name = "CON";
            hidden.Range["A2"].Formula = "='南区 O''Brien'!C2+1";
            hidden.Visible = X.XlSheetVisibility.xlSheetVeryHidden;
            book.SaveAs(path,X.XlFileFormat.xlOpenXMLWorkbook);
            team.Range["B2"].Value2 = 24;
            bool saved = book.Saved;
            string output = Operations.ExportWorksheets(book,dir);
            Check(Directory.GetFiles(output,"*.xlsx").Length == 3 && book.Saved == saved &&
                hidden.Visible == X.XlSheetVisibility.xlSheetVeryHidden && book.Worksheets.Count == 3, "three exports, source unmodified");
            var single = app.Workbooks.Open(Path.Combine(output,team.Name+".xlsx"),UpdateLinks:0,ReadOnly:true);
            try {
                var ws = (X.Worksheet)single.Worksheets[1];
                Check(single.Sheets.Count==1 && ws.Name==team.Name && (string)ws.Range["B2"].Text=="00024" &&
                    (bool)ws.Range["A1"].MergeCells && (bool)ws.Range["C2"].HasFormula, "single formatted sheet includes unsaved edits and local formula");
            } finally { single.Close(false); }
            single = app.Workbooks.Open(Path.Combine(output,"_CON.xlsx"),UpdateLinks:0,ReadOnly:true);
            try {
                var ws = (X.Worksheet)single.Worksheets[1];
                Check(single.Sheets.Count==1 && ws.Visible==X.XlSheetVisibility.xlSheetVisible &&
                    !(bool)ws.Range["A2"].HasFormula && Convert.ToDouble(ws.Range["A2"].Value2)==49,
                    "hidden sheet, reserved filename, independent cross-sheet value");
            } finally { single.Close(false); }
            bool refused = false;
            try { Operations.BuildIndex(book,true,false); } catch (InvalidOperationException) { refused=true; }
            Check(refused && book.Worksheets.Count==3 && hidden.Visible==X.XlSheetVisibility.xlSheetVeryHidden, "hidden disclosure requires permission");
            team.Protect("test");
            refused=false;
            try { Operations.BuildIndex(book,true,true); } catch (InvalidOperationException) { refused=true; }
            Check(refused && book.Worksheets.Count==3, "protected target stops before editing");
            team.Unprotect("test");
            var index = Operations.BuildIndex(book,false,true);
            Check(index.Index==1 && index.Name!="目录" && (string)original.Range["A1"].Value2=="原业务目录" &&
                index.Hyperlinks.Count==3 && team.Hyperlinks.Count==0, "index first, ordinary same-name sheet preserved");
            Follow(book,index.Range["A3"],team.Name);
            index = Operations.BuildIndex(book,true,false);
            Check((string)team.Range["E1"].Value2=="返回目录" && (string)hidden.Range["A1"].Value2=="返回目录","merged header and empty first row placement");
            Follow(book,team.Range["E1"],index.Name);
            team.Range["F1"].Formula = "=\"\"";
            index.Name="部门索引";
            index.Move(After:hidden);
            index=Operations.BuildIndex(book,true,false);
            Check(index.Index==1 && team.Hyperlinks.Count==1 && team.Range["E1"].Value2==null &&
                (bool)team.Range["F1"].HasFormula && (string)team.Range["G1"].Value2=="返回目录","refresh moves return link past new formula");
            Operations.BuildIndex(book,true,false);
            Check(team.Hyperlinks.Count==1 && index.Hyperlinks.Count==3 && book.Worksheets.Count==4,"idempotent refresh");
            book.Save();
            book.Close(false);
            book = app.Workbooks.Open(path,UpdateLinks:0);
            index = (X.Worksheet)book.Worksheets[1];
            Follow(book,index.Range["A3"],"南区 O'Brien");
            Follow(book,((X.Worksheet)book.ActiveSheet).Range["G1"],index.Name);
        } finally { book.Close(false); }
    }
}
