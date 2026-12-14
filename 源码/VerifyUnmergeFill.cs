using System;
using System.Drawing;
using System.IO;
using System.Xml;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifyUnmergeFill {
    static void Check(bool ok, string name) {
        if (!ok) throw new Exception(name);
        Console.WriteLine("OK " + name);
    }

    static void Button() {
        var ui = new XmlDocument();
        ui.LoadXml(new Ribbon().GetCustomUI(null));
        Check(ui.SelectNodes("//*[@id='chageSplit']/*[@id='unmergeFill' and @label='拆分填充' and @onAction='Click']").Count == 1,
            "拆分组中的拆分填充按钮");
        foreach (int size in new[] {16, 32}) {
            using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("unmergeFill-" + size + ".png"))
            using (var image = new Bitmap(stream))
                Check(image.Width == size && image.Height == size, "内嵌图标 " + size);
        }
    }

    static void Reject(X.Application app, X.Range range, string reason) {
        range.Select();
        try { UnmergeFill.Run(app); }
        catch (InvalidOperationException ex) {
            Check(ex.Message.Contains(reason), "拦截 " + reason + " / " + ex.Message);
            return;
        }
        throw new Exception("未拦截 " + reason);
    }

    static void Group(X.Range area, object value, string format = null) {
        area.Merge(false);
        var first = (X.Range)area.Cells[1, 1];
        if (format != null) first.NumberFormat = format;
        if (value != null) first.Value2 = value;
        area.HorizontalAlignment = X.XlHAlign.xlHAlignCenter;
        area.VerticalAlignment = X.XlVAlign.xlVAlignCenter;
    }

    static void Filled(X.Range area, object value) {
        Check(object.Equals(area.MergeCells, false) && object.Equals(area.HasFormula, false),
            area.Address + " 已拆分且无公式");
        foreach (object item in (object[,])area.Value2)
            if (!object.Equals(item, value)) throw new Exception(area.Address + " 内容不一致");
        Console.WriteLine("OK " + area.Address + " 逐格核对内容及数据类型");
    }

    static void Boundaries(X.Application app, X.Worksheet sheet) {
        app.DisplayAlerts = app.EnableEvents = app.ScreenUpdating = false;
        sheet.Range["A1"].Value2 = "标题";
        Group(sheet.Range["A2:A4"], 123d, "00000");
        sheet.Range["A5"].Formula = "=2+3";
        Group(sheet.Range["A6:A8"], "=1+2", "@");
        Group(sheet.Range["A10:A11"], "00123", "@");
        sheet.Range["C2:D4"].Borders.LineStyle = X.XlLineStyle.xlContinuous;
        Group(sheet.Range["C2:D4"], "北区\n南区");
        Group(sheet.Range["C6:D6"], false);
        Group(sheet.Range["E7:E8"], null);
        sheet.Range["F1:F3"].Merge();
        sheet.Range["A1:E12"].Select();
        UnmergeFill.Run(app);
        Filled(sheet.Range["A2:A4"], 123d);
        Filled(sheet.Range["A6:A8"], "=1+2");
        Filled(sheet.Range["A10:A11"], "00123");
        Filled(sheet.Range["C2:D4"], "北区\n南区");
        var grid = sheet.Range["C2:D4"].Borders;
        foreach (var side in new[] {X.XlBordersIndex.xlEdgeRight, X.XlBordersIndex.xlEdgeBottom,
                                    X.XlBordersIndex.xlInsideHorizontal, X.XlBordersIndex.xlInsideVertical})
            Check(Convert.ToInt32(grid[side].LineStyle) == (int)X.XlLineStyle.xlContinuous, "矩形边框 " + side);
        Filled(sheet.Range["C6:D6"], false);
        Filled(sheet.Range["E7:E8"], null);
        Check((string)sheet.Range["A4"].Text == "00123" && (string)sheet.Range["A1"].Value2 == "标题" &&
            (string)sheet.Range["A5"].Formula == "=2+3" && sheet.Range["A9"].Value2 == null &&
            object.Equals(sheet.Range["F1:F3"].MergeCells, true), "保留前导零、标题、普通公式、空行与选区外合并");
        Check(Convert.ToInt32(sheet.Range["A2:A4"].Borders[X.XlBordersIndex.xlInsideHorizontal].LineStyle)
            == (int)X.XlLineStyle.xlLineStyleNone, "无框区域不添加横线");
        Check(!app.EnableEvents && !app.ScreenUpdating && !app.DisplayAlerts, "保持原来关闭的 Excel 开关");
        Reject(app, sheet.Range["A2:A11"], "没有合并");

        Group(sheet.Range["G2:G4"], "甲");
        Group(sheet.Range["G5:G6"], "中间");
        Group(sheet.Range["G7:G8"], 0d);
        sheet.Range["G2:G4,G7:G8"].Select();
        UnmergeFill.Run(app);
        Filled(sheet.Range["G2:G4"], "甲");
        Filled(sheet.Range["G7:G8"], 0d);
        Check(object.Equals(sheet.Range["G5:G6"].MergeCells, true), "多选区域间的合并格不变");

        Group(sheet.Range["H2:H4"], "首组");
        Group(sheet.Range["H5:H8"], "末组");
        var both = sheet.Range["H2:H8"];
        sheet.Range["H7"].EntireRow.Hidden = true;
        Reject(app, both, "隐藏");
        sheet.Range["H7"].EntireRow.Hidden = false;
        sheet.Protect();
        Reject(app, both, "保护");
        sheet.Unprotect();
        sheet.Range["H5"].Formula = "=2+3";
        Reject(app, both, "公式");
        Check(object.Equals(sheet.Range["H2:H4"].MergeCells, true) && (string)sheet.Range["H2"].Value2 == "首组" &&
            object.Equals(sheet.Range["H5:H8"].MergeCells, true) && (string)sheet.Range["H5"].Formula == "=2+3",
            "后续组不能处理时整批保持原样");
    }

    static void Before(X.Worksheet sheet) {
        Check(sheet.Range["A2"].MergeArea.Address == "$A$2:$A$4" && sheet.Range["A5"].MergeArea.Address == "$A$5:$A$9" &&
            sheet.Range["A10"].MergeArea.Address == "$A$10:$A$14", "拆分前有三块纵向合并区域");
    }

    static void After(X.Worksheet sheet, double height) {
        var area = sheet.Range["A2:A14"];
        Filled(sheet.Range["A2:A4"], "A");
        Filled(sheet.Range["A5:A9"], "B");
        Filled(sheet.Range["A10:A14"], "C");
        var values = (object[,])area.Value2;
        var control = (object[,])sheet.Range["C2:C14"].Value2;
        for (int i = 1; i <= 13; i++)
            if (!object.Equals(values[i, 1], control[i, 1])) throw new Exception("与原始明细不同，行 " + (i + 1));
        Check((string)sheet.Range["A1"].Value2 == "部门" && (double)area.Height == height &&
            Convert.ToInt32(area.HorizontalAlignment) == (int)X.XlHAlign.xlHAlignGeneral &&
            Convert.ToInt32(area.VerticalAlignment) == (int)X.XlVAlign.xlVAlignBottom, "13 条与对照列相同，文字靠左，保留标题和行高");
        foreach (var side in new[] {X.XlBordersIndex.xlEdgeLeft, X.XlBordersIndex.xlEdgeRight, X.XlBordersIndex.xlEdgeTop,
                                    X.XlBordersIndex.xlEdgeBottom, X.XlBordersIndex.xlInsideHorizontal})
            Check(Convert.ToInt32(area.Borders[side].LineStyle) == (int)X.XlLineStyle.xlContinuous, "边框 " + side);
    }

    internal static void Run(X.Application app, string sample) {
        Button();
        Console.WriteLine("Excel " + app.Version + " " + app.OperatingSystem);
        var book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try { Boundaries(app, (X.Worksheet)book.Worksheets[1]); }
        finally { book.Close(false); }
        string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "验收");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "拆分填充-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".xlsx");
        if (sample != null) {
            File.Copy(Path.GetFullPath(sample), path);
            book = app.Workbooks.Open(path, UpdateLinks: 0);
        } else book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        double height;
        try {
            var before = (X.Worksheet)book.Worksheets[1];
            if (sample == null) {
                before.Range["A1"].Value2 = "部门";
                before.Range["A2:A14"].Borders.LineStyle = X.XlLineStyle.xlContinuous;
                Group(before.Range["A2:A4"], "A");
                Group(before.Range["A5:A9"], "B");
                Group(before.Range["A10:A14"], "C");
                before.Range["C2:C4"].Value2 = "A";
                before.Range["C5:C9"].Value2 = "B";
                before.Range["C10:C14"].Value2 = "C";
                before.Copy(After: before);
            }
            var sheet = (X.Worksheet)book.Worksheets[2];
            before.Name = "拆分前";
            sheet.Name = "拆分填充后";
            ((X._Worksheet)sheet).Activate();
            Before(sheet);
            height = (double)sheet.Range["A2:A14"].Height;
            sheet.Range["A2:A14"].Select();
            app.DisplayAlerts = app.EnableEvents = app.ScreenUpdating = true;
            UnmergeFill.Run(app);
            Check(app.EnableEvents && app.ScreenUpdating && app.DisplayAlerts, "恢复原来开启的 Excel 开关");
            app.DisplayAlerts = false;
            Before(before);
            After(sheet, height);
            if (sample == null) book.SaveAs(path, X.XlFileFormat.xlOpenXMLWorkbook);
            else book.Save();
        } finally { book.Close(false); }
        book = app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true);
        try {
            Before((X.Worksheet)book.Worksheets[1]);
            After((X.Worksheet)book.Worksheets[2], height);
        } finally { book.Close(false); }
        Console.WriteLine("OK 保存重开 " + path);
    }
}
