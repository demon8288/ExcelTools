using System;
using System.Drawing;
using System.IO;
using System.Xml;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifySplitLines {
    const string ExampleText = "a\na\na\na\nb\nb\nb\nb\nb\nb\nb\nc\nc\nc\nc";

    static void Check(bool ok, string name) {
        if (!ok) throw new Exception(name);
        Console.WriteLine("OK " + name);
    }

    static void Button() {
        var ui = new XmlDocument();
        ui.LoadXml(new Ribbon().GetCustomUI(null));
        Check(ui.SelectNodes("//*[@id='chageSplit']/*[@id='splitLines' and @label='拆分成行' and @onAction='Click']").Count == 1,
            "拆分组中的拆分成行按钮");
        foreach (int size in new[] {16, 32}) {
            using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("splitLines-" + size + ".png"))
            using (var image = new Bitmap(stream))
                Check(image.Width == size && image.Height == size, "内嵌图标 " + size);
        }
    }

    static void Reject(X.Application app, X.Range selected, string reason) {
        selected.Select();
        try { SplitLines.Run(app); }
        catch (InvalidOperationException ex) {
            Check(ex.Message.Contains(reason), "拦截 " + reason + " / " + ex.Message);
            return;
        }
        throw new Exception("未拦截 " + reason);
    }

    static void Values(X.Range range, string expected) {
        string[] lines = expected.Split('\n');
        var data = (object[,])range.Value2;
        Check(object.Equals(range.MergeCells, false) && object.Equals(range.HasFormula, false) &&
            data.GetLength(0) == lines.Length && data.GetLength(1) == 1, range.Address + " 已拆成独立单元格且没有公式");
        for (int i = 0; i < lines.Length; i++)
            if (!object.Equals(data[i + 1, 1], lines[i].Length == 0 ? null : lines[i]))
                throw new Exception(range.Address + " 第 " + (i + 1) + " 项不符");
        Console.WriteLine("OK " + range.Address + " 逐行内容与顺序");
    }

    static void Boundaries(X.Application app, X.Worksheet sheet) {
        app.DisplayAlerts = app.EnableEvents = app.ScreenUpdating = false;
        const string plain = "00123\n=1+2\n\n'编号\n 同值 \n 同值 \n0\n";
        sheet.Range["A2"].Value2 = plain;
        sheet.Range["A10"].Value2 = "下方";
        sheet.Range["A2"].Select();
        SplitLines.Run(app);
        Values(sheet.Range["A2:A9"], plain);
        Check((string)sheet.Range["A10"].Value2 == "下方" && !app.DisplayAlerts && !app.EnableEvents &&
            !app.ScreenUpdating, "普通单元格、前导零、等号、空行、重复、首尾空格和原来关闭的开关");

        sheet.Range["C2:C6"].Merge();
        sheet.Range["C2"].Value2 = "甲\r\n乙\r丙";
        sheet.Range["C2"].Select();
        SplitLines.Run(app);
        Values(sheet.Range["C2:C6"], "甲\n乙\n丙\n\n");
        sheet.Range["E2:F3"].Merge();
        sheet.Range["E2"].Value2 = "甲\n乙\n丙";
        sheet.Range["F4"].Value2 = "旁列";
        sheet.Range["E2"].Select();
        SplitLines.Run(app);
        Values(sheet.Range["E2:E4"], "甲\n乙\n丙");
        Check((string)sheet.Range["F4"].Value2 == "旁列" && object.Equals(sheet.Range["E2:F3"].MergeCells, false),
            "跨列合并格沿首列向下拆分，保留相邻内容");

        var merged = sheet.Range["G2:G3"];
        merged.Merge();
        sheet.Range["G2"].Value2 = "甲\n乙\n丙";
        sheet.Range["G4"].Value2 = "已占用";
        Reject(app, merged, "G4");
        Check((string)sheet.Range["G4"].Value2 == "已占用", "不覆盖下方数据");
        sheet.Range["G4"].Formula = "=\"\"";
        Reject(app, merged, "G4");
        Check((string)sheet.Range["G4"].Formula == "=\"\"" && object.Equals(merged.MergeCells, true) &&
            (string)sheet.Range["G2"].Value2 == "甲\n乙\n丙", "保留结果为空的公式、原合并和原文");
        sheet.Range["H2"].Value2 = "首行\n下一行";
        sheet.Range["H3:H4"].Merge();
        Reject(app, sheet.Range["H2"], "H3");
        sheet.Range["I2"].Value2 = "第一行\n第二行\n第三行";
        sheet.Range["I4"].EntireRow.Hidden = true;
        Reject(app, sheet.Range["I2"], "隐藏");
        sheet.Range["I4"].EntireRow.Hidden = false;
        sheet.Range["I3"].AddComment("备注");
        Reject(app, sheet.Range["I2"], "备注");
        sheet.Range["J2"].Formula = "=\"甲\"&CHAR(10)&\"乙\"";
        Reject(app, sheet.Range["J2"], "公式");
        sheet.Range["K2:K3"].Merge();
        sheet.Range["K2"].Value2 = "没有实际换行符的长文本";
        sheet.Range["K2"].WrapText = true;
        Reject(app, sheet.Range["K2"], "没有换行符");
        Check(object.Equals(sheet.Range["K2:K3"].MergeCells, true), "自动折行保持原合并");
        Reject(app, sheet.Range["A2:A4"], "只选中一个");
        Reject(app, sheet.Range["A2,A5"], "只选中一个");
        sheet.Protect();
        Reject(app, merged, "保护");
        sheet.Unprotect();
        var last = (X.Range)sheet.Cells[sheet.Rows.Count, 12];
        last.Value2 = "甲\n乙";
        Reject(app, last, "剩余行数");
    }

    static void Example(X.Worksheet sheet, double height) {
        var output = sheet.Range["A2:A16"];
        Values(output, ExampleText);
        Values(sheet.Range["C2:C16"], ExampleText);
        Check((string)sheet.Range["A1"].Value2 == "部门" && (double)output.Height == height &&
            Convert.ToInt32(output.HorizontalAlignment) == (int)X.XlHAlign.xlHAlignLeft &&
            object.Equals(output.WrapText, false), "15 项恢复为 4 个 a、7 个 b、4 个 c，靠左显示，保留标题、行高与对照列");
    }

    internal static void Run(X.Application app, string sample) {
        Button();
        Console.WriteLine("Excel " + app.Version + " " + app.OperatingSystem);
        var book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try { Boundaries(app, (X.Worksheet)book.Worksheets[1]); }
        finally { book.Close(false); }
        string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "验收");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "拆分成行-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".xlsx");
        if (sample != null) {
            File.Copy(Path.GetFullPath(sample), path);
            book = app.Workbooks.Open(path, UpdateLinks: 0);
        } else book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        double height;
        try {
            var sheet = (X.Worksheet)book.Worksheets[1];
            if (sample == null) {
                sheet.Range["A1"].Value2 = "部门";
                sheet.Range["A2:A16"].Merge();
                sheet.Range["A2"].Value2 = ExampleText;
                sheet.Range["C2:C5"].Value2 = "a";
                sheet.Range["C6:C12"].Value2 = "b";
                sheet.Range["C13:C16"].Value2 = "c";
            }
            Check(sheet.Range["A2"].MergeArea.Address == "$A$2:$A$16" &&
                (string)sheet.Range["A2"].Value2 == ExampleText, "原始合并格及 15 行原文");
            height = (double)sheet.Range["A2:A16"].Height;
            sheet.Copy(After: sheet);
            ((X.Worksheet)book.Worksheets[2]).Name = "拆分前";
            sheet.Name = "拆分后";
            ((X._Worksheet)sheet).Activate();
            sheet.Range["A2"].Select();
            app.DisplayAlerts = app.EnableEvents = app.ScreenUpdating = true;
            SplitLines.Run(app);
            Check(app.DisplayAlerts && app.EnableEvents && app.ScreenUpdating, "恢复原来开启的 Excel 开关");
            app.DisplayAlerts = false;
            Example(sheet, height);
            if (sample == null) book.SaveAs(path, X.XlFileFormat.xlOpenXMLWorkbook);
            else book.Save();
        } finally { book.Close(false); }
        book = app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true);
        try {
            Example((X.Worksheet)book.Worksheets[1], height);
            var before = (X.Worksheet)book.Worksheets[2];
            Check((string)before.Range["A2"].Value2 == ExampleText && before.Range["A2"].MergeArea.Address == "$A$2:$A$16",
                "保留拆分前工作表");
        } finally { book.Close(false); }
        Console.WriteLine("OK 保存重开 " + path);
    }
}
