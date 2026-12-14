using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Xml;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifyMergeIntoOne {
    static void Check(bool ok, string name) {
        if (!ok) throw new Exception(name);
        Console.WriteLine("OK " + name);
    }

    static void Button() {
        var ui = new XmlDocument();
        ui.LoadXml(new Ribbon().GetCustomUI(null));
        Check(ui.SelectNodes("//*[@id='chageGroup']/*[@id='mergeIntoOne' and @label='合并归一' and @onAction='Click']").Count == 1,
            "合并组中的合并归一按钮");
        foreach (int size in new[] {16, 32}) {
            using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("mergeIntoOne-" + size + ".png"))
            using (var image = new Bitmap(stream))
                Check(image.Width == size && image.Height == size, "内嵌图标 " + size);
        }
    }

    static void Result(X.Range cells, string expected, string name) {
        var first = (X.Range)cells.Cells[1, 1];
        Check(first.MergeArea.Address == cells.Address && object.Equals(first.Value2, expected) &&
            object.Equals(first.HasFormula, false) && object.Equals(cells.WrapText, true) &&
            Convert.ToInt32(cells.HorizontalAlignment) == (int)X.XlHAlign.xlHAlignCenter &&
            Convert.ToInt32(cells.VerticalAlignment) == (int)X.XlVAlign.xlVAlignCenter, name);
    }

    static void Reject(X.Application app, X.Range cells, string reason) {
        cells.Select();
        try { MergeIntoOne.Run(app); }
        catch (InvalidOperationException ex) {
            Check(ex.Message.Contains(reason), "拦截 " + reason + " / " + ex.Message);
            return;
        }
        throw new Exception("未拦截 " + reason);
    }

    static void Boundaries(X.Application app, X.Worksheet sheet) {
        app.EnableEvents = app.ScreenUpdating = app.DisplayAlerts = false;
        var rect = sheet.Range["D2:E5"];
        rect.ColumnWidth = 16;
        sheet.Range["D1"].Value2 = "表头";
        sheet.Range["D6"].Value2 = "选区下方";
        sheet.Range["E2"].Value2 = "第一行\n原有换行";
        sheet.Range["D3"].NumberFormat = "00000";
        sheet.Range["D3"].Value2 = 123;
        sheet.Range["E3"].NumberFormat = "yyyy-mm-dd";
        sheet.Range["E3"].Value2 = new DateTime(2026, 12, 14).ToOADate();
        sheet.Range["D4"].Value2 = 0;
        sheet.Range["E5"].Value2 = "  保留空格  ";
        sheet.Range["D2"].RowHeight = 27;
        double height = (double)rect.Height;
        rect.Select();
        MergeIntoOne.Run(app);
        Result(rect, "第一行\n原有换行\n00123\n2026-12-14\n0\n  保留空格  ", "矩形按行读取，跳过空白，保留换行、前导零、日期、零值和空格");
        Check((double)rect.Height == height && (string)sheet.Range["D1"].Value2 == "表头" &&
            (string)sheet.Range["D6"].Value2 == "选区下方", "自定义行高和上下边界");
        Check(!app.EnableEvents && !app.ScreenUpdating && !app.DisplayAlerts, "保留原来关闭的 Excel 开关");
        Reject(app, rect, "已有合并");
        var literal = sheet.Range["F2:F3"];
        literal.NumberFormat = "@";
        literal.Value2 = "=2+2";
        literal.Select();
        MergeIntoOne.Run(app);
        Result(literal, "=2+2\n=2+2", "等号开头的文本保持原样");
        var quoted = sheet.Range["F5:F6"];
        quoted.NumberFormat = "@";
        quoted.Value2 = "''编号";
        quoted.Select();
        MergeIntoOne.Run(app);
        Result(quoted, "'编号\n'编号", "保留开头的单引号");

        Reject(app, sheet.Range["G2"], "至少两个");
        Reject(app, sheet.Range["G2:G3,G5:G6"], "连续");
        Reject(app, sheet.Range["G:G"], "整列");
        Reject(app, sheet.Range["G2:G6"], "没有可合并");
        var target = sheet.Range["G2:G6"];
        target.Value2 = "原文";
        sheet.Range["G6"].Formula = "=1+1";
        Reject(app, target, "公式");
        Check((string)sheet.Range["G6"].Formula == "=1+1" && (string)sheet.Range["G2"].Value2 == "原文",
            "遇到公式保留整段数据");
        sheet.Range["G6"].Value2 = "末行";
        sheet.Range["G4"].EntireRow.Hidden = true;
        Reject(app, target, "隐藏");
        sheet.Range["G4"].EntireRow.Hidden = false;
        sheet.Protect();
        Reject(app, target, "保护");
        sheet.Unprotect();
        sheet.Range["G6"].AddComment("备注");
        Reject(app, target, "备注");
        Check(object.Equals(target.MergeCells, false) && (string)sheet.Range["G6"].Value2 == "末行", "拦截时不改变选区");

        var many = sheet.Range["H2:H256"];
        many.Value2 = "行";
        Reject(app, many, "253");
        var limit = sheet.Range["H2:H255"];
        sheet.Range["H255"].Value2 = "行\n行";
        Reject(app, limit, "253");
        sheet.Range["H255"].Value2 = "行";
        limit.Select();
        MergeIntoOne.Run(app);
        Result(limit, string.Join("\n", Enumerable.Repeat("行", 254)), "253 个换行符完整保留");
        var longText = sheet.Range["I2:I3"];
        string half = new string('甲', 16383);
        longText.Value2 = half;
        sheet.Range["I3"].Value2 = half + "乙";
        Reject(app, longText, "32,767");
        Check((string)sheet.Range["I2"].Value2 == half && (string)sheet.Range["I3"].Value2 == half + "乙" &&
            object.Equals(longText.MergeCells, false), "超长内容没有被截断或覆盖");
        sheet.Range["I3"].Value2 = half;
        longText.Select();
        MergeIntoOne.Run(app);
        Result(longText, half + "\n" + half, "32,767 个字符完整保留");
    }

    static void Example(X.Worksheet sheet, string expected, double height) {
        var cells = sheet.Range["A2:A16"];
        Result(cells, expected, "A2:A16 归为一格，4 个 a、7 个 b、4 个 c 各占一行，水平和垂直居中");
        Check((double)cells.Height == height && (double)sheet.Range["A2"].RowHeight == (double)sheet.Range["A16"].RowHeight &&
            (string)sheet.Range["A1"].Value2 == "部门" && object.Equals(sheet.Range["A1"].MergeCells, false) &&
            object.Equals(sheet.Range["C2:C16"].MergeCells, false) &&
            string.Join("\n", ((object[,])sheet.Range["C2:C16"].Value2).Cast<string>()) == expected,
            "标题、行高和对照列保持原样");
    }

    internal static void Run(X.Application app) {
        Button();
        Console.WriteLine("Excel " + app.Version + " " + app.OperatingSystem);
        var book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try { Boundaries(app, (X.Worksheet)book.Worksheets[1]); }
        finally { book.Close(false); }

        string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "验收");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "合并归一-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".xlsx");
        string expected = "a\na\na\na\nb\nb\nb\nb\nb\nb\nb\nc\nc\nc\nc";
        double height;
        book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try {
            var sheet = (X.Worksheet)book.Worksheets[1];
            sheet.Name = "合并归一";
            sheet.Range["A1"].Value2 = "部门";
            sheet.Range["C1"].Value2 = "合并前";
            sheet.Range["A:A,C:C"].ColumnWidth = 12;
            sheet.Range["B:B"].ColumnWidth = 3;
            sheet.Range["A2:A5"].Value2 = "a";
            sheet.Range["A6:A12"].Value2 = "b";
            sheet.Range["A13:A16"].Value2 = "c";
            var cells = sheet.Range["A2:A16"];
            sheet.Range["C2:C16"].Value2 = cells.Value2;
            height = (double)cells.Height;
            cells.Select();
            app.EnableEvents = app.ScreenUpdating = app.DisplayAlerts = true;
            MergeIntoOne.Run(app);
            Check(app.EnableEvents && app.ScreenUpdating && app.DisplayAlerts, "恢复原来开启的 Excel 开关");
            app.DisplayAlerts = false;
            Example(sheet, expected, height);
            book.SaveAs(path, X.XlFileFormat.xlOpenXMLWorkbook);
        } finally { book.Close(false); }
        book = app.Workbooks.Open(path, ReadOnly: true);
        try { Example((X.Worksheet)book.Worksheets[1], expected, height); }
        finally { book.Close(false); }
        Console.WriteLine("OK 保存重开 " + path);
    }
}
