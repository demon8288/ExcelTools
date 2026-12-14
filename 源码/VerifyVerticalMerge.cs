using System;
using System.IO;
using System.Xml;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifyVerticalMerge {
    static void Check(bool ok, string name) {
        if (!ok) throw new Exception(name);
        Console.WriteLine("OK " + name);
    }

    static void Button() {
        var ui = new XmlDocument();
        ui.LoadXml(new Ribbon().GetCustomUI(null));
        var buttons = ui.SelectNodes("//*[@id='chageGroup']/*[@id='mergeVertical' and @label='纵向合并' and @onAction='Click']");
        Check(buttons.Count == 1, "合并组中的纵向合并按钮");
        foreach (int size in new[] {16, 32}) {
            using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("mergeVertical-" + size + ".png"))
            using (var icon = new System.Drawing.Bitmap(stream))
                Check(icon.Width == size && icon.Height == size, "内嵌图标 " + size);
        }
    }

    static void Block(X.Worksheet sheet, string address, object value) {
        var expected = sheet.Range[address];
        var first = (X.Range)expected.Cells[1, 1];
        var actual = first.MergeArea;
        Check(actual.Address == expected.Address && object.Equals(first.Value2, value) &&
            Convert.ToInt32(actual.HorizontalAlignment) == (int)X.XlHAlign.xlHAlignCenter &&
            Convert.ToInt32(actual.VerticalAlignment) == (int)X.XlVAlign.xlVAlignCenter,
            sheet.Name + " " + address + " 值、范围及双向居中");
    }

    static void Example(X.Application app, X.Worksheet sheet, bool repeat) {
        sheet.Name = repeat ? "逐行重复" : "下方留空";
        ((X._Worksheet)sheet).Activate();
        sheet.Range["A1"].Value2 = "部门";
        sheet.Range["A1"].HorizontalAlignment = X.XlHAlign.xlHAlignLeft;
        sheet.Range["C1"].Value2 = "合并前";
        sheet.Range["A:A,C:C"].ColumnWidth = 12;
        sheet.Range["B:B"].ColumnWidth = 3;
        var target = sheet.Range["A2:A14"];
        var data = new object[13, 1];
        for (int i = 0; i < 13; i++)
            if (repeat || i == 0 || i == 3 || i == 8) data[i, 0] = i < 3 ? "A" : i < 8 ? "B" : "C";
        target.Value2 = data;
        sheet.Range["C2:C14"].Value2 = data;
        sheet.Range["A2:A14,C2:C14"].Borders.LineStyle = X.XlLineStyle.xlContinuous;
        target.Select();
        app.DisplayAlerts = app.ScreenUpdating = app.EnableEvents = repeat;
        Check(VerticalMerge.Run(app) == 3, sheet.Name + " 合并为三组");
        Check(app.DisplayAlerts == repeat && app.EnableEvents == repeat && app.ScreenUpdating == repeat,
            "Excel 提示、事件及屏幕刷新恢复原状");
        app.DisplayAlerts = false;
        CheckExample(sheet, repeat);
    }

    static void CheckExample(X.Worksheet sheet, bool repeat) {
        Block(sheet, "A2:A4", "A");
        Block(sheet, "A5:A9", "B");
        Block(sheet, "A10:A14", "C");
        var title = sheet.Range["A1"];
        Check((string)title.Value2 == "部门" && object.Equals(title.MergeCells, false) &&
            Convert.ToInt32(title.HorizontalAlignment) == (int)X.XlHAlign.xlHAlignLeft &&
            object.Equals(sheet.Range["C2:C14"].MergeCells, false) &&
            object.Equals(sheet.Range["C3"].Value2, repeat ? "A" : null), "标题和选区外的数据不变");
        var borders = sheet.Range["A5:A9"].Borders;
        foreach (var edge in new[] {X.XlBordersIndex.xlEdgeTop, X.XlBordersIndex.xlEdgeBottom,
                                    X.XlBordersIndex.xlEdgeLeft, X.XlBordersIndex.xlEdgeRight})
            if (Convert.ToInt32(borders[edge].LineStyle) != (int)X.XlLineStyle.xlContinuous)
                throw new Exception("缺少边框 " + edge);
        Check(Convert.ToInt32(borders[X.XlBordersIndex.xlInsideHorizontal].LineStyle) == (int)X.XlLineStyle.xlLineStyleNone,
            "保留外框并消除内部横线");
    }

    static void Reject(X.Application app, X.Range selected, string reason) {
        selected.Select();
        try { VerticalMerge.Run(app); }
        catch (InvalidOperationException ex) {
            Check(ex.Message.Contains(reason), "拦截 " + reason + " / " + ex.Message);
            return;
        }
        throw new Exception("未拦截 " + reason);
    }

    static void Boundaries(X.Application app, X.Worksheet sheet) {
        ((X._Worksheet)sheet).Activate();
        sheet.Range["D4:D14"].Value2 = new object[,] {
            {"A"}, {null}, {"A"}, {null}, {"A"}, {"B"}, {"A"}, {"A"}, {0}, {null}, {0}
        };
        sheet.Range["D5:D13"].Select();
        Check(VerticalMerge.Run(app) == 3, "混合重复值和空白");
        Block(sheet, "D6:D8", "A");
        Block(sheet, "D10:D11", "A");
        Block(sheet, "D12:D13", 0d);
        Check(object.Equals(sheet.Range["D4:D5"].MergeCells, false) && sheet.Range["D5"].Value2 == null &&
            object.Equals(sheet.Range["D9"].MergeCells, false) && object.Equals(sheet.Range["D14"].MergeCells, false),
            "跳过开头空白、单独的值及选区上下相同值");
        Reject(app, sheet.Range["D5:D13"], "已有合并");
        sheet.Range["E2:E5"].Select();
        Check(VerticalMerge.Run(app) == 0, "空白列保持原状");
        sheet.Range["E2:E5"].Value2 = new object[,] {{"A"}, {"a"}, {"A "}, {"A"}};
        Check(VerticalMerge.Run(app) == 0, "大小写、空格及非连续同值分开");
        sheet.Range["F2:F3"].NumberFormat = "00000";
        sheet.Range["F2:F3"].Value2 = 123;
        sheet.Range["F2:F3"].Select();
        Check(VerticalMerge.Run(app) == 1 && (string)sheet.Range["F2"].Text == "00123", "保留前导零");

        var target = sheet.Range["G2:G6"];
        target.Value2 = "同值";
        Reject(app, sheet.Range["G2:H6"], "一列");
        Reject(app, sheet.Range["G2:G3,G5:G6"], "连续");
        Reject(app, sheet.Range["G:G"], "整列");
        Reject(app, sheet.Range["G2"], "至少两个");
        sheet.Range["G6"].Formula = "=\"\"";
        Reject(app, target, "公式");
        sheet.Range["G6"].Value2 = "同值";
        foreach (string cell in new[] {"G6", "G4", "G2"}) {
            sheet.Range[cell].EntireRow.Hidden = true;
            Reject(app, target, "隐藏");
            sheet.Range[cell].EntireRow.Hidden = false;
        }
        sheet.Range["I2:I6"].Value2 = "同值";
        sheet.Range["I6"].AddComment("保留这条备注");
        Reject(app, sheet.Range["I2:I6"], "备注");
        sheet.Range["J2:J6"].Value2 = "同值";
        sheet.Hyperlinks.Add(sheet.Range["J6"], "", "A1");
        Reject(app, sheet.Range["J2:J6"], "超链接");
        try {
            ((dynamic)sheet.Range["K1"]).Formula2 = "=SEQUENCE(3)";
            if ((string)sheet.Range["K3"].Text == "3")
                Reject(app, sheet.Range["K2:K5"], "数组");
            sheet.Range["L2:L6"].Value2 = "同值";
            ((dynamic)sheet.Range["L6"]).AddCommentThreaded("保留这条批注");
            Reject(app, sheet.Range["L2:L6"], "批注");
        } catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) {
            Console.WriteLine("跳过当前 Excel 不支持的动态数组或批注测试");
        }
        sheet.Protect();
        Reject(app, target, "保护");
        sheet.Unprotect();
        sheet.Range["G5"].Value2 = "表头";
        sheet.ListObjects.Add(X.XlListObjectSourceType.xlSrcRange, sheet.Range["G5:G6"], Type.Missing, X.XlYesNoGuess.xlYes);
        Reject(app, target, "Excel 表格");
        Check(object.Equals(target.MergeCells, false) && (string)sheet.Range["G3"].Value2 == "同值",
            "后半段不合适时前半段也未合并");
    }

    internal static void Run(X.Application app) {
        Button();
        Console.WriteLine("Excel " + app.Version + " " + app.OperatingSystem);
        string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "验收");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "纵向合并-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".xlsx");
        var book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try { Boundaries(app, (X.Worksheet)book.Worksheets[1]); }
        finally { book.Close(false); }
        book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try {
            var first = (X.Worksheet)book.Worksheets[1];
            var second = (X.Worksheet)book.Worksheets.Add(After: first);
            Example(app, first, false);
            Example(app, second, true);
            ((X._Worksheet)first).Activate();
            book.SaveAs(path, X.XlFileFormat.xlOpenXMLWorkbook);
        } finally { book.Close(false); }
        book = app.Workbooks.Open(path, ReadOnly: true);
        try {
            CheckExample((X.Worksheet)book.Worksheets[1], false);
            CheckExample((X.Worksheet)book.Worksheets[2], true);
            Console.WriteLine("OK 保存重开 " + path);
        } finally { book.Close(false); }
    }
}
