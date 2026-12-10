using System;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

internal static class VerifyHyperlinks {
    private static void Check(bool ok, string message) {
        if (!ok) throw new InvalidOperationException(message);
    }

    internal static void Run(Excel.Application app) {
        var book = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
        try {
            var sheet = (Excel.Worksheet)book.Worksheets[1];
            var other = (Excel.Worksheet)book.Worksheets.Add();
            sheet.Name = "课程清单";
            other.Name = "目录";
            other.Hyperlinks.Add(other.Range["A1"], "", "'课程清单'!A1", TextToDisplay: "打开课程");
            other.Range["B1"].Formula = "=HYPERLINK(\"#A1\",\"保留\")";
            sheet.Hyperlinks.Add(sheet.Range["A1"], "https://example.invalid", TextToDisplay: "课程网址");
            sheet.Range["A1"].Font.Bold = true;
            sheet.Range["A1"].Interior.Color = 0x62CCAA;
            sheet.Range["A2:B2"].Merge();
            sheet.Hyperlinks.Add(sheet.Range["A2"], "", "'目录'!A1", TextToDisplay: "返回目录");
            var shape = sheet.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 5, 5, 72, 30);
            shape.TextFrame.Characters().Text = "打开资料";
            sheet.Hyperlinks.Add(shape, "https://example.invalid");
            sheet.Range["B1"].Value2 = 7;
            sheet.Range["C1"].Formula = "=HYPERLINK(\"#A1\",TEXT(B1,\"000\"))";
            sheet.Range["C2"].Formula = "=IF(TRUE,HYPERLINK(CONCATENATE(\"#\",\"B1\")),\"x\")";
            sheet.Range["C3"].Formula = "=\"HYPERLINK(\"\"x\"\")\"";
            string literal = (string)sheet.Range["C3"].Formula;
            sheet.Range["D1"].Formula = "=B1*2";
            sheet.Range["D2:D3"].FormulaArray = "=HYPERLINK(\"#A1\",ROW(D2:D3))";
            sheet.Range["E1"].Formula = "=HYPERLINK(\"#A1\",HYPERLINK(\"#B1\",\"a,b\"\"\"))";
            sheet.Range["E2"].Formula = "=HYPERLINK(\"#A1\",\"=1+1\")";
            sheet.Range["E3"].Formula = "=HYPERLINK(NA(),\"标签\")";
            sheet.Range["E4"].Formula = "=HYPERLINK(REPT(\"X\",300),\"标签\")";
            sheet.Range["E5"].Formula = "=HYPERLINK(\"#A1\",\"https://example.invalid/test\")";
            bool supportsSpill = object.Equals(app.Evaluate("SUM(SEQUENCE(2))"), 3d);
            if (supportsSpill) {
                ((dynamic)sheet.Range["F1"]).Formula2 = "=HYPERLINK(\"#A1\",IF(SEQUENCE(2)=1,\"007\",NA()))";
                Check((bool)((dynamic)sheet.Range["F1"]).HasSpill, "动态数组测试数据未展开");
            }
            sheet.Select();
            other.Select(false);
            bool events = app.EnableEvents, autoFill = app.AutoCorrect.AutoFillFormulasInLists;

            Check(SheetHyperlinks.Remove(sheet, count => false) == null && sheet.Hyperlinks.Count == 3 &&
                (bool)sheet.Range["C1"].HasFormula, "取消后仍修改了工作表");
            SheetHyperlinks.Remove(sheet, count => true);
            Check(sheet.Hyperlinks.Count == 0, "当前工作表仍有链接");
            Check((string)sheet.Range["A1"].Value2 == "课程网址" && (bool)sheet.Range["A1"].Font.Bold &&
                Convert.ToInt32(sheet.Range["A1"].Interior.Color) == 0x62CCAA, "文字或格式发生变化");
            Check((string)sheet.Range["A2"].Value2 == "返回目录" && (bool)sheet.Range["A2:B2"].MergeCells,
                "合并单元格发生变化");
            Check(sheet.Shapes.Count == 1 && shape.TextFrame.Characters().Text == "打开资料", "图形发生变化");
            Check((string)sheet.Range["C1"].Value2 == "007" && (string)sheet.Range["C2"].Value2 == "#B1" &&
                (string)sheet.Range["E1"].Value2 == "a,b\"" && (string)sheet.Range["E2"].Value2 == "=1+1",
                "链接公式显示结果发生变化");
            Check((string)sheet.Range["C3"].Formula == literal && (string)sheet.Range["D1"].Formula == "=B1*2",
                "非链接公式发生变化");
            Check(!(bool)sheet.Range["D2"].HasArray && Convert.ToDouble(sheet.Range["D2"].Value2) == 2 &&
                Convert.ToDouble(sheet.Range["D3"].Value2) == 3, "数组结果发生变化");
            Check((int)sheet.Range["E3"].Value2 == unchecked((int)0x800A07FA) &&
                (int)sheet.Range["E4"].Value2 == unchecked((int)0x800A07DF), "Excel 错误类型发生变化");
            Check((string)sheet.Range["E5"].Value2 == "https://example.invalid/test", "网址文本发生变化");
            if (supportsSpill)
                Check(!(bool)sheet.Range["F1"].HasFormula && (string)sheet.Range["F1"].Value2 == "007" &&
                    (int)sheet.Range["F2"].Value2 == unchecked((int)0x800A07FA), "动态数组转值有误");
            foreach (string address in new[] { "C1", "C2", "D2", "E1", "E2" })
                Check(!(bool)sheet.Range[address].HasFormula, address + " 仍有链接函数");
            sheet.Range["B1"].Value2 = 9;
            Check((string)sheet.Range["C1"].Value2 == "007" && Convert.ToDouble(sheet.Range["D1"].Value2) == 18,
                "链接结果或普通公式重新计算有误");
            Check(other.Hyperlinks.Count == 1 && ((string)other.Range["B1"].Formula).Contains("HYPERLINK(") &&
                app.ActiveWindow.SelectedSheets.Count == 2, "同组的其他工作表或选中状态发生变化");
            Check(app.EnableEvents == events && app.AutoCorrect.AutoFillFormulasInLists == autoFill,
                "Excel 全局设置发生变化");
            Check(SheetHyperlinks.Remove(sheet, count => false).Contains("没有"), "重复执行未提示无链接");
            sheet.Select();
            sheet.Protect();
            Check(SheetHyperlinks.Remove(sheet, count => false).Contains("受保护"), "缺少工作表保护提示");
            Check(SheetHyperlinks.Remove(null, count => false).Contains("切换"), "缺少图表页提示");
            Console.WriteLine("通过：外链、表内导航、图形、合并格、格式、链接公式与数组、同组其他工作表、重复运行和保护提示。");
            if (supportsSpill) Console.WriteLine("通过：动态数组中的前导零文本及 Excel 错误值。");
        } finally {
            book.Close(false);
        }
    }
}
