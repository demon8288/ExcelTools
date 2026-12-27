using System;
using System.Linq;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

// 仅在调用方创建的独立空白表中执行，不使用当前活动工作簿或选区。
internal static class VerifyColorStats {
    const int Yellow = 0x00FFFF, Red = 0x0000FF, Green = 0x008000, White = 0xFFFFFF;
    static readonly bool[] All = { true, true, true, true, true, true, true };
    static readonly bool[] Sum = { false, false, false, true, false, false, false };

    static void Check(bool ok, string name) {
        if (!ok) throw new Exception("颜色统计未通过：" + name);
        Console.WriteLine("OK 颜色统计 " + name);
    }

    static double Total(Excel.Range source, int? fill, int? font, bool displayed, bool visible) {
        int skipped;
        object[,] result = ColorStats.Calculate(source, fill, font, displayed, visible, Sum, false, out skipped);
        if (result.Length != 1 || skipped != 0) throw new Exception("单项求和大小或跳过数量错误");
        return Convert.ToDouble(result[0, 0]);
    }

    static void Reject(Excel.Range source, int? fill, int? font, bool[] metrics, string reason) {
        int skipped;
        try {
            ColorStats.Calculate(source, fill, font, true, true, metrics, false, out skipped);
        } catch (InvalidOperationException ex) {
            Check(ex.Message.Contains(reason), "拒绝无效设置：" + reason);
            return;
        }
        throw new Exception("未拒绝无效设置：" + reason);
    }

    static void CheckIntersection(Excel.Worksheet sheet) {
        Excel.Range source = sheet.Range["A2:A4"];
        source.Value2 = new object[,] { { 100 }, { 200 }, { 300 } };
        source.Interior.Color = Yellow;
        sheet.Range["A3"].Interior.Color = White;
        sheet.Range["A2"].Font.Color = 0;
        sheet.Range["A3:A4"].Font.Color = Red;
        int fill = ColorStats.Sample(sheet.Range["A2"], false, true);
        int font = ColorStats.Sample(sheet.Range["A3"], true, true);
        Check(Total(source, fill, null, true, true) == 400 &&
            Total(source, null, font, true, true) == 500 &&
            Total(source, fill, font, true, true) == 300,
            "独立取样，黄底合计 400、红字合计 500、黄底红字合计 300");
        int skipped;
        object[,] report = ColorStats.Calculate(source, fill, font, true, true, All, true, out skipped);
        double[] expected = { 1, 1, 1, 300, 300, 300, 300 };
        Check(skipped == 0 && report.GetLength(0) == 2 && report.GetLength(1) == 7 &&
            Enumerable.Range(0, 7).All(i => (string)report[0, i] == ColorStats.Labels[i] &&
                expected[i].Equals(report[1, i])), "双选七项共用一组结果，匹配单元格计一次");
        object[,] none = ColorStats.Calculate(sheet.Range["A2:A3"], fill, font, true, true, All, false, out skipped);
        Check(skipped == 0 && Enumerable.Range(0, 4).All(i => 0d.Equals(none[0, i])) &&
            Enumerable.Range(4, 3).All(i => "无数值".Equals(none[0, i])), "两格分别符合一个条件时交集为空");
        Reject(source, null, null, Sum, "填充颜色");
        Reject(source, fill, ColorStats.NoFill, Sum, "目标颜色");
        Reject(source, fill, font, new bool[7], "统计项目");
    }

    internal static void Run(Excel.Application app, Excel.Worksheet sheet) {
        CheckIntersection(sheet);
        Excel.Range source = sheet.Range["B2:B6"];
        source.Value2 = new object[,] { { 100 }, { 200 }, { 300 }, { "待核对" }, { null } };
        source.Interior.Color = Yellow;
        sheet.Range["B2:B3"].Font.Color = Red;
        sheet.Range["B4:B6"].Font.Color = Green;
        int skipped;
        object[,] report = ColorStats.Calculate(source, Yellow, null, true, true, All, true, out skipped);
        double[] expected = { 5, 4, 3, 600, 200, 300, 100 };
        Check(skipped == 0 && report.GetLength(0) == 2 && report.GetLength(1) == 7 &&
            Enumerable.Range(0, 7).All(i => (string)report[0, i] == ColorStats.Labels[i] &&
                Convert.ToDouble(report[1, i]) == expected[i]), "同色含空白、非空含文本、七项顺序和表头");
        Check(ColorStats.Sample(sheet.Range["B2"], true, true) == Red &&
            ColorStats.Colors(source, true, true, true).OrderBy(x => x).SequenceEqual(new[] { Red, Green }) &&
            Total(source, null, Red, true, true) == 300, "字体样本、自动列色与字体求和独立于底色");
        object[,] withBlank = ColorStats.Calculate(source, Yellow, Green, true, true, All, false, out skipped);
        Check(skipped == 0 && 3d.Equals(withBlank[0, 0]) && 2d.Equals(withBlank[0, 1]) &&
            1d.Equals(withBlank[0, 2]) && 300d.Equals(withBlank[0, 3]), "双选同色含空白，非空与数字分别计数");
        sheet.Range["B2"].Interior.Color = Green;
        Check(Total(source, Yellow, null, true, true) == 500 && Convert.ToDouble(report[1, 3]) == 600,
            "重新读取颜色，已有结果不变");

        sheet.Range["D2"].Interior.Color = White;
        Check(ColorStats.Sample(sheet.Range["D2"], false, true) == White &&
            ColorStats.Sample(sheet.Range["D3"], false, true) == ColorStats.NoFill &&
            ColorStats.Colors(sheet.Range["D2:D3"], false, false, true).Length == 2,
            "白色填充不等于无填充");
        var shades = sheet.Range["D2:D3"];
        shades.Value2 = new object[,] { { 10 }, { 20 } };
        shades.Font.Color = Red;
        Check(Total(shades, White, Red, true, true) == 10 &&
            Total(shades, ColorStats.NoFill, Red, true, true) == 20 &&
            Total(shades, null, Red, true, true) == 30, "白色、无填充、未勾选填充三者有别");
        Excel.Range numbers = sheet.Range["F2:G4"];
        numbers.Interior.Color = Yellow;
        numbers.Value2 = new object[,] { { 0, -2 }, { 1, "文本" }, { true, null } };
        sheet.Range["G4"].Formula = "=2+3";
        sheet.Range["G4"].Calculate();
        object[,] reduced = ColorStats.Calculate(numbers, Yellow, null, false, true,
            new[] { false, false, true, true, true, false, true }, false, out skipped);
        Check(reduced.GetLength(0) == 1 && reduced.GetLength(1) == 4 &&
            Convert.ToDouble(reduced[0, 0]) == 4 && Convert.ToDouble(reduced[0, 1]) == 4 &&
            Convert.ToDouble(reduced[0, 2]) == 1 && Convert.ToDouble(reduced[0, 3]) == -2,
            "矩形区域、零、负数、文本、逻辑值、公式、无表头多选");
        object[,] empty = ColorStats.Calculate(sheet.Range["G3"], Yellow, null, true, true,
            All, false, out skipped);
        Check(Convert.ToDouble(empty[0, 0]) == 1 && Convert.ToDouble(empty[0, 2]) == 0 &&
            (string)empty[0, 4] == "无数值", "单一非数字单元格不扩展选区");

        Excel.Range rule = sheet.Range["I2"];
        rule.Value2 = 100;
        rule.Interior.Color = Yellow;
        rule.Font.Color = Green;
        sheet.Range["I3"].Value2 = 200;
        sheet.Range["I3"].Interior.Color = Red;
        sheet.Range["I3"].Font.Color = Red;
        Excel.FormatCondition condition = (Excel.FormatCondition)rule.FormatConditions.Add(
            Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlGreater, "0");
        condition.Interior.Color = Red;
        condition.Font.Color = Red;
        rule.Calculate();
        Excel.Range pair = sheet.Range["I2:I3"];
        foreach (bool font in new[] { false, true }) {
            int original = font ? Green : Yellow;
            Check(ColorStats.Sample(rule, font, false) == original && ColorStats.Sample(rule, font, true) == Red &&
                ColorStats.Colors(pair, font, false, true).Length == 2 &&
                ColorStats.Colors(pair, font, true, true).SequenceEqual(new[] { Red }),
                (font ? "字体" : "填充") + "条件格式开关控制样本、列色和统计");
        }
        Check(Total(pair, null, Red, true, true) == 300 && Total(pair, null, Red, false, true) == 200 &&
            Total(pair, Red, null, true, true) == 300 && Total(pair, Red, null, false, true) == 200 &&
            Total(pair, Red, Red, true, true) == 300 && Total(pair, Red, Red, false, true) == 200 &&
            Total(pair, Yellow, Green, false, true) == 100 && Total(pair, Yellow, Red, true, true) == 0,
            "相同或不同目标颜色均按两个独立属性判断，条件格式开关同时生效");

        Excel.Range mixed = sheet.Range["K2"];
        mixed.Value2 = "双色";
        mixed.Interior.Color = Yellow;
        mixed.Font.Color = Red;
        mixed.Characters[2, 1].Font.Color = Green;
        foreach (bool displayed in new[] { false, true }) {
            object[,] result = ColorStats.Calculate(mixed, null, Red, displayed, true, All, false, out skipped);
            Check(skipped == 1 && Convert.ToDouble(result[0, 0]) == 0 &&
                ColorStats.Sample(mixed, false, displayed) == Yellow,
                "多字色跳过但仍可识别底色，显示格式=" + displayed);
            result = ColorStats.Calculate(mixed, Yellow, Red, displayed, true, All, false, out skipped);
            Check(skipped == 1 && 0d.Equals(result[0, 0]), "双选时多字色格只跳过一次，显示格式=" + displayed);
        }
        Excel.Range filter = sheet.Range["M1:N4"];
        filter.Value2 = new object[,] { { "范围", "金额" }, { "Y", 100 }, { "N", 200 }, { "Y", 300 } };
        Excel.Range amounts = sheet.Range["N2:N4"];
        amounts.Interior.Color = Yellow;
        sheet.Range["N2"].Font.Color = Green;
        sheet.Range["N3:N4"].Font.Color = Red;
        filter.AutoFilter(1, "Y");
        try {
            sheet.Range["N4"].EntireRow.Hidden = true;
            Check(Total(amounts, Yellow, null, true, true) == 100 &&
                Total(amounts, Yellow, null, true, false) == 600 &&
                ColorStats.Colors(amounts, true, true, true).SequenceEqual(new[] { Green }) &&
                ColorStats.Colors(amounts, true, true, false).Length == 2,
                "筛选及手动隐藏行，颜色列表与统计范围一致");
            Check(Total(amounts, Yellow, Red, true, true) == 0 &&
                Total(amounts, Yellow, Red, true, false) == 500 &&
                Total(amounts, Yellow, Green, true, true) == 100,
                "双选时可见范围排除被筛选和手动隐藏的行");
            sheet.Range["N2"].EntireColumn.Hidden = true;
            Check(Total(amounts, Yellow, null, true, true) == 0 &&
                ColorStats.Colors(sheet.Range["N2"], false, true, true).Length == 0 &&
                Total(amounts, Yellow, null, true, false) == 600 &&
                Total(amounts, Yellow, Red, true, true) == 0 && Total(amounts, Yellow, Red, true, false) == 500,
                "隐藏列、全不可见及取消仅统计可见单元格");
        } finally {
            sheet.Range["N2"].EntireColumn.Hidden = false;
            sheet.Range["N4"].EntireRow.Hidden = false;
            sheet.AutoFilterMode = false;
        }
    }
}
