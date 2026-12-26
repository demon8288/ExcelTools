using System;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

internal static class VerifyBankAmount {
    static void Expect(object source, bool toUpper, object expected) {
        object actual = BankAmount.ConvertValue(source, toUpper);
        if (!object.Equals(actual, expected))
            throw new InvalidOperationException("金额转换失败：" + source + " → " + actual + "，期望 " + expected);
    }

    static void Reject(object source, bool toUpper) {
        string result = BankAmount.ConvertValue(source, toUpper) as string;
        if (result == null || !result.StartsWith("金额", StringComparison.Ordinal))
            throw new InvalidOperationException("无效金额未提示：" + source + " → " + result);
    }

    static void RoundTrip(long cents) {
        decimal source = cents / 100m;
        string upper = BankAmount.ConvertValue(source, true) as string;
        if (upper == null || upper.Contains("人民币") || upper.Contains("零零"))
            throw new InvalidOperationException("大写输出异常：" + source + " → " + upper);
        Expect(upper, false, (double)source);
    }

    static void CheckCell(Excel.Worksheet sheet, string address, object expected) {
        object actual = sheet.Range[address].Value2;
        if (!object.Equals(actual, expected))
            throw new InvalidOperationException("金额写入 " + address + " 结果或类型异常：" + actual + "，期望 " + expected);
    }

    internal static void RunExcel(Excel.Worksheet sheet) {
        Excel.Range source = sheet.Range["A1:B5"];
        source.Value2 = new object[,] {
            { 999.999, 325.036 },
            { 19.99, null },
            { -1.005, null },
            { "不是金额", 45000d },
            { null, null }
        };
        sheet.Range["B1"].NumberFormat = "0";
        sheet.Range["B2"].Formula = "=A2*60%";
        sheet.Range["B4"].NumberFormat = "yyyy-mm-dd";
        sheet.Range["A5"].Formula = "=1/0";
        sheet.Range["B5"].Formula = "=\"\"";
        source.Calculate();
        string formula = (string)sheet.Range["B2"].Formula;
        DataTools.Amounts(source, sheet.Range["D1"], true);
        CheckCell(sheet, "D1", "壹仟元整");
        CheckCell(sheet, "E1", "叁佰贰拾伍元零肆分");
        CheckCell(sheet, "D2", "壹拾玖元玖角玖分");
        CheckCell(sheet, "E2", "壹拾壹元玖角玖分");
        CheckCell(sheet, "D3", "负壹元零壹分");
        CheckCell(sheet, "E3", null);
        CheckCell(sheet, "E5", null);
        foreach (string address in new[] { "D4", "E4", "D5" }) {
            string error = sheet.Range[address].Value2 as string;
            if (error == null || !error.StartsWith("金额", StringComparison.Ordinal))
                throw new InvalidOperationException("未提示无效金额 " + address);
        }
        CheckCell(sheet, "A1", 999.999);
        CheckCell(sheet, "B1", 325.036);
        if (!object.Equals(sheet.Range["B2"].Formula, formula) || !object.Equals(sheet.Range["B1"].NumberFormat, "0"))
            throw new InvalidOperationException("金额转换修改了原公式或原格式");

        DataTools.Amounts(sheet.Range["D1:E3"], sheet.Range["G1"], false);
        CheckCell(sheet, "G1", 1000d);
        CheckCell(sheet, "H1", 325.04d);
        CheckCell(sheet, "G2", 19.99d);
        CheckCell(sheet, "H2", 11.99d);
        CheckCell(sheet, "G3", -1.01d);
        CheckCell(sheet, "H3", null);
        CheckCell(sheet, "D1", "壹仟元整");
        sheet.Range["J1"].Value2 = "人民币贰佰圆正";
        DataTools.Amounts(sheet.Range["J1"], sheet.Range["K1"], false);
        CheckCell(sheet, "K1", 200d);
        sheet.Range["L1"].Formula = "=SUM(G1,K1)";
        sheet.Range["L1"].Calculate();
        CheckCell(sheet, "L1", 1200d);

        // 最后一格已有返回空文本的公式，整批都不能写入。
        sheet.Range["O5"].Formula = "=\"\"";
        bool refused = false;
        try { DataTools.Amounts(source, sheet.Range["N1"], true); }
        catch (InvalidOperationException) { refused = true; }
        if (!refused || !object.Equals(sheet.Range["O5"].HasFormula, true) ||
            sheet.Application.WorksheetFunction.CountA(sheet.Range["N1:O5"]) != 1)
            throw new InvalidOperationException("金额输出覆盖公式或部分写入");
        Console.WriteLine("Excel 金额互转通过（多行多列、公式、日期、数值类型、求和与防覆盖）");
    }

    internal static void Run() {
        Expect(null, true, null);
        Expect("  ", false, null);
        Expect(0, true, "零元整");
        Expect(0.005, true, "壹分");
        Expect(-0.004, true, "零元整");
        Expect(-1.005, true, "负壹元零壹分");
        Expect("12.34499999999999999999999999999999", true, "壹拾贰元叁角肆分");
        Expect(999.999, true, "壹仟元整");
        Expect(325.036, true, "叁佰贰拾伍元零肆分");
        Expect(11.994, true, "壹拾壹元玖角玖分");
        Expect("￥12,345.67", true, "壹万贰仟叁佰肆拾伍元陆角柒分");
        Expect(" 1，409.50 ", true, "壹仟肆佰零玖元伍角");
        Expect(6007.14, true, "陆仟零柒元壹角肆分");
        Expect(16409.02, true, "壹万陆仟肆佰零玖元零贰分");
        Expect(100010001, true, "壹亿零壹万零壹元整");
        Expect(1000001000001m, true, "壹万亿零壹佰万零壹元整");
        Expect(1000000000000m, true, "壹万亿元整");
        Expect("人民币贰佰圆正", false, 200d);
        Expect("贰佰元整", false, 200d);
        Expect("人民幣 貳佰圓整", false, 200d);
        Expect("零元零伍分", false, 0.05d);
        Expect("伍角正", false, 0.5d);
        Expect("人民币壹仟陆佰捌拾元零叁角贰分", false, 1680.32d);
        Expect("壹仟陆佰捌拾元叁角贰分", false, 1680.32d);
        Expect("壹拾万柒仟元零伍角叁分", false, 107000.53d);
        Expect("壹拾万零柒仟元伍角叁分", false, 107000.53d);
        foreach (object input in new object[] { "1,2", "1,234,56", "1..20", "1元", "50%", "2024-09-01",
                 "NaN", "壹元整", true, DateTime.Today, double.NaN, double.PositiveInfinity,
                 new System.Runtime.InteropServices.ErrorWrapper(unchecked((int)0x800A07FA)),
                 unchecked((int)0x800A07FA), 1000000000000000m, "10000000000000.01" })
            Reject(input, true);
        foreach (object input in new object[] { "人民币", "元整", "一百元整", "壹佰贰元", "叁佰元肆分",
                 "壹拾拾元", "壹万万元", "壹元零伍角", "零角", "零元零", "壹元贰角整叁分",
                 "壹分整", "壹元贰分伍角", "壹仟零零贰元", "伍亿亿整", "贰圆圆正", "9元", 300d,
                 "壹仟万亿元整", "壹拾万亿元零壹分" })
            Reject(input, false);
        for (long cents = 0; cents < 10000; cents++) RoundTrip(cents);
        for (long power = 1; power <= 100000000000000L; power *= 10)
            for (int delta = -101; delta <= 101; delta++) RoundTrip(power + delta);
        RoundTrip(999999999999999L);
        RoundTrip(9999999999999990L);
        RoundTrip(99999999999999900L);
        var sample = new Random(179);
        for (int i = 0; i < 4000; i++)
            RoundTrip((long)sample.Next(-999999, 1000000) * 1000000000L + sample.Next(1000000000));
        Console.WriteLine("金额互转专项通过（进位、零、大小单位、兼容输入、错误提示及 17048 次往返）");
    }
}
