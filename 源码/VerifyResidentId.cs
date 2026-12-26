using System;
using System.Runtime.InteropServices;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

internal static class VerifyResidentId {
    static readonly DateTime Cutoff = new DateTime(2026, 10, 14);

    static void Expect(string scenario, object[] actual, params object[] expected) {
        if (actual.Length != 4 || expected.Length != 4)
            throw new Exception(scenario + "：结果数量不正确");
        for (int i = 0; i < expected.Length; i++) {
            if (!object.Equals(actual[i], expected[i]))
                throw new Exception(scenario + "：" + ResidentId.Labels[i] + "不符合预期");
        }
    }

    static void Reject(string scenario, object input, string keyword, bool legacy = false) {
        object[] row = ResidentId.Extract(input, legacy, Cutoff);
        foreach (object value in row) {
            if (!(value is string) || !((string)value).Contains(keyword))
                throw new Exception(scenario + "：应逐格显示错误原因");
        }
    }

    static void Cell(Excel.Worksheet sheet, string address, object expected) {
        object actual = sheet.Range[address].Value2;
        if (!object.Equals(actual, expected))
            throw new Exception("身份证提取 " + address + "：期望 " + expected + "，实际 " + actual);
    }

    static void DateFormat(Excel.Range cells) {
        string format = Convert.ToString((object)cells.NumberFormat).ToLowerInvariant();
        if (!format.Contains("yyyy") || !format.Contains("mm") || !format.Contains("dd"))
            throw new Exception("身份证出生日期未使用年月日格式：" + format);
    }

    // 仅使用验收调用方传入的临时工作表，不读取或改写其他表的数据。
    internal static void RunExcel(Excel.Worksheet sheet) {
        Excel.Workbook book = (Excel.Workbook)sheet.Parent;
        bool original1904 = book.Date1904;
        try {
            book.Date1904 = false;
            Excel.Range text = sheet.Range["B2:B12"];
            text.NumberFormat = "@";
            text.Value2 = new object[,] {
                { "99999919901015007X" }, { "999999202402090023" }, { null },
                { "999999190002290012" }, { "999999202402100017" }, { "999999901015002" },
                { "99999919901015007x" }, { "999999190001010023" }, { "999999190002280025" },
                { "999999190003010027" }, { "999999190401010022" }
            };
            sheet.Range["B13"].Value2 = 999999199010150000d;
            sheet.Range["B14"].Value2 = 999999901015002d;
            bool[] all = { true, true, true, true };
            bool[] dateOnly = { true, false, false, false };
            DataTools.Ids(sheet.Range["B2:B14"], sheet.Range["D2"], all, false, Cutoff);
            DateFormat(sheet.Range["D2:D14"]);
            Cell(sheet, "D2", 33161d);
            Cell(sheet, "E2", "男");
            Cell(sheet, "F2", 35d);
            Cell(sheet, "G2", "马");
            Cell(sheet, "G3", "兔");
            foreach (string col in new[] { "D", "E", "F", "G" }) {
                Cell(sheet, col + "4", null);
                Cell(sheet, col + "5", "出生日期无效");
            }
            Cell(sheet, "D6", 45332d);
            Cell(sheet, "G6", "龙");
            Cell(sheet, "D7", "请核对号码或勾选兼容15位旧号码");
            Cell(sheet, "D8", 33161d);
            Cell(sheet, "D9", 1d);
            Cell(sheet, "D10", 59d);
            Cell(sheet, "D11", 61d);
            Cell(sheet, "D13", "号码可能已丢失精度，请按文本重新导入");
            Cell(sheet, "F14", "请核对号码或勾选兼容15位旧号码");

            DataTools.Ids(sheet.Range["B2"], sheet.Range["I2"],
                new[] { false, false, true, false }, false, Cutoff.AddDays(1));
            Cell(sheet, "I2", 36d);
            Cell(sheet, "J2", null);
            DataTools.Ids(sheet.Range["B7:B14"], sheet.Range["I7"],
                new[] { true, false, true, true }, true, Cutoff.AddDays(1));
            DateFormat(sheet.Range["I7:I14"]);
            Cell(sheet, "I7", 33161d);
            Cell(sheet, "J7", 36d);
            Cell(sheet, "K7", "马");
            Cell(sheet, "I14", 33161d);
            Cell(sheet, "B2", "99999919901015007X");
            Cell(sheet, "B7", "999999901015002");
            Cell(sheet, "B14", 999999901015002d);

            book.Date1904 = true;
            DataTools.Ids(sheet.Range["B2:B12"], sheet.Range["M2"], dateOnly, false, Cutoff);
            DateFormat(sheet.Range["M2:M12"]);
            Cell(sheet, "M2", 31699d);
            Cell(sheet, "M3", 43869d);
            Cell(sheet, "M9", "超出工作簿日期范围");
            Cell(sheet, "M12", 0d);
        } finally {
            book.Date1904 = original1904;
        }
    }

    internal static void Run() {
        // 使用虚构区码 999999 和预先算好的校验码，测试数据不对应真实个人。
        var birth = new DateTime(1990, 10, 15);
        Expect("生日之前", ResidentId.Extract("99999919901015007X", false, Cutoff), birth, "男", 35, "马");
        Expect("生日当天及小写 x", ResidentId.Extract(" 99999919901015007x ", true, Cutoff.AddDays(1)),
            birth, "男", 36, "马");
        Expect("旧号开关不影响18位顺序码", ResidentId.Extract("999999199010159998", true, Cutoff),
            birth, "男", 35, "马");
        Expect("截止日期早于出生", ResidentId.Extract("999999199010150029", false, birth.AddDays(-1)),
            birth, "女", "截止日期早于出生日期", "马");
        Expect("除夕", ResidentId.Extract("999999202402090023", false, new DateTime(2024, 2, 9)),
            new DateTime(2024, 2, 9), "女", 0, "兔");
        Expect("正月初一", ResidentId.Extract("999999202402100017", false, Cutoff),
            new DateTime(2024, 2, 10), "男", 2, "龙");
        var leapDay = new DateTime(2000, 2, 29);
        Expect("平年2月28日", ResidentId.Extract("999999200002290019", false, new DateTime(2025, 2, 28)),
            leapDay, "男", 24, "龙");
        Expect("平年3月1日", ResidentId.Extract("999999200002290019", false, new DateTime(2025, 3, 1)),
            leapDay, "男", 25, "龙");
        Expect("超出农历表", ResidentId.Extract("999999190001010023", false, Cutoff),
            new DateTime(1900, 1, 1), "女", 126, "超出农历日期范围");
        Expect("旧号文本", ResidentId.Extract("999999901015002", true, Cutoff), birth, "女", 35, "马");
        Expect("旧号数值", ResidentId.Extract(999999901015002d, true, Cutoff), birth, "女", 35, "马");
        const string verifyYear = "请核对旧号码的出生年份";
        Expect("特殊旧号", ResidentId.Extract("999999901015996", true, Cutoff),
            verifyYear, "女", verifyYear, verifyYear);
        Expect("空单元格", ResidentId.Extract(null, false, Cutoff), null, null, null, null);
        Expect("空字符串", ResidentId.Extract("  ", true, Cutoff), null, null, null, null);
        Reject("旧号兼容未开启", "999999901015002", "15位");
        Reject("失真数值", 999999199010150000d, "精度", true);
        Reject("错误单元格", new ErrorWrapper(unchecked((int)0x800A07FA)), "单元格");
        Reject("长度不足", "999999", "位数");
        Reject("非法字符", "999999199X10150010", "非法字符");
        Reject("校验码不符", "999999199010150011", "校验码");
        Reject("1900年非闰年", "999999190002290012", "出生日期");
        Reject("未来日期", "999999999912310015", "出生日期");
    }
}
