using System;
using System.Globalization;
using System.Runtime.InteropServices;

namespace Chage {
    internal static class ResidentId {
        internal static readonly string[] Labels = { "出生日期", "性别", "年龄", "属相" };
        static readonly int[] Weights = { 7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2 };
        const string CheckChars = "10X98765432";
        const string Animals = "鼠牛虎兔龙蛇马羊猴鸡狗猪";
        static readonly ChineseLunisolarCalendar Lunar = new ChineseLunisolarCalendar();

        static object[] Invalid(string reason) {
            return new object[] { reason, reason, reason, reason };
        }

        static object Age(DateTime birth, DateTime cutoff) {
            if (cutoff < birth) return "截止日期早于出生日期";
            int years = cutoff.Year - birth.Year;
            // 比较公历月日，2 月 29 日出生的人在平年 3 月 1 日满周岁。
            if (cutoff.Month < birth.Month || (cutoff.Month == birth.Month && cutoff.Day < birth.Day))
                years--;
            return years;
        }

        static string Zodiac(DateTime birth) {
            if (birth < Lunar.MinSupportedDateTime || birth > Lunar.MaxSupportedDateTime)
                return "超出农历日期范围";
            // 农历正月初一换年。干支序号从 1 开始，甲子为鼠年。
            return Animals[(Lunar.GetSexagenaryYear(birth) - 1) % 12].ToString();
        }

        // 从 Excel Value2 读取一格，返回顺序与 Labels 一致。调用者负责日期系统和显示格式。
        internal static object[] Extract(object raw, bool allowLegacy, DateTime cutoff) {
            if (raw == null || raw == DBNull.Value) return new object[Labels.Length];
            if (raw is ErrorWrapper || (raw is int && (int)raw < 0))
                return Invalid("身份证单元格有错误");

            string id = raw as string;
            if (id == null) {
                if (!(raw is double || raw is long || raw is decimal || raw is int))
                    return Invalid("身份证号码格式错误");
                double number = Convert.ToDouble(raw, CultureInfo.InvariantCulture);
                // 超过 Excel 保留的 15 位数字后，尾部即使碰巧能通过校验也不可信。
                if (number >= 1e15) return Invalid("号码可能已丢失精度，请按文本重新导入");
                if (number <= 0 || number != Math.Truncate(number))
                    return Invalid("身份证号码格式错误");
                id = number.ToString("0", CultureInfo.InvariantCulture);
            }

            id = id.Trim();
            if (id.Length == 0) return new object[Labels.Length];
            bool legacy = id.Length == 15;
            if (!legacy && id.Length != 18) return Invalid("身份证号码位数错误");
            int digits = legacy ? 15 : 17;
            for (int i = 0; i < digits; i++) {
                if (id[i] < '0' || id[i] > '9') return Invalid("身份证号码含非法字符");
            }
            if (legacy && !allowLegacy) return Invalid("请核对号码或勾选兼容15位旧号码");
            string sex = (id[digits - 1] - '0') % 2 == 1 ? "男" : "女";

            // 旧制 996 至 999 是百岁老人专用顺序码，不能像普通旧号一样直接补 19。
            if (legacy && string.CompareOrdinal(id, 12, "996", 0, 3) >= 0) {
                const string reason = "请核对旧号码的出生年份";
                return new object[] { reason, sex, reason, reason };
            }
            string date = legacy ? "19" + id.Substring(6, 6) : id.Substring(6, 8);
            DateTime birth;
            if (!DateTime.TryParseExact(date, "yyyyMMdd", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out birth) || birth > DateTime.Today)
                return Invalid("出生日期无效");

            if (!legacy) {
                int sum = 0;
                for (int i = 0; i < Weights.Length; i++) sum += (id[i] - '0') * Weights[i];
                if (char.ToUpperInvariant(id[17]) != CheckChars[sum % 11])
                    return Invalid("身份证校验码错误");
            }
            return new object[] { birth, sex, Age(birth, cutoff.Date), Zodiac(birth) };
        }
    }
}
