using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Chage {
    internal static class BankAmount {
        const string Digits = "零壹贰叁肆伍陆柒捌玖";
        const string Units = "亿万仟佰拾";
        static readonly long[] Scale = { 100000000, 10000, 1000, 100, 10 };
        const long Limit = 1000000000000000L;
        const string PrecisionError = "金额超出 Excel 有效精度";
        static readonly Regex Number = new Regex(
            @"\A[+-]?[¥￥]?(?:(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?|\.[0-9]+)\z",
            RegexOptions.CultureInvariant);

        internal static object ConvertValue(object value, bool toUpper) {
            string text = value as string;
            if (value == null || (text != null && string.IsNullOrWhiteSpace(text))) return null;
            if (value is System.Runtime.InteropServices.ErrorWrapper ||
                (value is int && ((int)value & 0xFFFF0000L) == 0x800A0000L))
                return "金额来源含 Excel 错误";
            if (toUpper) {
                decimal number;
                try {
                    if (text != null) {
                        text = text.Trim().Replace('，', ',');
                        if (text.Length > 128 || !Number.IsMatch(text)) return "金额不是有效数字";
                        text = text.Replace("¥", "").Replace("￥", "").Replace(",", "");
                        // 取到厘即可决定分位进舍，避免超长小数被 decimal 解析时提前进位。
                        int dot = text.IndexOf('.');
                        if (dot >= 0 && text.Length > dot + 4) text = text.Substring(0, dot + 4);
                        if (!decimal.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                                               CultureInfo.InvariantCulture, out number))
                            return PrecisionError;
                    } else if (value is double || value is float) {
                        // 先按 Excel 的 15 位有效数字还原，避免二进制尾差把 1.005 舍成 1.00。
                        string numeric = ((IFormattable)value).ToString(value is double ? "G15" : "G7", CultureInfo.InvariantCulture);
                        if (!decimal.TryParse(numeric, NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                            return PrecisionError;
                    } else {
                        TypeCode type = Type.GetTypeCode(value.GetType());
                        if (type < TypeCode.SByte || type > TypeCode.Decimal) return "金额不是有效数字";
                        number = Convert.ToDecimal(value, CultureInfo.InvariantCulture);
                    }
                } catch (OverflowException) {
                    return PrecisionError;
                }
                number = decimal.Round(number, 2, MidpointRounding.AwayFromZero);
                if (Math.Abs(number) >= Limit) return PrecisionError;
                long cents = (long)(Math.Abs(number) * 100m);
                if (!FitsExcel(cents)) return PrecisionError;
                return Format(cents, number < 0);
            }
            if (text == null) return "金额应为大写文本";
            decimal amount;
            if (!TryRead(text.Trim(), out amount)) return "金额大写格式有误";
            if (Math.Abs(amount) >= Limit || !FitsExcel((long)(Math.Abs(amount) * 100m)))
                return PrecisionError;
            return (double)amount;
        }

        // 分位有值时最多 13 位整数，只有角时最多 14 位，整元最多 15 位。
        static bool FitsExcel(long cents) {
            if (cents % 100 == 0) return cents / 100 < Limit;
            if (cents % 10 == 0) return cents / 10 < Limit;
            return cents < Limit;
        }

        static string Format(long cents, bool negative) {
            if (cents == 0) return "零元整";
            var result = new StringBuilder();
            if (negative) result.Append('负');
            long yuan = cents / 100;
            int jiao = (int)(cents / 10 % 10), fen = (int)(cents % 10);
            if (yuan > 0) {
                AppendWhole(result, yuan, 0);
                result.Append('元');
            }
            if (jiao > 0) result.Append(Digits[jiao]).Append('角');
            if (fen > 0) {
                if (yuan > 0 && jiao == 0) result.Append('零');
                result.Append(Digits[fen]).Append('分');
            }
            if (jiao == 0 && fen == 0) result.Append('整');
            return result.ToString();
        }

        // 按最大单位递归拆分，亿以上的系数仍可含万，如“壹万亿”。
        static void AppendWhole(StringBuilder result, long n, int start) {
            for (int i = start; i < Scale.Length; i++) {
                long scale = Scale[i];
                if (n < scale) continue;
                long left = n / scale, right = n % scale;
                AppendWhole(result, left, i + 1);
                result.Append(Units[i]);
                if (right != 0) {
                    if (left % 10 == 0 || right < scale / 10) result.Append('零');
                    AppendWhole(result, right, i + 1);
                }
                return;
            }
            result.Append(Digits[(int)n]);
        }

        static bool TryRead(string text, out decimal amount) {
            amount = 0;
            if (text.Length > 96) return false;
            text = text.Replace('幣', '币').Replace('圓', '元').Replace('圆', '元').Replace('正', '整')
                       .Replace('貳', '贰').Replace('參', '叁').Replace('陸', '陆')
                       .Replace('萬', '万').Replace('億', '亿').Replace('負', '负');
            if (text.StartsWith("人民币", StringComparison.Ordinal)) text = text.Substring(3).TrimStart();
            bool negative = text.StartsWith("负", StringComparison.Ordinal);
            if (negative) text = text.Substring(1);
            long yuan = 0;
            int unit = text.IndexOf('元');
            if (unit >= 0) {
                string whole = text.Substring(0, unit);
                if (whole != "零" && !ReadWhole(whole, 0, out yuan)) return false;
                text = text.Substring(unit + 1);
            }
            int jiao = 0, fen = 0;
            if (unit >= 0 && (text == "整" || text.Length == 0)) {
                // 兼容以“元”结尾的表格数据，生成大写时统一补“整”。
            } else {
                bool zero = text.StartsWith("零", StringComparison.Ordinal);
                if (zero) {
                    if (unit < 0) return false;
                    text = text.Substring(1);
                }
                if (text.Length >= 2 && text[1] == '角') {
                    jiao = Digits.IndexOf(text[0]);
                    if (jiao <= 0 || (zero && yuan % 10 != 0)) return false;
                    text = text.Substring(2);
                    if (text == "整") text = "";
                } else if (!zero && yuan > 0) return false;
                if (text.Length != 0) {
                    if (text.Length != 2 || text[1] != '分') return false;
                    fen = Digits.IndexOf(text[0]);
                    if (fen <= 0) return false;
                }
                if (jiao == 0 && fen == 0) return false;
            }
            amount = (yuan + jiao / 10m + fen / 100m) * (negative ? -1 : 1);
            return true;
        }

        // 从大到小验证单位，两边都必须是完整数字，避免把“壹佰贰”猜成 102 或 120。
        static bool ReadWhole(string text, int start, out long result) {
            result = 0;
            if (text.Length == 1) {
                result = Digits.IndexOf(text[0]);
                return result > 0;
            }
            for (int i = start; i < Scale.Length; i++) {
                int pos = text.IndexOf(Units[i]);
                if (pos < 0) continue;
                long left, right = 0;
                if (pos == 0 || !ReadWhole(text.Substring(0, pos), i + 1, out left)) return false;
                if (i >= 2 && left >= 10) return false;
                if (pos + 1 < text.Length) {
                    bool zero = text[pos + 1] == '零';
                    string tail = text.Substring(pos + (zero ? 2 : 1));
                    if (!ReadWhole(tail, i + 1, out right) || right >= Scale[i]) return false;
                    // 万位为零且千位非零时，允许“壹拾万柒仟”和“壹拾万零柒仟”。
                    if (right < Scale[i] / 10 && !zero) return false;
                    if (right >= Scale[i] / 10 && zero && left % 10 != 0) return false;
                }
                result = left * Scale[i] + right;
                return true;
            }
            return false;
        }
    }
}
