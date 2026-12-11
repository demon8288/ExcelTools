using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace Chage {
    internal sealed class AiGridResult {
        internal object Value;
        internal string Formula;
        internal DateTime? Date;

        static readonly HashSet<string> Functions = new HashSet<string>((
            "ABS AND AVERAGE AVERAGEIF AVERAGEIFS CEILING CHAR CHOOSE CLEAN CODE COLUMN COLUMNS CONCAT CONCATENATE " +
            "COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS DATE DATEDIF DATEVALUE DAY DAYS EDATE EOMONTH EXACT FIND FLOOR " +
            "HLOOKUP HOUR IF IFERROR IFNA IFS INDEX INT ISBLANK ISERROR ISLOGICAL ISNA ISNUMBER ISTEXT LARGE LEFT LEN " +
            "LOWER MATCH MAX MAXIFS MEDIAN MID MIN MINIFS MINUTE MOD MONTH MROUND NETWORKDAYS NETWORKDAYS.INTL NOT NOW " +
            "NUMBERVALUE OR POWER PRODUCT PROPER QUOTIENT RANK RANK.EQ REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP ROW " +
            "ROWS SEARCH SECOND SIGN SMALL SQRT STDEV.S SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SWITCH TEXT " +
            "TEXTAFTER TEXTBEFORE TEXTJOIN TIME TODAY TRIM TRUNC UNICHAR UNICODE UPPER VALUE VLOOKUP WEEKDAY WEEKNUM " +
            "WORKDAY WORKDAY.INTL XLOOKUP XMATCH XOR YEAR").Split(' '), StringComparer.OrdinalIgnoreCase);
        static readonly Regex Tokens = new Regex(@"\G(?:\s+|""(?:[^""]|"""")*""|(?<fn>[A-Z][A-Z0-9.]*)\s*(?=\()|" +
            @"(?<ref>\$?[A-Z]{1,3}\$?[1-9][0-9]*(?:\s*:\s*\$?[A-Z]{1,3}\$?[1-9][0-9]*)?)|" +
            @"(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:E[+-]?[0-9]+)?|TRUE\b|FALSE\b|[(),+*/^%&=<>-])",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        static void CheckFormula(string formula, ISet<string> sources) {
            const string invalid = "模型给出的公式含有未授权的引用或函数，本次未写入。可指定输入范围，或要求仅填计算值。";
            if (String.IsNullOrEmpty(formula) || formula[0] != '=' || formula.Length < 2 || formula.Length > 8192)
                throw new InvalidOperationException(invalid);
            for (int i = 1; i < formula.Length;) {
                var token = Tokens.Match(formula, i);
                if (!token.Success || token.Groups["fn"].Success && !Functions.Contains(token.Groups["fn"].Value))
                    throw new InvalidOperationException(invalid);
                if (token.Groups["ref"].Success) {
                    var area = AiGridArea.Parse(token.Groups["ref"].Value);
                    if ((long)(area.Right - area.Left + 1) * (area.Bottom - area.Top + 1) > sources.Count)
                        throw new InvalidOperationException(invalid);
                    for (int r = area.Top; r <= area.Bottom; r++)
                        for (int c = area.Left; c <= area.Right; c++)
                            if (!sources.Contains(AiGridArea.Cell(c, r))) throw new InvalidOperationException(invalid);
                }
                i += token.Length;
            }
        }

        static AiGridResult ParseValue(object raw, ISet<string> sources, string[] labels) {
            if (raw == null) return new AiGridResult();
            if (labels.Length > 0 && (!(raw is string) || !labels.Contains((string)raw)))
                throw new InvalidOperationException("模型返回了限定选项以外的值，本次未写入。");
            var text = raw as string;
            if (text != null) {
                if (text.Length > 32767 || text.IndexOf('\0') >= 0) throw new InvalidOperationException("结果文本超过 Excel 的单元格限制。");
                return new AiGridResult { Value = text };
            }
            if (raw is bool) return new AiGridResult { Value = raw };
            if (raw is int || raw is long || raw is decimal || raw is double) {
                double n = Convert.ToDouble(raw, CultureInfo.InvariantCulture);
                if (!Double.IsNaN(n) && !Double.IsInfinity(n)) return new AiGridResult { Value = n };
            }
            var spec = raw as Dictionary<string, object>;
            object item;
            if (spec != null && spec.Count == 1 && spec.TryGetValue("formula", out item) && item is string) {
                CheckFormula((string)item, sources);
                return new AiGridResult { Formula = (string)item };
            }
            DateTime date;
            if (spec != null && spec.Count == 1 && spec.TryGetValue("date", out item) && item is string &&
                DateTime.TryParseExact((string)item, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out date) && date.Year >= 1900)
                return new AiGridResult { Date = date };
            throw new InvalidOperationException("AI 返回了无效的单元格值，本次未写入。");
        }

        internal static Dictionary<string, AiGridResult> Read(string answer, IEnumerable<string> targets, ISet<string> sources, string[] labels) {
            const string invalid = "模型返回的单元格有遗漏、重复或超出结果范围，本次未写入。请重新发送。";
            object[] entries;
            try { entries = AiWriteRequest.ReadJson(answer) as object[]; }
            catch (ArgumentException) { throw new InvalidOperationException(invalid); }
            catch (InvalidOperationException) { throw new InvalidOperationException(invalid); }
            var allowed = new HashSet<string>(targets);
            if (entries == null || entries.Length != allowed.Count) throw new InvalidOperationException(invalid);
            var result = new Dictionary<string, AiGridResult>();
            foreach (object entry in entries) {
                var pair = entry as object[];
                if (pair == null || pair.Length != 2 || !(pair[0] is string)) throw new InvalidOperationException(invalid);
                var address = ((string)pair[0]).Trim().ToUpperInvariant();
                if (!allowed.Remove(address)) throw new InvalidOperationException(invalid);
                result.Add(address, ParseValue(pair[1], sources, labels));
            }
            return result;
        }

        internal bool Skip { get { return Value == null && Date == null && Formula == null; } }
    }
}
