using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Chage {
    // A row calculation contains only numbers, local input columns and arithmetic.
    // Excel cell references are generated here after the actual source row is known.
    internal sealed class AiRowCalculation {
        static readonly Regex Token = new Regex(@"\G(?:\s+|(?<num>(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?)|\$?(?<col>[A-Z]+)(?:(?<fixed>\$)?(?<row>[0-9]+))?|[+*/^%()\-])",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        const string Invalid = "无法核对逐行算式。请说明参与计算的列，以及加减乘除、括号或百分比的计算方式。";
        readonly List<string> tokens = new List<string>();
        readonly Dictionary<string, AiWriteRange> byColumn = new Dictionary<string, AiWriteRange>();
        internal readonly List<AiWriteRange> Inputs = new List<AiWriteRange>();
        internal readonly AiWriteRange Driver;
        internal readonly bool ValuesOnly;

        internal AiRowCalculation(string expression, string[] references, string selectedAddress, AiWriteRange target, bool valuesOnly) {
            ValuesOnly = valuesOnly;
            if (String.IsNullOrWhiteSpace(expression) || expression.Length > 8192) throw new InvalidOperationException(Invalid);
            string text = expression.Normalize(NormalizationForm.FormKC).Trim().Replace('×','*').Replace('÷','/').Replace('−','-');
            if (text.StartsWith("=")) text = text.Substring(1);
            bool operand = true;
            int depth = 0;
            for (int i = 0; i < text.Length;) {
                var m = Token.Match(text, i);
                if (!m.Success) throw new InvalidOperationException(Invalid);
                i += m.Length;
                string part = m.Value.ToUpperInvariant();
                if (String.IsNullOrWhiteSpace(part)) continue;
                if (m.Groups["col"].Success || m.Groups["num"].Success) {
                    if (!operand) throw new InvalidOperationException(Invalid);
                    if (m.Groups["col"].Success) {
                        part = m.Groups["col"].Value.ToUpperInvariant();
                        if (part == target.Column) throw new InvalidOperationException("结果列不能同时作为本次算式的输入。");
                        AiWriteRange input;
                        if (!byColumn.TryGetValue(part, out input)) {
                            input = FindInput(part, references, selectedAddress);
                            Inputs.Add(input);
                            byColumn.Add(part, input);
                        }
                        int row;
                        if (m.Groups["row"].Success && (!Int32.TryParse(m.Groups["row"].Value, out row) ||
                            row != (input.First == 0 ? target.First : input.First) ||
                            (m.Groups["fixed"].Success && (input.First == 0 || input.Last != input.First))))
                            throw new InvalidOperationException("算式中的单元格与本次输入范围的起始行不符。");
                    }
                    operand = false;
                } else if (part == "(" && operand) {
                    depth++;
                } else if (part == ")" && !operand && depth > 0) {
                    depth--;
                } else if (part == "+" || part == "-" || (!operand && (part == "/" || part == "*" || part == "^"))) {
                    operand = true;
                } else if (part != "%" || operand) {
                    throw new InvalidOperationException(Invalid);
                }
                tokens.Add(part);
            }
            if (operand || depth != 0 || Inputs.Count == 0) throw new InvalidOperationException(Invalid);
            foreach (string reference in references) {
                if (AiWriteRange.Project(reference, target.Column) == null &&
                    !Inputs.Any(r => AiWriteRange.Project(reference, r.Column) != null))
                    throw new InvalidOperationException("算式没有用到指令中的输入范围，请核对参与计算的列。");
            }
            Driver = Inputs.FirstOrDefault(r => r.Last > r.First) ?? Inputs.FirstOrDefault(r => r.First == 0) ?? Inputs[0];
            if (Driver.Last > Driver.First && Inputs.Any(r => r.Last > r.First && r.Last - r.First != Driver.Last - Driver.First))
                throw new InvalidOperationException("参与逐行计算的输入范围行数不同，请核对起止行。");
        }

        static AiWriteRange FindInput(string column, string[] references, string selectedAddress) {
            var scoped = references.Select(r => AiWriteRange.Project(r, column)).Where(r => r != null).ToArray();
            if (scoped.Length > 0) {
                var exact = scoped.FirstOrDefault(r => r.Last > r.First) ?? scoped.FirstOrDefault(r => r.First > 0) ?? scoped[0];
                if (scoped.Any(r => r.First > 0 && (r.First != exact.First || (r.Last != r.First && r.Last != exact.Last))))
                    throw new InvalidOperationException("同一输入列有多个不同范围，请为它指定一个明确的范围。");
                return exact;
            }
            var selected = (selectedAddress ?? "").Split(',').Select(r => AiWriteRange.Project(r, column)).Where(r => r != null).ToArray();
            if (selected.Length == 0) throw new InvalidOperationException("算式引用了本次指令和选区之外的输入列。");
            if (selected.Any(r => r.First == 0)) return new AiWriteRange(column, 0, 0);
            return new AiWriteRange(column, selected.Min(r => r.First), selected.Max(r => r.Last));
        }

        internal int InputRow(AiWriteRange range, int row) {
            if (range.First == 0 || range == Driver) return row;
            if (range.First == range.Last) return range.First;
            return range.First + row - Driver.First;
        }

        internal string FormulaAt(int row) {
            var result = new StringBuilder("=");
            foreach (string token in tokens) {
                result.Append(token);
                AiWriteRange range;
                if (byColumn.TryGetValue(token, out range))
                    result.Append(InputRow(range, row).ToString(CultureInfo.InvariantCulture));
            }
            if (result.Length > 8192) throw new InvalidOperationException("算式超出了 Excel 单元格的公式长度。");
            return result.ToString();
        }
    }
}
