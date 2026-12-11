using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace Chage {
    internal sealed class AiWriteRange {
        internal readonly string Column;
        internal readonly int First, Last;
        internal AiWriteRange(string column, int first, int last) { Column = column; First = first; Last = last; }

        static readonly Regex Rectangle = new Regex(@"^([A-Z]{1,3})([0-9]*)(?::([A-Z]{1,3})([0-9]*))?$");
        static int CompareColumns(string a, string b) {
            return a.Length == b.Length ? String.CompareOrdinal(a, b) : a.Length.CompareTo(b.Length);
        }

        // Project a user-provided or selected rectangle onto one arithmetic operand.
        internal static AiWriteRange Project(string address, string column) {
            if (!Regex.IsMatch(column, @"^[A-Z]{1,3}$") || CompareColumns(column, "XFD") > 0) return null;
            var match = Rectangle.Match(address);
            if (!match.Success) return null;
            string left = match.Groups[1].Value, right = match.Groups[3].Success ? match.Groups[3].Value : left;
            if (CompareColumns(left, column) > 0 || CompareColumns(column, right) > 0) return null;
            int first = RowNumber(match.Groups[2].Value);
            int last = match.Groups[3].Success ? RowNumber(match.Groups[4].Value) : first;
            if ((first == 0) != (last == 0) || last < first || CompareColumns(right, "XFD") > 0)
                throw new InvalidOperationException("请检查输入范围的行号和列标。");
            return new AiWriteRange(column, first, last);
        }

        internal static AiWriteRange Read(string address) {
            var parts = address.Split(':');
            var start = Regex.Match(parts[0], @"^([A-Z]{1,3})([0-9]*)$");
            var end = Regex.Match(parts[parts.Length - 1], @"^([A-Z]{1,3})([0-9]*)$");
            if (!start.Success || !end.Success || start.Groups[1].Value != end.Groups[1].Value || parts.Length > 2)
                throw new InvalidOperationException("请分别指定一个单列的来源和写入范围。");
            string column = start.Groups[1].Value;
            if (column.Length == 3 && String.CompareOrdinal(column, "XFD") > 0)
                throw new InvalidOperationException("请输入 A 至 XFD 之间的 Excel 列标。");
            int first = RowNumber(start.Groups[2].Value), last = RowNumber(end.Groups[2].Value);
            if (last < first || (first == 0) != (last == 0)) throw new InvalidOperationException("请检查范围的起止行。");
            return new AiWriteRange(column, first, last);
        }

        static int RowNumber(string value) {
            if (value.Length == 0) return 0;
            int n;
            if (!Int32.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out n) || n < 1 || n > 1048576)
                throw new InvalidOperationException("请输入工作表内的有效行号。");
            return n;
        }
    }

    internal sealed class AiWriteRequest {
        const string Col = @"\$?[A-Z]{1,3}";
        const string Cell = Col + @"\s*\$?[0-9]{1,8}";
        static readonly Regex Reference = new Regex(@"(?<![A-Z0-9_$])(?<ref>" + Cell + @"\s*:\s*" + Cell + "|" +
            Col + @"\s*:\s*" + Col + "|" + Cell + @")(?![A-Z0-9_$])|(?<![A-Z0-9_$])(?<ref>" + Col +
            @")\s*[列栏]|(?:列|栏|column\s+)\s*(?<ref>" + Col + @")(?![A-Z0-9_$:])|" +
            @"(?:根据|依据|读取|参考|写入|填入|放到|写到|填到|放在|存入|写回|填回)\s*(?<ref>[A-Z])(?![A-Z0-9_$:])", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        static readonly Regex Qualified = new Regex(@"(?:'(?<sheet>(?:''|[^'])+)'|(?<sheet>[\w.]+))!\s*\$?[A-Za-z]{1,3}(?:\$?[0-9]|\s*[:列栏])");
        static readonly Regex ChatOnly = new Regex(@"(?:请问|请教|教我|解释|告诉我)?(?:要)?(?:怎么|如何|怎样)(?:才能|能|可以)?(?:把|将|在|根据|写入|填写|填入)|(?:不要|不用|禁止|无需|不必)(?:实际|直接|自动|往表里|往表格里|(?:把|将|往|向|在)[^，,。；;！!？?\n]{0,40})?(?:写入|写回|回填|填入|填写|改动|修改|写表)|只(?:想|需|要)?(?:在)?(?:侧栏|聊天|对话)(?:里|中)?(?:回答|显示|回复)");

        // The planner only sees this turn's user text. A worksheet value, model
        // reply or an old conversation cannot introduce a destination address.
        const string Planning = "理解本轮用户是否要求实际填写当前工作表。只返回一个 JSON 对象。普通问答、询问做法、举例、否定写入、仅要求展示结果时返回 action=chat。" +
            "实际写入必须有本轮明确指出的单列目标 target，照抄 references 里的具体范围，保留起止行。明确从某单元格开始向下填时 downward=true。" +
            "逐行算数、金额、比例等计算返回 action=calculate、target、expression。expression 是每行共用的中缀算式，将字段名对应到用户指定的 Excel 列字母，" +
            "仅使用列字母（不带行号）、数字、加减乘除、幂、百分号或括号。根据用户本轮对于字段所在列的说明，或 selectedRange 所示的列顺序确定输入。" +
            "默认写入能联动的 Excel 公式。仅当用户明确只要数值、不要公式时 valuesOnly=true。不返回算好的数字。两个或多个来源是有效的计算请求。" +
            "对文本逐行分类、整理等写入返回 action=fill、source、target、labels。source 照抄用户给出的范围，或用 selection 表示勾选的单列选区。" +
            "labels 为用户明确枚举的类别原文数组，没有枚举时用空数组。范围不清、多个输出列、跨工作表或不支持的运算返回 action=clarify。";

        internal readonly AiWriteRange Source, Target;
        internal readonly string Prompt;
        internal readonly string[] Labels;
        internal readonly bool Downward;
        internal readonly AiRowCalculation Calculation;

        AiWriteRequest(string prompt, AiWriteRange source, AiWriteRange target, string[] labels, bool downward, AiRowCalculation calculation = null) {
            Prompt = prompt; Source = source; Target = target; Labels = labels; Downward = downward; Calculation = calculation;
        }

        static string NormalizeAddress(string s) {
            return Regex.Replace(s, @"[\s$]+", "").ToUpperInvariant();
        }

        internal static string[] References(string prompt) {
            return Reference.Matches(prompt.Normalize(NormalizationForm.FormKC)).Cast<Match>()
                .Select(m => NormalizeAddress(m.Groups["ref"].Value)).Distinct().ToArray();
        }

        internal static async Task<AiWriteRequest> Resolve(string prompt, string selectionColumn, string selectedAddress, string sheetName, AiChatClient client,
            AiPlatform platform, string key, string model, CancellationToken token) {
            var references = References(prompt);
            if (references.Length == 0 || ChatOnly.IsMatch(prompt)) return null;
            var payload = new JavaScriptSerializer().Serialize(new { instruction = prompt, references,
                selectedColumn = selectionColumn, selectedRange = selectedAddress });
            string answer = await client.Answer(platform, key, model, new[] { new AiMessage("system", Planning),
                new AiMessage("user", payload) }, delegate { }, token);
            return FromAnswer(prompt, selectionColumn, references, answer, sheetName, selectedAddress);
        }

        internal static object ReadJson(string answer) {
            string text = answer.Trim();
            var fenced = Regex.Match(text, @"^\x60{3}(?:json)?\s*(.*?)\s*\x60{3}$", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            return new JavaScriptSerializer().DeserializeObject(fenced.Success ? fenced.Groups[1].Value : text);
        }

        internal static AiWriteRequest FromAnswer(string prompt, string selectionColumn, string[] references, string answer, string sheetName = null, string selectedAddress = null) {
            const string ambiguous = "请明确输入范围和当前工作表的一个结果范围。逐行计算时，请说明各列之间的运算关系。";
            Dictionary<string, object> plan;
            try { plan = ReadJson(answer) as Dictionary<string, object>; }
            catch (ArgumentException) { throw new InvalidOperationException(ambiguous); }
            catch (InvalidOperationException) { throw new InvalidOperationException(ambiguous); }
            object action, source, target, options, down;
            if (plan == null || !plan.TryGetValue("action", out action)) throw new InvalidOperationException(ambiguous);
            if (Object.Equals(action, "chat") || ChatOnly.IsMatch(prompt)) return null;
            bool calculate = Object.Equals(action, "calculate");
            if ((!calculate && !Object.Equals(action, "fill")) || !plan.TryGetValue("target", out target) || !(target is string))
                throw new InvalidOperationException(ambiguous);
            string to = NormalizeAddress((string)target);
            var dest = AiWriteRange.Read(to);
            if (!references.Contains(to)) {
                if (!calculate) throw new InvalidOperationException(ambiguous);
                // Models sometimes return just the column for a bounded target, or
                // repeat the input rows for a whole target column. Use the user's scope.
                string lane = "^" + dest.Column + @"[0-9]*(?::" + dest.Column + @"[0-9]*)?$";
                var matches = references.Where(r => Regex.IsMatch(r, lane)).ToArray();
                if (matches.Length != 1) throw new InvalidOperationException(ambiguous);
                var named = AiWriteRange.Read(matches[0]);
                if (dest.First != 0 && named.First != 0) throw new InvalidOperationException(ambiguous);
                dest = named;
            }
            foreach (Match mention in Qualified.Matches(prompt))
                if (!String.Equals(mention.Groups["sheet"].Value.Replace("''", "'"), sheetName, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请在指定的工作表中发送本次写入指令。");
            bool downward = plan.TryGetValue("downward", out down) && Object.Equals(down, true);
            if (calculate) {
                object expression, values;
                if (!plan.TryGetValue("expression", out expression) || !(expression is string))
                    throw new InvalidOperationException("请说明各输入列之间的算式。");
                foreach (string reference in references) {
                    var bounds = AiWriteRange.Project(reference, dest.Column);
                    if (bounds != null && bounds.First > 0) {
                        if (dest.First == 0) dest = bounds;
                        else if (dest.First < bounds.First || dest.Last > bounds.Last)
                            throw new InvalidOperationException("请为计算结果指定一个连续的目标范围。");
                    }
                }
                var arithmetic = new AiRowCalculation((string)expression, references, NormalizeAddress(selectedAddress ?? ""),
                    dest, plan.TryGetValue("valuesOnly", out values) && Object.Equals(values, true));
                return new AiWriteRequest(prompt, arithmetic.Driver, dest, new string[0], downward, arithmetic);
            }
            if (!plan.TryGetValue("source", out source) || !(source is string)) throw new InvalidOperationException(ambiguous);
            string from = NormalizeAddress((string)source);
            if (selectionColumn != null && (from == "SELECTION" || from == selectionColumn)) from = selectionColumn;
            else if (!references.Contains(from)) throw new InvalidOperationException(ambiguous);
            var origin = AiWriteRange.Read(from);
            foreach (string reference in references) {
                var mentioned = AiWriteRange.Read(reference);
                if (mentioned.Column != origin.Column && mentioned.Column != dest.Column)
                    throw new InvalidOperationException("本次只能从一个来源填入一个目标列，请分别指定范围。");
                if (mentioned.Column == dest.Column && mentioned.First != 0) {
                    if (dest.First == 0) dest = mentioned;
                    else if (dest.First < mentioned.First || dest.Last > mentioned.Last)
                        throw new InvalidOperationException("请为结果指定一个连续的目标范围。");
                }
            }
            if (origin.Column == dest.Column) throw new InvalidOperationException("来源和结果列相同，请指定另一列保存结果。");
            if (!plan.TryGetValue("labels", out options) || !(options is object[])) throw new InvalidOperationException(ambiguous);
            var labels = new List<string>();
            foreach (object value in (object[])options) {
                string label = value as string;
                if (String.IsNullOrWhiteSpace(label) || prompt.IndexOf(label, StringComparison.Ordinal) < 0)
                    throw new InvalidOperationException("无法核对分类名称，请在指令中列出允许的标签。");
                if (!labels.Contains(label)) labels.Add(label);
            }
            return new AiWriteRequest(prompt, origin, dest, labels.ToArray(), downward);
        }
    }
}
