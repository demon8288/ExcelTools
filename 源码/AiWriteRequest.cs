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
        const string Planning = "判断当前用户是要求你实际把逐行处理的文本结果填进当前 Excel 工作表，还是仅仅提问。理解自然语言、倒装、省略和限定类别。" +
            "只返回一个 JSON 对象。普通问答、询问做法、假设、举例、否定写入或仅要求展示结果：{\"action\":\"chat\"}。" +
            "明确请求实际写表：action=fill，source 和 target 使用 references 中对应的原始地址字符串；来源是勾选的单列选区可用 selection。" +
            "列名只有字母。目标必须是用户本轮明确指出的一个列、一个单元格或同一列的连续范围。明确从某个单元格开始向下填时 downward=true，否则为 false。" +
            "labels 为用户明确列举的所有允许结果的原文字符串数组；没有枚举时返回空数组。不要自行举例或推断类别。" +
            "写入意图明确但缺少范围、多个目标、涉及其他工作表、公式或不属于单列逐行文本处理时返回 action=clarify。仅用当前用户原话确定目的地。";

        internal readonly AiWriteRange Source, Target;
        internal readonly string Prompt;
        internal readonly string[] Labels;
        internal readonly bool Downward;

        AiWriteRequest(string prompt, AiWriteRange source, AiWriteRange target, string[] labels, bool downward) {
            Prompt = prompt; Source = source; Target = target; Labels = labels; Downward = downward;
        }

        static string NormalizeAddress(string s) {
            return Regex.Replace(s, @"[\s$]+", "").ToUpperInvariant();
        }

        internal static string[] References(string prompt) {
            return Reference.Matches(prompt.Normalize(NormalizationForm.FormKC)).Cast<Match>()
                .Select(m => NormalizeAddress(m.Groups["ref"].Value)).Distinct().ToArray();
        }

        internal static async Task<AiWriteRequest> Resolve(string prompt, string selectionColumn, string sheetName, AiChatClient client,
            AiPlatform platform, string key, string model, CancellationToken token) {
            var references = References(prompt);
            if (references.Length == 0 || ChatOnly.IsMatch(prompt)) return null;
            var payload = new JavaScriptSerializer().Serialize(new { instruction = prompt, references,
                selectedColumn = selectionColumn });
            string answer = await client.Answer(platform, key, model, new[] { new AiMessage("system", Planning),
                new AiMessage("user", payload) }, delegate { }, token);
            return FromAnswer(prompt, selectionColumn, references, answer, sheetName);
        }

        internal static object ReadJson(string answer) {
            string text = answer.Trim();
            var fenced = Regex.Match(text, @"^\x60{3}(?:json)?\s*(.*?)\s*\x60{3}$", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            return new JavaScriptSerializer().DeserializeObject(fenced.Success ? fenced.Groups[1].Value : text);
        }

        internal static AiWriteRequest FromAnswer(string prompt, string selectionColumn, string[] references, string answer, string sheetName = null) {
            const string ambiguous = "请明确要处理哪一列或选区，以及结果要写到当前表的哪个列或范围。";
            Dictionary<string, object> plan;
            try { plan = ReadJson(answer) as Dictionary<string, object>; }
            catch (ArgumentException) { throw new InvalidOperationException(ambiguous); }
            catch (InvalidOperationException) { throw new InvalidOperationException(ambiguous); }
            object action, source, target, options, down;
            if (plan == null || !plan.TryGetValue("action", out action)) throw new InvalidOperationException(ambiguous);
            if (Object.Equals(action, "chat") || ChatOnly.IsMatch(prompt)) return null;
            if (!Object.Equals(action, "fill") || !plan.TryGetValue("source", out source) ||
                !plan.TryGetValue("target", out target) || !(source is string) || !(target is string))
                throw new InvalidOperationException(ambiguous);
            string from = NormalizeAddress((string)source), to = NormalizeAddress((string)target);
            if (!references.Contains(to)) throw new InvalidOperationException(ambiguous);
            if (selectionColumn != null && (from == "SELECTION" || from == selectionColumn)) from = selectionColumn;
            else if (!references.Contains(from)) throw new InvalidOperationException(ambiguous);
            var origin = AiWriteRange.Read(from);
            var dest = AiWriteRange.Read(to);
            foreach (Match mention in Qualified.Matches(prompt))
                if (!String.Equals(mention.Groups["sheet"].Value.Replace("''", "'"), sheetName, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请在指定的工作表中发送本次写入指令。");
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
            bool downward = plan.TryGetValue("downward", out down) && Object.Equals(down, true);
            return new AiWriteRequest(prompt, origin, dest, labels.ToArray(), downward);
        }
    }
}
