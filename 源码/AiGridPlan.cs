using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace Chage {
    // An area always belongs to the current sheet. A zero row denotes whole columns.
    internal sealed class AiGridArea {
        internal readonly int Left, Top, Right, Bottom;
        internal bool Whole { get { return Top == 0; } }
        internal bool Single { get { return !Whole && Left == Right && Top == Bottom; } }
        internal string Address {
            get {
                string a = Cell(Left, Top), b = Cell(Right, Bottom);
                return a == b && !Whole ? a : a + ":" + b;
            }
        }

        internal AiGridArea(int left, int top, int right, int bottom) {
            if (left < 1 || right > 16384 || left > right || top < 0 || bottom > 1048576 ||
                top > bottom || ((top == 0) != (bottom == 0))) throw new InvalidOperationException("范围超出了当前工作表，请核对行号和列标。");
            Left = left; Top = top; Right = right; Bottom = bottom;
        }

        internal static string Cell(int column, int row) {
            return AiSelection.ColumnName(column) + (row == 0 ? "" : row.ToString(CultureInfo.InvariantCulture));
        }

        static int Column(string letters) {
            int value = 0;
            foreach (char letter in letters) value = value * 26 + letter - 'A' + 1;
            return value;
        }

        static int Row(System.Text.RegularExpressions.Group group) {
            if (group.Value.Length == 0) return 0;
            int n;
            if (!Int32.TryParse(group.Value, out n) || n < 1) throw new InvalidOperationException("单元格的行号无效。");
            return n;
        }

        internal static AiGridArea Parse(string address) {
            var match = Regex.Match(Regex.Replace(address ?? "", @"[\s$]", "").ToUpperInvariant(),
                @"^([A-Z]{1,3})([0-9]*)(?::([A-Z]{1,3})([0-9]*))?$");
            if (!match.Success) throw new InvalidOperationException("请使用当前工作表中的单元格地址或连续范围。");
            int left = Column(match.Groups[1].Value), top = Row(match.Groups[2]);
            return match.Groups[3].Success ? new AiGridArea(left, top, Column(match.Groups[3].Value), Row(match.Groups[4])) :
                new AiGridArea(left, top, left, top);
        }
    }

    internal sealed class AiMissingReferences : InvalidOperationException {
        internal AiMissingReferences(IEnumerable<string> missing)
            : base("请核对以下地址在本轮指令中的用途：" + String.Join("、", missing) + "。") { }
    }

    internal sealed class AiGridPlan {
        internal readonly AiGridArea[] Sources, Targets;
        internal readonly bool ByRow, Extend, SelectionIsTarget;
        internal readonly string Instruction;
        internal readonly string[] Labels;

        AiGridPlan(string prompt, AiGridArea[] sources, AiGridArea[] targets, bool byRow, bool extend, bool selectionIsTarget, string[] labels) {
            Instruction = prompt; Sources = sources; Targets = targets; ByRow = byRow; Extend = extend; SelectionIsTarget = selectionIsTarget; Labels = labels;
        }

        static AiGridArea[] Bind(Dictionary<string, object> plan, string field, HashSet<string> named, string selection, bool allowSelection) {
            object raw;
            if (!plan.TryGetValue(field, out raw) || !(raw is object[]))
                throw new InvalidOperationException("未能核对输入或结果范围，请重新发送。");
            var bound = new List<AiGridArea>();
            foreach (object value in (object[])raw) {
                string name = value as string;
                if (String.Equals(name, "selection", StringComparison.OrdinalIgnoreCase)) {
                    if (String.IsNullOrEmpty(selection) || !allowSelection)
                        throw new InvalidOperationException("请明确写出结果地址，或选中目标并在指令中说明填入选区。");
                    bound.AddRange(selection.Split(',').Select(AiGridArea.Parse));
                } else {
                    var area = AiGridArea.Parse(name);
                    if (!named.Contains(area.Address))
                        throw new InvalidOperationException("AI 返回了指令中未指定的范围，请核对输入和结果地址后重新发送。");
                    bound.Add(area);
                }
            }
            return bound.GroupBy(a => a.Address).Select(g => g.First()).ToArray();
        }

        internal static AiGridPlan Read(string prompt, string[] references, string selectedAddress, Dictionary<string, object> plan) {
            var named = new HashSet<string>(references.Select(s => AiGridArea.Parse(s).Address));
            var sources = Bind(plan, "sources", named, selectedAddress, true);
            bool selectionMentioned = Regex.IsMatch(prompt, @"选区|选中|所选|所选择|选定|选择的|当前单元格|selected|selection", RegexOptions.IgnoreCase);
            var targets = Bind(plan, "targets", named, selectedAddress, selectionMentioned);
            if (targets.Length == 0) throw new InvalidOperationException("请在指令中指定结果单元格或范围。");
            var destinations = AiWriteRequest.NamedDestinations(prompt);
            if (!destinations.IsSubsetOf(new HashSet<string>(targets.Select(t => t.Address))))
                throw new InvalidOperationException("AI 识别的目标与指令中的写入位置不一致，本次未写入。请核对结果地址后重新发送。");
            var bound = new HashSet<string>(sources.Concat(targets).Select(a => a.Address));
            object unused;
            if (plan.TryGetValue("unused", out unused) && unused is object[]) {
                foreach (string name in ((object[])unused).OfType<string>()) bound.Add(AiGridArea.Parse(name).Address);
            }
            var missing = named.Except(bound).ToArray();
            if (missing.Length != 0) throw new AiMissingReferences(missing);
            object layout, down, labels;
            if (!plan.TryGetValue("layout", out layout) || !(Object.Equals(layout, "rows") || Object.Equals(layout, "block")))
                throw new InvalidOperationException("未能确定结果的排列方式，请重新发送。");
            bool rows = Object.Equals(layout, "rows") && sources.Length > 0;
            if (!rows && targets.Any(t => t.Whole))
                throw new InvalidOperationException("汇总或生成内容时，请给出带行号的结果范围。");
            bool extend = plan.TryGetValue("downward", out down) && Object.Equals(down, true) &&
                targets.Length == 1 && targets[0].Single && AiWriteRequest.StartsAt(prompt, targets[0].Address);
            object[] choices = plan.TryGetValue("labels", out labels) ? labels as object[] : null;
            var allowed = choices == null ? new string[0] : choices.Select(value => value as string).ToArray();
            if (allowed.Any(s => String.IsNullOrWhiteSpace(s) || !prompt.Contains(s)))
                throw new InvalidOperationException("未能核对限定的输出选项，请在指令中写明允许的值。");
            // A single bounded result row must see the whole source, even if a planner calls it row-wise.
            if (!extend && targets.All(a => !a.Whole && a.Top == a.Bottom && a.Top == targets[0].Top)) rows = false;
            bool selectionIsTarget = ((object[])plan["targets"]).Any(v => String.Equals(v as string, "selection", StringComparison.OrdinalIgnoreCase));
            return new AiGridPlan(prompt, sources, targets, rows, extend, selectionIsTarget, allowed);
        }
    }
}
