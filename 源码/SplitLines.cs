using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class SplitLines {
        static Excel.Range Source(Excel.Application app) {
            const string hint = "请只选中一个含换行的普通单元格或合并单元格。";
            var selected = app.Selection as Excel.Range;
            if (selected == null || selected.Areas.Count != 1) throw new InvalidOperationException(hint);
            var area = ((Excel.Range)selected.Cells[1, 1]).MergeArea;
            if (selected.Address != area.Address && Convert.ToDouble(selected.CountLarge) != 1)
                throw new InvalidOperationException(hint);
            MergeSelection.ValidateEditable(app, area, "拆分");
            return area;
        }

        static Excel.Range Destination(Excel.Application app, Excel.Range source, int count) {
            var sheet = source.Worksheet;
            if (source.Row + count - 1 > sheet.Rows.Count)
                throw new InvalidOperationException("工作表剩余行数不足，无法放下全部内容。");
            int rows = source.Rows.Count;
            if (count > rows) {
                var start = (Excel.Range)sheet.Cells[source.Row + rows, source.Column];
                var extra = start.Resize[count - rows, 1];
                if (!object.Equals(extra.MergeCells, false) || app.WorksheetFunction.CountA(extra) != 0)
                    throw new InvalidOperationException("拆分需要使用下方的 " + extra.Address[false, false] +
                        "，其中已有内容、公式或合并单元格。请先留出空白位置，本次未作修改。");
                MergeSelection.ValidateEditable(app, extra, "拆分");
            }
            return ((Excel.Range)source.Cells[1, 1]).Resize[count, 1];
        }

        static string Literal(string text) {
            // Even in text format Excel treats a leading apostrophe as a prefix.
            return text.StartsWith("'", StringComparison.Ordinal) ? "'" + text : text;
        }

        static void Write(Excel.Range source, Excel.Range target, string original, string[] lines) {
            var data = new object[lines.Length, 1];
            for (int i = 0; i < lines.Length; i++)
                if (lines[i].Length != 0) data[i, 0] = Literal(lines[i]);

            var first = (Excel.Range)source.Cells[1, 1];
            bool merged = object.Equals(first.MergeCells, true);
            object format = first.NumberFormat, wrap = first.WrapText;
            object horizontal = first.HorizontalAlignment, vertical = first.VerticalAlignment;
            try {
                if (merged) source.UnMerge();
                target.NumberFormat = "@";
                target.Value2 = data;
                var result = (object[,])target.Value2;
                for (int i = 0; i < lines.Length; i++) {
                    object expected = lines[i].Length == 0 ? null : lines[i];
                    if (!object.Equals(result[i + 1, 1], expected))
                        throw new InvalidOperationException("Excel 未能完整保留第 " + (i + 1) + " 行的文本。");
                }
                if (!object.Equals(target.HasFormula, false))
                    throw new InvalidOperationException("部分文本被 Excel 识别为公式。");
                target.WrapText = false;
                target.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                target.VerticalAlignment = Excel.XlVAlign.xlVAlignBottom;
            } catch (Exception ex) {
                // The original text was the only content in the entire output range.
                if (object.Equals(first.MergeCells, false)) {
                    first.NumberFormat = "@";
                    first.Value2 = Literal(original);
                    ((Excel.Range)target.Cells[2, 1]).Resize[lines.Length - 1, 1].ClearContents();
                    if (merged) source.Merge(false);
                    first.NumberFormat = format;
                    first.WrapText = wrap;
                    first.HorizontalAlignment = horizontal;
                    first.VerticalAlignment = vertical;
                }
                throw new InvalidOperationException("未能完成拆分成行。\n" + ex.Message, ex);
            }
        }

        internal static void Run(Excel.Application app) {
            var source = Source(app);
            string text = ((Excel.Range)source.Cells[1, 1]).Value2 as string;
            if (text == null || (text.IndexOf('\n') < 0 && text.IndexOf('\r') < 0))
                throw new InvalidOperationException("单元格内没有换行符。请用 Alt+Enter 插入换行，列宽造成的自动折行不会拆分。");
            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            var target = Destination(app, source, lines.Length);
            bool alerts = app.DisplayAlerts, events = app.EnableEvents, updating = app.ScreenUpdating;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                Write(source, target, text, lines);
            } finally {
                app.DisplayAlerts = alerts;
                app.EnableEvents = events;
                app.ScreenUpdating = updating;
            }
        }
    }
}
