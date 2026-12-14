using System;
using System.Linq;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class MergeIntoOne {
        // Excel specifications and limits, including line breaks within each source cell.
        const int MaxCharacters = 32767, MaxBreaks = 253;
        const string TooManyLines = "合并后超过 Excel 单格允许的 253 个换行符，请分段合并。";

        static string ReadText(Excel.Range cell) {
            object value = cell.Value2;
            if (value is int || value is ErrorWrapper)
                throw new InvalidOperationException(cell.Address[false, false] + " 含有错误值，请先修正后再合并。");
            // Read text literally. For dates and formatted numbers preserve the displayed format.
            string text = value as string;
            if (text == null) {
                text = value is double && (string)cell.NumberFormat == "General"
                    ? Convert.ToString(value) : (string)cell.Text;
                if (string.IsNullOrEmpty(text) || text.Trim('#').Length == 0)
                    throw new InvalidOperationException(cell.Address[false, false] + " 的值无法正常显示，请先检查列宽和数字格式。");
            }
            return text.Replace("\r\n", "\n").Replace('\r', '\n');
        }

        static string Collect(Excel.Range cells) {
            double count = cells.Application.WorksheetFunction.CountA(cells);
            if (count == 0) throw new InvalidOperationException("选区内没有可合并的内容。");
            if (count > MaxBreaks + 1) throw new InvalidOperationException(TooManyLines);
            // SpecialCells can return disjoint areas out of reading order. Only visit populated cells.
            var constants = cells.SpecialCells(Excel.XlCellType.xlCellTypeConstants);
            var parts = constants.Cells.Cast<Excel.Range>().OrderBy(c => c.Row).ThenBy(c => c.Column)
                .Select(ReadText).ToArray();
            if (parts.Length != count)
                throw new InvalidOperationException("未能完整读取选区内容，已停止合并。");
            string text = string.Join("\n", parts);
            if (text.Length > MaxCharacters)
                throw new InvalidOperationException("合并后超过 Excel 单格允许的 32,767 个字符，请分段合并。");
            if (text.Count(c => c == '\n') > MaxBreaks) throw new InvalidOperationException(TooManyLines);
            return text;
        }

        static void WriteText(Excel.Range cell, string text) {
            cell.NumberFormat = "@";
            // Excel consumes a leading apostrophe as its text prefix, even in a text-formatted cell.
            cell.Value2 = text.StartsWith("'", StringComparison.Ordinal) ? "'" + text : text;
        }

        static void Merge(Excel.Range cells, string text) {
            var first = (Excel.Range)cells.Cells[1, 1];
            object original = first.Value2, format = first.NumberFormat, wrap = first.WrapText;
            double height = (double)first.RowHeight;
            try {
                // Verify the combined text before allowing Excel to discard the other values.
                WriteText(first, text);
                if (!object.Equals(first.Value2, text) || !object.Equals(first.HasFormula, false))
                    throw new InvalidOperationException("Excel 未能完整写入文本，已停止合并。");
                // Writing line feeds turns wrapping on and may auto-fit the first row.
                first.WrapText = false;
                if ((double)first.RowHeight != height) first.RowHeight = height;
                cells.Merge(false);
                if (!object.Equals(cells.MergeCells, true))
                    throw new InvalidOperationException("Excel 无法合并当前选区。");
            } catch {
                if (object.Equals(first.MergeCells, false)) {
                    if (original is string) WriteText(first, (string)original);
                    first.NumberFormat = format;
                    if (!(original is string)) first.Value2 = original;
                    first.WrapText = wrap;
                    if ((double)first.RowHeight != height) first.RowHeight = height;
                }
                throw;
            }
            cells.WrapText = true;
            cells.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            cells.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
        }

        internal static void Run(Excel.Application app) {
            var cells = app.Selection as Excel.Range;
            if (cells == null || cells.Areas.Count != 1 || Convert.ToDouble(cells.CountLarge) < 2 ||
                cells.Rows.Count == cells.Worksheet.Rows.Count || cells.Columns.Count == cells.Worksheet.Columns.Count)
                throw new InvalidOperationException("请选中至少两个连续的单元格，不含表头，不要选整行或整列。");
            MergeSelection.Validate(app, cells);
            string text = Collect(cells);
            bool alerts = app.DisplayAlerts, events = app.EnableEvents, updating = app.ScreenUpdating;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                Merge(cells, text);
            } finally {
                app.DisplayAlerts = alerts;
                app.EnableEvents = events;
                app.ScreenUpdating = updating;
            }
        }
    }
}
