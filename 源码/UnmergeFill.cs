using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class UnmergeFill {
        // Skip whole unmerged ranges. Mixed ranges can contain several adjacent merges
        // even when there are no ordinary cells between them.
        static void Collect(Excel.Range part, Dictionary<string, Excel.Range> groups) {
            object merged = part.MergeCells;
            if (object.Equals(merged, false)) return;
            int rows = part.Rows.Count, cols = part.Columns.Count;
            if (object.Equals(merged, true) || (rows == 1 && cols == 1)) {
                var area = ((Excel.Range)part.Cells[1, 1]).MergeArea;
                if (area.Row + area.Rows.Count >= part.Row + rows &&
                    area.Column + area.Columns.Count >= part.Column + cols) {
                    if (Convert.ToDouble(area.CountLarge) > 1) groups[area.Address] = area;
                    return;
                }
            }
            if (rows >= cols) {
                int half = rows / 2;
                Collect(part.Resize[half, cols], groups);
                Collect(((Excel.Range)part.Cells[half + 1, 1]).Resize[rows - half, cols], groups);
            } else {
                int half = cols / 2;
                Collect(part.Resize[rows, half], groups);
                Collect(((Excel.Range)part.Cells[1, half + 1]).Resize[rows, cols - half], groups);
            }
        }

        static List<Excel.Range> Plan(Excel.Application app) {
            var selection = app.Selection as Excel.Range;
            if (selection == null) throw new InvalidOperationException("请选中要拆分填充的合并单元格。");
            var groups = new Dictionary<string, Excel.Range>();
            foreach (Excel.Range part in selection.Areas) Collect(part, groups);
            if (groups.Count == 0)
                throw new InvalidOperationException("选区中没有合并单元格，普通单元格保持原样。");
            foreach (var area in groups.Values) {
                var covered = app.Intersect(selection, area);
                if (covered == null || !object.Equals(covered.CountLarge, area.CountLarge))
                    throw new InvalidOperationException("请完整选中合并区域 " + area.Address[false, false] + " 后再拆分填充。");
                MergeSelection.ValidateEditable(app, area, "拆分填充");
                object value = ((Excel.Range)area.Cells[1, 1]).Value2;
                if (value is int || value is ErrorWrapper)
                    throw new InvalidOperationException(area.Address[false, false] + " 含有错误值，请先修正。");
                if (app.WorksheetFunction.CountA(area) > 1)
                    throw new InvalidOperationException(area.Address[false, false] + " 内含其他数据，已停止拆分填充。");
            }
            return new List<Excel.Range>(groups.Values);
        }

        static void CopyBorder(Excel.Border from, Excel.Border to) {
            to.LineStyle = from.LineStyle;
            to.Weight = from.Weight;
            to.Color = from.Color;
        }

        static void RestoreGrid(Excel.Range area) {
            // UnMerge preserves the outline, but leaves the lines between cells missing.
            var edges = area.Borders;
            foreach (var edge in new[] { Excel.XlBordersIndex.xlEdgeTop, Excel.XlBordersIndex.xlEdgeBottom,
                                         Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBordersIndex.xlEdgeRight }) {
                object style = edges[edge].LineStyle;
                if (style == null || style == DBNull.Value || Convert.ToInt32(style) == (int)Excel.XlLineStyle.xlLineStyleNone)
                    return;
            }
            if (area.Rows.Count > 1)
                CopyBorder(edges[Excel.XlBordersIndex.xlEdgeBottom], edges[Excel.XlBordersIndex.xlInsideHorizontal]);
            if (area.Columns.Count > 1)
                CopyBorder(edges[Excel.XlBordersIndex.xlEdgeRight], edges[Excel.XlBordersIndex.xlInsideVertical]);
        }

        static void WriteValue(Excel.Range target, object value, object format) {
            // FillDown/FillRight copy the first cell's borders over the bottom/right edges.
            // Transfer only the value and number format. Treat text such as "=1+2" literally.
            string text = value as string;
            if (text != null) {
                target.NumberFormat = "@";
                target.Value2 = text.StartsWith("'", StringComparison.Ordinal) ? "'" + text : text;
            } else {
                target.Value2 = value;
            }
            target.NumberFormat = format;
        }

        static void Fill(Excel.Range area) {
            var first = (Excel.Range)area.Cells[1, 1];
            object value = first.Value2, format = first.NumberFormat;
            int rows = area.Rows.Count, cols = area.Columns.Count;
            area.UnMerge();
            // Keep the original top-left cell intact, including its rich text and data type.
            if (value != null) {
                if (rows > 1) WriteValue(((Excel.Range)area.Cells[2, 1]).Resize[rows - 1, cols], value, format);
                if (cols > 1) WriteValue(((Excel.Range)area.Cells[1, 2]).Resize[1, cols - 1], value, format);
            }
            area.HorizontalAlignment = Excel.XlHAlign.xlHAlignGeneral;
            area.VerticalAlignment = Excel.XlVAlign.xlVAlignBottom;
            RestoreGrid(area);
        }

        internal static void Run(Excel.Application app) {
            var groups = Plan(app);
            bool events = app.EnableEvents, updating = app.ScreenUpdating;
            int done = 0;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                foreach (var area in groups) {
                    Fill(area);
                    done++;
                }
            } catch (COMException ex) {
                throw new InvalidOperationException("已完成 " + done + " 组。请检查 " +
                    groups[done].Address[false, false] + " 的拆分和填充状态。\n" + ex.Message, ex);
            } finally {
                app.EnableEvents = events;
                app.ScreenUpdating = updating;
            }
        }
    }
}
