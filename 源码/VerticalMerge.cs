using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class VerticalMerge {
        sealed class Block {
            internal int First, Length;
        }

        // Value2 uses one-based indices. Only an actual empty cell extends the
        // previous label without a comparison. Never fill blanks in the sheet.
        static List<Block> Plan(object[,] values) {
            var blocks = new List<Block>();
            int first = 0, count = values.GetLength(0);
            for (int row = 1; row <= count + 1; row++) {
                if (row <= count) {
                    object value = values[row, 1];
                    if (value is int || value is ErrorWrapper)
                        throw new InvalidOperationException("选区含有错误值，请先修正后再合并。");
                    if (value == null || (first != 0 && object.Equals(value, values[first, 1]))) continue;
                }
                if (first != 0 && row - first > 1)
                    blocks.Add(new Block { First = first, Length = row - first });
                first = row;
            }
            return blocks;
        }

        static bool HasSpill(Excel.Range cells) {
            // Older Excel versions have no dynamic arrays or HasSpill property.
            try { return !object.Equals(((dynamic)cells).HasSpill, false); }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return false; }
        }

        static bool AllVisible(Excel.Range cells) {
            // EntireRow.Hidden can report just the first row in a mixed selection.
            try { return cells.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Count == cells.Count; }
            catch (COMException) { return false; } // No visible cells.
        }

        static bool HasComments(Excel.Application app, Excel.Range cells) {
            var sheet = cells.Worksheet;
            foreach (Excel.Comment note in sheet.Comments)
                if (app.Intersect(cells, (Excel.Range)note.Parent) != null) return true;
            // Threaded comments are a separate collection in newer versions.
            dynamic threads;
            try { threads = ((dynamic)sheet).CommentsThreaded; }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return false; }
            foreach (dynamic comment in threads)
                if (app.Intersect(cells, (Excel.Range)comment.Parent) != null) return true;
            return false;
        }

        static Excel.Range Selection(Excel.Application app) {
            var cells = app.Selection as Excel.Range;
            if (cells == null || cells.Areas.Count != 1 || cells.Columns.Count != 1 ||
                cells.Rows.Count < 2 || cells.Rows.Count == cells.Worksheet.Rows.Count)
                throw new InvalidOperationException("请选中一列中至少两个连续的单元格，不含表头，也不要选整列。");
            if (app.ActiveWindow.SelectedSheets.Count != 1)
                throw new InvalidOperationException("请先取消工作表组合，只在一张工作表中合并。");
            var sheet = cells.Worksheet;
            if (sheet.ProtectContents)
                throw new InvalidOperationException("当前工作表已受保护，无法合并单元格。");
            // Excel returns a mixed state for a partially affected selection.
            if (!object.Equals(cells.MergeCells, false))
                throw new InvalidOperationException("选区中已有合并单元格，请选择尚未合并的数据。");
            if (!AllVisible(cells))
                throw new InvalidOperationException("选区含隐藏或筛选掉的行列，请先显示后再合并。");
            if (!object.Equals(cells.HasFormula, false) || !object.Equals(cells.HasArray, false) || HasSpill(cells))
                throw new InvalidOperationException("选区含公式或数组结果。为保留公式，请只选取普通数值或文本。");
            if (cells.Hyperlinks.Count > 0)
                throw new InvalidOperationException("选区含超链接，请避开链接所在的单元格。");
            if (HasComments(app, cells))
                throw new InvalidOperationException("选区含批注或备注，请避开这些单元格，以免合并时丢失内容。");
            foreach (Excel.ListObject table in sheet.ListObjects)
                if (app.Intersect(cells, table.Range) != null)
                    throw new InvalidOperationException("选区与 Excel 表格重叠，请在普通单元格区域合并。");
            foreach (Excel.PivotTable pivot in sheet.PivotTables())
                if (app.Intersect(cells, pivot.TableRange2) != null)
                    throw new InvalidOperationException("选区与数据透视表重叠，请在普通单元格区域合并。");
            return cells;
        }

        internal static int Run(Excel.Application app) {
            var cells = Selection(app);
            var blocks = Plan((object[,])cells.Value2);
            if (blocks.Count == 0) return 0;

            bool alerts = app.DisplayAlerts, events = app.EnableEvents, updating = app.ScreenUpdating;
            int done = 0;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                // Suppress Excel's duplicate-value warning only after checking the entire selection.
                app.DisplayAlerts = false;
                foreach (var block in blocks) {
                    var first = (Excel.Range)cells.Cells[block.First, 1];
                    var area = first.Resize[block.Length, 1];
                    area.Merge();
                    area.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                    area.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                    done++;
                }
                return done;
            } catch (COMException ex) {
                int row = cells.Row + blocks[done].First - 1;
                throw new InvalidOperationException("已完成 " + done + " 组，Excel 在第 " + row +
                    " 行开始的组遇到问题，请检查该组的合并和对齐状态。\n" + ex.Message, ex);
            } finally {
                app.DisplayAlerts = alerts;
                app.EnableEvents = events;
                app.ScreenUpdating = updating;
            }
        }
    }
}
