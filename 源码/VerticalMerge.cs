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

        static Excel.Range Selection(Excel.Application app) {
            var cells = app.Selection as Excel.Range;
            if (cells == null || cells.Areas.Count != 1 || cells.Columns.Count != 1 ||
                cells.Rows.Count < 2 || cells.Rows.Count == cells.Worksheet.Rows.Count)
                throw new InvalidOperationException("请选中一列中至少两个连续的单元格，不含表头，也不要选整列。");
            MergeSelection.Validate(app, cells);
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
