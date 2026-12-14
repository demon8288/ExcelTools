using System;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class MergeSelection {
        internal static bool HasSpill(Excel.Range cells) {
            // Older Excel versions have no dynamic arrays or HasSpill property.
            try { return !object.Equals(((dynamic)cells).HasSpill, false); }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return false; }
        }

        static bool AllVisible(Excel.Range cells) {
            // EntireRow.Hidden can report just the first row in a mixed selection.
            try { return object.Equals(cells.SpecialCells(Excel.XlCellType.xlCellTypeVisible).CountLarge, cells.CountLarge); }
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

        internal static void Validate(Excel.Application app, Excel.Range cells) {
            // Excel returns a mixed state for a partially affected selection.
            if (!object.Equals(cells.MergeCells, false))
                throw new InvalidOperationException("选区中已有合并单元格，请选择尚未合并的数据。");
            ValidateEditable(app, cells, "合并");
        }

        internal static void ValidateEditable(Excel.Application app, Excel.Range cells, string action) {
            if (app.ActiveWindow.SelectedSheets.Count != 1)
                throw new InvalidOperationException("请先取消工作表组合，只在一张工作表中" + action + "。");
            var sheet = cells.Worksheet;
            if (sheet.ProtectContents)
                throw new InvalidOperationException("当前工作表已受保护，无法" + action + "单元格。");
            if (!AllVisible(cells))
                throw new InvalidOperationException(action + "范围含隐藏或筛选掉的行列，请先显示后再" + action + "。");
            if (!object.Equals(cells.HasFormula, false) || !object.Equals(cells.HasArray, false) || HasSpill(cells))
                throw new InvalidOperationException(action + "范围含公式或数组结果。为保留公式，请只选取普通数值或文本。");
            if (cells.Hyperlinks.Count > 0)
                throw new InvalidOperationException(action + "范围含超链接，请避开链接所在的单元格。");
            if (HasComments(app, cells))
                throw new InvalidOperationException(action + "范围含批注或备注，请避开这些单元格，以免" + action + "时丢失内容。");
            foreach (Excel.ListObject table in sheet.ListObjects)
                if (app.Intersect(cells, table.Range) != null)
                    throw new InvalidOperationException(action + "范围与 Excel 表格重叠，请在普通单元格区域" + action + "。");
            foreach (Excel.PivotTable pivot in sheet.PivotTables())
                if (app.Intersect(cells, pivot.TableRange2) != null)
                    throw new InvalidOperationException(action + "范围与数据透视表重叠，请在普通单元格区域" + action + "。");
        }
    }
}
