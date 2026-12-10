using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class SheetHyperlinks {
        private sealed class FormulaResult {
            public Excel.Range Target;
            public object Value;
        }

        internal static string Remove(Excel.Worksheet sheet, Func<int, bool> confirmFormulas) {
            if (sheet == null) return "请先切换到需要处理的工作表。";
            if (sheet.ProtectContents || sheet.ProtectDrawingObjects)
                return "工作表「" + sheet.Name + "」受保护，请先取消工作表保护后再操作。";

            var results = ReadLinkFormulas(sheet);
            var links = sheet.Hyperlinks;
            int linkCount = links.Count;
            if (linkCount == 0 && results.Count == 0)
                return "工作表「" + sheet.Name + "」没有需要去除的超链接。";
            if (results.Count > 0 && !confirmFormulas(results.Count)) return null;

            var app = sheet.Application;
            bool events = app.EnableEvents;
            bool fillTable = app.AutoCorrect.AutoFillFormulasInLists;
            try {
                app.EnableEvents = false;
                if (results.Count > 0 && fillTable) app.AutoCorrect.AutoFillFormulasInLists = false;
                foreach (var result in results) result.Target.Value2 = result.Value;
                if (linkCount > 0) {
                    // ClearHyperlinks preserves cell formatting. Shape links remain in the collection.
                    ((dynamic)sheet.Cells).ClearHyperlinks();
                    for (int i = links.Count; i >= 1; i--) links[i].Delete();
                }
            } catch (COMException ex) {
                throw new InvalidOperationException("工作表「" + sheet.Name +
                    "」未全部处理完成。请核对当前结果后重试。\n" + ex.Message, ex);
            } finally {
                try {
                    if (results.Count > 0 && fillTable) app.AutoCorrect.AutoFillFormulasInLists = true;
                } finally { app.EnableEvents = events; }
            }
            return "已去除工作表「" + sheet.Name + "」中的超链接。请按需保存工作簿。";
        }

        private static List<FormulaResult> ReadLinkFormulas(Excel.Worksheet sheet) {
            var results = new List<FormulaResult>();
            var arrays = new HashSet<string>();
            Excel.Range used = sheet.UsedRange;
            if (object.Equals(used.HasFormula, false)) return results;
            var formulas = used.SpecialCells(Excel.XlCellType.xlCellTypeFormulas);
            foreach (Excel.Range area in formulas.Areas) {
                object values = area.Formula;
                var grid = values as object[,];
                if (grid == null) {
                    if (ContainsLinkFunction(values as string)) Capture(area, arrays, results);
                    continue;
                }
                for (int row = 1; row <= grid.GetLength(0); row++)
                    for (int col = 1; col <= grid.GetLength(1); col++)
                        if (ContainsLinkFunction(grid[row, col] as string))
                            Capture((Excel.Range)area.Cells[row, col], arrays, results);
            }
            return results;
        }

        private static void Capture(Excel.Range cell, HashSet<string> arrays, List<FormulaResult> results) {
            Excel.Range target = cell;
            if ((bool)cell.HasArray) {
                target = cell.CurrentArray;
                if (!arrays.Add(target.Address)) return;
            } else {
                try {
                    if ((bool)((dynamic)cell).HasSpill) target = ((dynamic)cell).SpillingToRange;
                } catch (RuntimeBinderException) {
                    // Excel versions before dynamic arrays have no HasSpill property.
                } catch (COMException ex) {
                    if (ex.ErrorCode != unchecked((int)0x80020003) && ex.ErrorCode != unchecked((int)0x80020006)) throw;
                }
            }

            // Snapshot every result before editing, including values Excel could otherwise reinterpret.
            object value = target.Value2;
            var grid = value as object[,];
            if (grid == null) value = AsConstant(value);
            else {
                for (int row = 1; row <= grid.GetLength(0); row++)
                    for (int col = 1; col <= grid.GetLength(1); col++)
                        grid[row, col] = AsConstant(grid[row, col]);
            }
            results.Add(new FormulaResult { Target = target, Value = value });
        }

        private static object AsConstant(object value) {
            // Value2 returns numbers as Double and Excel errors as Int32 HRESULTs.
            if (value is int) return new ErrorWrapper((int)value);
            if (value is string) return "'" + (string)value;
            return value;
        }

        private static bool ContainsLinkFunction(string formula) {
            const string function = "HYPERLINK(";
            if (formula == null || formula.IndexOf(function, StringComparison.OrdinalIgnoreCase) < 0) return false;
            char quote = '\0';
            int brackets = 0;
            for (int i = 0; i < formula.Length; i++) {
                char c = formula[i];
                if (brackets > 0) {
                    if (c == '\'') i++;  // Escaped character in a structured reference.
                    else if (c == '[') brackets++;
                    else if (c == ']') brackets--;
                } else if (quote != '\0') {
                    if (c != quote) continue;
                    if (i + 1 < formula.Length && formula[i + 1] == quote) i++;
                    else quote = '\0';
                } else if (c == '[') brackets++;
                else if (c == '"' || c == '\'') quote = c;
                else if ((c == 'H' || c == 'h') &&
                    (i == 0 || !(char.IsLetterOrDigit(formula[i - 1]) || "_.\\!".IndexOf(formula[i - 1]) >= 0)) &&
                    string.Compare(formula, i, function, 0, function.Length, StringComparison.OrdinalIgnoreCase) == 0)
                    return true;
            }
            return false;
        }
    }
}
