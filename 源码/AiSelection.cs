using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class AiSelection {
        internal const int MaxCells = 5000;
        internal const int MaxCharacters = 120000;
        const string TooLarge = "选区过大，请缩小到 5,000 个可见单元格、12 万个字符以内再发送。";

        internal static string Describe(Excel.Range range) {
            return range.Worksheet.Name + "!" + range.get_Address(false, false, Excel.XlReferenceStyle.xlA1, false);
        }

        internal static string SingleColumn(Excel.Range range) {
            if (range == null) return null;
            int column = range.Column;
            foreach (Excel.Range area in range.Areas)
                if (area.Column != column || area.Columns.Count != 1) return null;
            return ColumnName(column);
        }

        internal static string ColumnName(int column) {
            string name = "";
            while (column > 0) {
                column--;
                name = (char)('A' + column % 26) + name;
                column /= 26;
            }
            return name;
        }

        // SpecialCells on a single cell can expand the search to the entire worksheet.
        internal static Excel.Range VisiblePart(Excel.Range part) {
            if (Convert.ToDouble(part.CountLarge) == 1)
                return (bool)part.EntireRow.Hidden || (bool)part.EntireColumn.Hidden ? null : part;
            try {
                var visible = part.SpecialCells(Excel.XlCellType.xlCellTypeVisible);
                return part.Application.Intersect(part, visible);
            } catch (COMException ex) {
                if (ex.ErrorCode == unchecked((int)0x800A03EC) &&
                    (Object.Equals(part.EntireRow.Hidden, true) || Object.Equals(part.EntireColumn.Hidden, true)))
                    return null;
                throw new InvalidOperationException("无法读取选区中的可见单元格，请重新选择数据。", ex);
            }
        }

        internal static string Read(Excel.Range range, bool includeFormula) {
            if (range == null) throw new InvalidOperationException("请先在工作表中选择要发送的单元格。");
            var rows = new SortedDictionary<int, SortedDictionary<int, string>>();
            var json = new JavaScriptSerializer();
            int count = 0;
            int characters = 0;
            bool hasData = false;
            foreach (Excel.Range part in range.Areas) {
                var visible = VisiblePart(part);
                if (visible == null) continue;
                if (Convert.ToDouble(visible.CountLarge) > MaxCells) throw new InvalidOperationException(TooLarge);
                foreach (Excel.Range block in visible.Areas) {
                    int firstRow = block.Row, firstColumn = block.Column;
                    int height = block.Rows.Count, width = block.Columns.Count;
                    var cells = block.Cells;
                    for (int r = 0; r < height; r++) {
                        int rowNumber = firstRow + r;
                        SortedDictionary<int, string> row;
                        if (!rows.TryGetValue(rowNumber, out row)) rows[rowNumber] = row = new SortedDictionary<int, string>();
                        for (int c = 0; c < width; c++) {
                            int column = firstColumn + c;
                            if (row.ContainsKey(column)) continue;
                            if (++count > MaxCells) throw new InvalidOperationException(TooLarge);
                            var cell = (Excel.Range)cells[r + 1, c + 1];
                            try {
                                string value = Convert.ToString(cell.Text, CultureInfo.CurrentCulture);
                                string item = ColumnName(column) + rowNumber + "=" + json.Serialize(value);
                                hasData |= value.Length != 0;
                                if (includeFormula && Object.Equals(cell.HasFormula, true)) {
                                    item += "（公式 " + json.Serialize(Convert.ToString(cell.Formula)) + "）";
                                    hasData = true;
                                }
                                characters += item.Length + 2;
                                if (characters > MaxCharacters) throw new InvalidOperationException(TooLarge);
                                row.Add(column, item);
                            } finally { Marshal.ReleaseComObject(cell); }
                        }
                    }
                }
            }
            if (!hasData) throw new InvalidOperationException("选区中没有可发送的可见数据，请重新选择。");
            var text = new StringBuilder(Describe(range)).AppendLine("（可见单元格）");
            foreach (var row in rows.Values) text.AppendLine(String.Join("\t", row.Values));
            return text.ToString();
        }
    }
}
