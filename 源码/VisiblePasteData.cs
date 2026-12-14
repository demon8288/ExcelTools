using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal sealed class VisiblePasteData {
        internal object[,] Values;
        internal bool Filtered;
        internal int Rows { get { return Values.GetLength(0); } }
        internal int Columns { get { return Values.GetLength(1); } }

        // Excel's Link identifies the original rectangle even for a filtered copy.
        // Resolve coordinates only against open books. Never evaluate clipboard expressions.
        internal static Excel.Range CopiedRange(Excel.Application app, IDataObject clipboard) {
            if (clipboard == null) return null;
            var stream = clipboard.GetData("Link", false) as MemoryStream;
            if (stream == null || stream.Length > 65536) return null;
            string[] parts = Encoding.Default.GetString(stream.ToArray()).Split('\0');
            if (parts.Length < 3 || parts[0] != "Excel") return null;
            var name = Regex.Match(parts[1], @"\[([^\[\]]+)\]([^\[\]]+)$");
            var pos = Regex.Match(parts[2], @"^R(\d{1,7})C(\d{1,5})(?::R(\d{1,7})C(\d{1,5}))?$");
            if (!name.Success || !pos.Success) return null;
            int row = int.Parse(pos.Groups[1].Value), col = int.Parse(pos.Groups[2].Value);
            int lastRow = pos.Groups[3].Success ? int.Parse(pos.Groups[3].Value) : row;
            int lastCol = pos.Groups[4].Success ? int.Parse(pos.Groups[4].Value) : col;
            if (row < 1 || col < 1 || lastRow < row || lastCol < col) return null;
            foreach (Excel.Workbook book in app.Workbooks) {
                if (!string.Equals(book.Name, name.Groups[1].Value, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (Excel.Worksheet sheet in book.Worksheets) {
                    if (sheet.Name != name.Groups[2].Value || sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible) continue;
                    if (lastRow > sheet.Rows.Count || lastCol > sheet.Columns.Count) return null;
                    return sheet.Range[sheet.Cells[row, col], sheet.Cells[lastRow, lastCol]];
                }
            }
            return null;
        }

        // Copying a disjoint selection can produce a bounding address larger than the actual copy.
        static bool MatchesClipboard(IDataObject clipboard, VisiblePasteData data) {
            var stream = clipboard.GetData("XML Spreadsheet", false) as MemoryStream;
            if (stream == null) return false;
            stream.Position = 0;
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            const string ns = "urn:schemas-microsoft-com:office:spreadsheet";
            using (var reader = XmlReader.Create(stream, settings)) {
                if (!reader.ReadToFollowing("Table", ns)) return false;
                int rows, columns;
                return int.TryParse(reader.GetAttribute("ExpandedRowCount", ns), out rows) &&
                    int.TryParse(reader.GetAttribute("ExpandedColumnCount", ns), out columns) &&
                    rows == data.Rows && columns == data.Columns;
            }
        }

        internal static VisiblePasteData FromCopy(Excel.Application app, IDataObject clipboard) {
            var source = CopiedRange(app, clipboard);
            if (source == null) return null;
            var data = Read(source);
            return MatchesClipboard(clipboard, data) ? data : null;
        }

        internal static VisiblePasteData Get(Excel.Application app, Excel.Range target) {
            if (app.CutCopyMode == Excel.XlCutCopyMode.xlCut)
                throw new InvalidOperationException("请使用复制（Ctrl+C），不要使用剪切。");
            if (app.CutCopyMode == Excel.XlCutCopyMode.xlCopy) {
                try {
                    var data = FromCopy(app, Clipboard.GetDataObject());
                    if (data != null) return data;
                } catch (ExternalException) { } // Clipboard locked or unavailable. Ask for the exact range.
                catch (XmlException) { }
            }
            var picked = app.InputBox("请选择要复制的数据区域，不含表头。只读取可见行的值，粘贴起点为 " +
                target.Worksheet.Name + "!" + target.Address[false, false] + "。", "可见粘贴 · 选择来源", Type: 8) as Excel.Range;
            return picked == null ? null : Read(picked);
        }

        internal static List<Excel.Range> VisibleParts(Excel.Range range) {
            var parts = new List<Excel.Range>();
            int col = range.Column, width = range.Columns.Count;
            foreach (Excel.Range area in range.Areas) {
                if (area.Column != col || area.Columns.Count != width)
                    throw new InvalidOperationException("请选取列位置和宽度一致的区域。");
                Excel.Range visible;
                try { visible = area.SpecialCells(Excel.XlCellType.xlCellTypeVisible); }
                catch (COMException) { throw new InvalidOperationException("所选区域没有可读取的可见单元格。"); }
                foreach (Excel.Range part in visible.Areas) {
                    if (part.Column != col || part.Columns.Count != width)
                        throw new InvalidOperationException("选区含隐藏列，请选择连续的可见列。");
                    parts.Add(part);
                }
            }
            parts.Sort((a, b) => a.Row.CompareTo(b.Row));
            for (int i = 1; i < parts.Count; i++)
                if (parts[i - 1].Row + parts[i - 1].Rows.Count > parts[i].Row)
                    throw new InvalidOperationException("选区有重叠行，请重新选择。");
            return parts;
        }

        internal static object[,] Snapshot(Excel.Range range) {
            object raw = range.Value2;
            var array = raw as object[,];
            if (array == null) return new object[,] {{ raw }};
            var result = new object[array.GetLength(0), array.GetLength(1)];
            Array.Copy(array, result, array.Length);
            return result;
        }

        internal static VisiblePasteData Read(Excel.Range source) {
            if (source.Rows.Count == source.Worksheet.Rows.Count || source.Columns.Count == source.Worksheet.Columns.Count)
                throw new InvalidOperationException("请仅复制需要的数据，不要复制整行或整列。");
            var parts = VisibleParts(source);
            int rows = 0, columns = source.Columns.Count;
            foreach (var part in parts) {
                if (!object.Equals(part.MergeCells, false)) throw new InvalidOperationException("复制区域中有合并单元格，请先拆分。");
                rows += part.Rows.Count;
            }
            if (rows == 0) throw new InvalidOperationException("复制区域中没有可见行。");
            var values = new object[rows, columns];
            int offset = 0;
            foreach (var part in parts) {
                var block = Snapshot(part);
                Array.Copy(block, 0, values, offset, block.Length);
                offset += block.Length;
            }
            foreach (var value in values)
                if (value is int || value is ErrorWrapper)
                    throw new InvalidOperationException("复制区域含有错误值，请先修正后再粘贴。");
            return new VisiblePasteData { Values = values, Filtered = source.Areas.Count > 1 || rows < source.Rows.Count };
        }
    }
}
