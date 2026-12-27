using System;
using System.Linq;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    // The UI and the isolated Excel checks use the same range validation and write paths.
    internal static class DataTools {
        internal static void RequireSource(Excel.Range cells, bool singleColumn) {
            if (cells == null || cells.Areas.Count != 1)
                throw new InvalidOperationException("请选择一个连续的数据区域。");
            if (singleColumn && cells.Columns.Count != 1)
                throw new InvalidOperationException("身份证号码请选择一列，不含表头。");
        }

        internal static void RequireCell(Excel.Range cell, string role) {
            if (cell == null || cell.Areas.Count != 1 || cell.Rows.Count != 1 || cell.Columns.Count != 1)
                throw new InvalidOperationException(role + "请选择一个单元格。");
        }

        static bool Overlaps(Excel.Range output, Excel.Range other) {
            if (other == null || output.Worksheet.Name != other.Worksheet.Name ||
                ((Excel.Workbook)output.Worksheet.Parent).FullName != ((Excel.Workbook)other.Worksheet.Parent).FullName)
                return false;
            return output.Application.Intersect(output, other) != null;
        }

        static Excel.Range Destination(Excel.Range source, Excel.Range start, int height, int width,
                                       Excel.Range fillSample = null, Excel.Range fontSample = null) {
            RequireCell(start, "输出起点");
            Excel.Worksheet sheet = start.Worksheet;
            if (sheet.ProtectContents) throw new InvalidOperationException("目标工作表已保护，请改选可写的工作表。");
            if (start.Row + height - 1 > sheet.Rows.Count || start.Column + width - 1 > sheet.Columns.Count)
                throw new InvalidOperationException("输出范围超出工作表边界，请更换起点。");
            Excel.Range area = start.Resize[height, width];
            if (Overlaps(area, source) || Overlaps(area, fillSample) || Overlaps(area, fontSample))
                throw new InvalidOperationException("输出位置与源区域或取色样本重叠，请改选其他空白位置。");
            // Mixed areas return null/DBNull rather than a Boolean for these two properties.
            if (!object.Equals(area.MergeCells, false))
                throw new InvalidOperationException("输出区域 " + area.Address[false, false] + " 包含合并单元格，请重新选择。");
            if (!object.Equals(area.HasFormula, false) || area.Application.WorksheetFunction.CountA(area) != 0)
                throw new InvalidOperationException("输出区域 " + area.Address[false, false] + " 已有内容或公式。未写入任何结果，请另选空白区域。");
            foreach (Excel.Window window in ((Excel.Workbook)sheet.Parent).Windows)
                if (window.SelectedSheets.Count > 1)
                    throw new InvalidOperationException("工作表处于成组状态，请先取消组合再写入。");
            return area;
        }

        static void Write(Excel.Range target, object[,] values, string format, int dateColumn = -1) {
            Excel.Application app = target.Application;
            bool events = app.EnableEvents;
            try {
                app.EnableEvents = false;
                int rows = values.GetLength(0), cols = values.GetLength(1);
                // A rectangle assigned to a filtered sheet can silently skip its filtered-out rows.
                // Address each physical row explicitly in that case, without changing the filter.
                if (rows > 1 && target.Worksheet.FilterMode) {
                    var line = new object[1, cols];
                    int written = 0;
                    try {
                        for (int i = 0; i < rows; i++) {
                            for (int j = 0; j < cols; j++) line[0, j] = values[i, j];
                            WriteBlock((Excel.Range)target.Rows[i + 1], line, format, dateColumn);
                            written++;
                        }
                    } catch {
                        // The entire destination was checked empty, including every filtered row.
                        for (int i = 1; i <= written; i++) ((Excel.Range)target.Rows[i]).ClearContents();
                        throw;
                    }
                } else WriteBlock(target, values, format, dateColumn);
            } finally { app.EnableEvents = events; }
        }

        static void WriteBlock(Excel.Range block, object[,] values, string format, int dateColumn) {
            block.NumberFormat = format;
            if (dateColumn >= 0)
                ((Excel.Range)block.Columns[dateColumn + 1]).NumberFormat = "yyyy-mm-dd";
            block.Value2 = values.Length == 1 ? values[0, 0] : values;
        }

        static object At(object data, int row, int col) {
            object[,] grid = data as object[,];
            return grid == null ? data : grid[row + 1, col + 1];
        }

        // Excel has a fictitious 1900-02-29. Adjust real dates before it explicitly.
        internal static object ExcelDate(DateTime day, bool date1904) {
            if (date1904) {
                if (day.Year < 1904) return "超出工作簿日期范围";
                return (day - new DateTime(1904, 1, 1)).TotalDays;
            }
            if (day.Year < 1900) return "超出工作簿日期范围";
            return day.ToOADate() - (day < new DateTime(1900, 3, 1) ? 1 : 0);
        }

        internal static void Ids(Excel.Range source, Excel.Range start, bool[] fields, bool legacy, DateTime cutoff) {
            RequireSource(source, true);
            if (!fields.Any(f => f)) throw new InvalidOperationException("请至少选择一个提取项目。");
            int rows = source.Rows.Count, cols = fields.Count(f => f);
            Excel.Range target = Destination(source, start, rows, cols);
            bool date1904 = ((Excel.Workbook)target.Worksheet.Parent).Date1904;
            object data = source.Value2;
            object[,] result = new object[rows, cols];
            for (int r = 0; r < rows; r++) {
                object[] row = ResidentId.Extract(At(data, r, 0), legacy, cutoff.Date);
                int c = 0;
                for (int i = 0; i < fields.Length; i++) {
                    if (!fields[i]) continue;
                    result[r, c++] = row[i] is DateTime ? ExcelDate((DateTime)row[i], date1904) : row[i];
                }
            }
            Write(target, result, "General", fields[0] ? 0 : -1);
        }

        internal static void Amounts(Excel.Range source, Excel.Range start, bool toUpper) {
            RequireSource(source, false);
            int rows = source.Rows.Count, cols = source.Columns.Count;
            Excel.Range target = Destination(source, start, rows, cols);
            object raw = source.Value2;
            // Value identifies Excel dates. Currency conversion uses Value2 to retain all decimals.
            object typed = toUpper ? source.Value[Excel.XlRangeValueDataType.xlRangeValueDefault] : null;
            object[,] result = new object[rows, cols];
            for (int r = 0; r < rows; r++) {
                for (int c = 0; c < cols; c++) {
                    object value = At(raw, r, c);
                    result[r, c] = At(typed, r, c) is DateTime ? "金额不能是日期" :
                        value is ErrorWrapper || (value is int && (int)value < 0) ? "金额来源有错误" :
                        BankAmount.ConvertValue(value, toUpper);
                }
            }
            Write(target, result, toUpper ? "@" : "0.00");
        }

        internal static int Statistics(Excel.Range source, Excel.Range start, int? fillColor, int? fontColor,
                                       bool displayed, bool visibleOnly, bool[] metrics, bool headers,
                                       Excel.Range fillSample = null, Excel.Range fontSample = null) {
            if (source == null) throw new InvalidOperationException("请选择统计区域。");
            if (!metrics.Any(f => f)) throw new InvalidOperationException("请至少选择一项统计。");
            if (fillSample != null) fillColor = ColorStats.Sample(fillSample, false, displayed);
            if (fontSample != null) fontColor = ColorStats.Sample(fontSample, true, displayed);
            if (!fillColor.HasValue && !fontColor.HasValue)
                throw new InvalidOperationException("请至少选择填充颜色或字体颜色中的一项。");
            Excel.Range target = Destination(source, start, headers ? 2 : 1, metrics.Count(f => f),
                fillSample, fontSample);
            int skipped;
            object[,] values = ColorStats.Calculate(source, fillColor, fontColor, displayed, visibleOnly,
                metrics, headers, out skipped);
            Write(target, values, "General");
            return skipped;
        }
    }
}
