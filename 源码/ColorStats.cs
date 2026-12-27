using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class ColorStats {
        internal static readonly string[] Labels = {
            "同色单元格数", "非空单元格数", "数值单元格数", "求和", "平均值", "最大值", "最小值"
        };

        // Excel 对无填充、白色填充都可能返回白色 RGB，用独立标记区分。
        internal const int NoFill = -1;
        const int Ambiguous = -2;
        const int BlockSize = 8192;

        internal static int[] Colors(Excel.Range source, bool font, bool displayed, bool visibleOnly) {
            var colors = new SortedSet<int>();
            Scan(source, displayed, visibleOnly, (cell, display, value) => {
                int color = ReadColor(cell, display, font);
                if (color != Ambiguous) colors.Add(color);
            }, false);
            var result = new int[colors.Count];
            colors.CopyTo(result);
            return result;
        }

        internal static int Sample(Excel.Range cell, bool font, bool displayed) {
            if (cell == null || Convert.ToDouble(cell.CountLarge) != 1)
                throw new InvalidOperationException("请只选择一个样本单元格。");
            Excel.DisplayFormat display = displayed ? cell.DisplayFormat : null;
            int color;
            try { color = ReadColor(cell, display, font); }
            finally { Release(display); }
            if (color == Ambiguous)
                throw new InvalidOperationException(font ? "请选择只有一种字体颜色的样本。" : "请选择纯色填充或无填充的样本。");
            return color;
        }

        internal static object[,] Calculate(Excel.Range source, int? fillColor, int? fontColor,
            bool displayed, bool visibleOnly, bool[] metrics, bool headers, out int skipped) {
            if (!fillColor.HasValue && !fontColor.HasValue)
                throw new InvalidOperationException("请至少选择填充颜色或字体颜色中的一项。");
            if (fillColor < NoFill || fillColor > 0xFFFFFF || fontColor < 0 || fontColor > 0xFFFFFF)
                throw new InvalidOperationException("请选择有效的目标颜色。");
            if (metrics == null || metrics.Length != Labels.Length || Array.IndexOf(metrics, true) < 0)
                throw new InvalidOperationException("请至少勾选一项统计项目。");
            int width = 0;
            foreach (bool selected in metrics) if (selected) width++;
            long cells = 0, nonempty = 0, numbers = 0;
            int ambiguous = 0;
            double total = 0, correction = 0, min = double.MaxValue, max = double.MinValue;
            Scan(source, displayed, visibleOnly, (cell, display, value) => {
                // null 是未勾选，NoFill 是显式选择“无填充”。两种属性必须在同一格同时匹配。
                int? fill = fillColor.HasValue ? (int?)ReadColor(cell, display, false) : null;
                int? font = fontColor.HasValue ? (int?)ReadColor(cell, display, true) : null;
                if (fill == Ambiguous || font == Ambiguous) { ambiguous++; return; }
                if (fill != fillColor || font != fontColor) return;
                cells++;
                if (value == null || value == DBNull.Value || string.Empty.Equals(value)) return;
                nonempty++;
                // Value2 中 Excel 数字（含 0、日期和公式数值）为 double。错误码、布尔值及数字文本不作数值。
                if (!(value is double)) return;
                double n = (double)value;
                numbers++;
                min = Math.Min(min, n);
                max = Math.Max(max, n);
                // 以补偿求和减小大数与小数混合时的舍入误差。
                double sum = total + n;
                correction += Math.Abs(total) >= Math.Abs(n) ? (total - sum) + n : (n - sum) + total;
                total = sum;
            }, true);
            skipped = ambiguous;
            total += correction;
            object[] values = { (double)cells, (double)nonempty, (double)numbers, total,
                numbers == 0 ? (object)"无数值" : total / numbers,
                numbers == 0 ? (object)"无数值" : max,
                numbers == 0 ? (object)"无数值" : min };
            if (double.IsNaN(total) || double.IsInfinity(total)) values[3] = values[4] = "数值溢出";
            int row = headers ? 1 : 0;
            var result = new object[row + 1, width];
            for (int i = 0, col = 0; i < metrics.Length; i++) {
                if (!metrics[i]) continue;
                if (headers) result[0, col] = Labels[i];
                result[row, col++] = values[i];
            }
            return result;
        }

        static int ReadColor(Excel.Range cell, Excel.DisplayFormat display, bool font) {
            Excel.Font letters = null;
            Excel.Interior fill = null;
            try {
                object rgb;
                if (font) {
                    letters = display != null ? display.Font : cell.Font;
                    object index = letters.ColorIndex;
                    if (index == null || index == DBNull.Value || Convert.ToInt32(index) == 0) return Ambiguous;
                    rgb = letters.Color;
                } else {
                    fill = display != null ? display.Interior : cell.Interior;
                    object pattern = fill.Pattern;
                    if (pattern == null || pattern == DBNull.Value) return Ambiguous;
                    int kind = Convert.ToInt32(pattern);
                    if (kind == (int)Excel.XlPattern.xlPatternNone) return NoFill;
                    if (kind != (int)Excel.XlPattern.xlPatternSolid && kind != (int)Excel.XlPattern.xlPatternAutomatic)
                        return Ambiguous;
                    rgb = fill.Color;
                }
                return rgb == null || rgb == DBNull.Value ? Ambiguous : (Convert.ToInt32(rgb) & 0xFFFFFF);
            } finally {
                Release(fill);
                Release(letters);
            }
        }

        // 仅读取单元格，不操作工作表的选中状态、筛选器或隐藏设置。
        // 按块取得可见子区域，避免单次 Value2 分配整列数组或筛选产生过多非连续区域。
        static void Scan(Excel.Range source, bool displayed, bool visibleOnly,
            Action<Excel.Range, Excel.DisplayFormat, object> visit, bool readValues) {
            if (source == null) throw new InvalidOperationException("请先选择统计区域。");
            EachArea(source, area => {
                int height = Length(area.Rows), width = Length(area.Columns);
                int rows = Math.Max(1, BlockSize / width);
                for (int r = 1; r <= height; r += rows) {
                    for (int c = 1; c <= width; c += BlockSize) {
                        Excel.Range first = null, block = null, visible = null;
                        try {
                            first = (Excel.Range)area[r, c];
                            block = first.Resize[Math.Min(rows, height - r + 1), Math.Min(BlockSize, width - c + 1)];
                            if (visibleOnly) {
                                // 混合区域的 Hidden 可能只反映首行。单格 SpecialCells 会扩展到已用区域。
                                // 先排除整块不可见，再由 Excel 对多格区域筛出实际可见部分。
                                if (Convert.ToDouble(block.Height) == 0 || Convert.ToDouble(block.Width) == 0) continue;
                                if (Convert.ToDouble(block.CountLarge) > 1)
                                    visible = block.SpecialCells(Excel.XlCellType.xlCellTypeVisible);
                            }
                            if (visible == null) ReadBlock(block, displayed, visit, readValues);
                            else EachArea(visible, part => ReadBlock(part, displayed, visit, readValues));
                        } finally {
                            Release(visible);
                            Release(block);
                            Release(first);
                        }
                    }
                }
            });
        }

        static void ReadBlock(Excel.Range block, bool displayed,
            Action<Excel.Range, Excel.DisplayFormat, object> visit, bool readValues) {
            int height = Length(block.Rows), width = Length(block.Columns);
            object raw = readValues ? block.Value2 : null;
            object[,] values = raw as object[,];
            for (int row = 1; row <= height; row++) {
                for (int col = 1; col <= width; col++) {
                    Excel.Range cell = (Excel.Range)block[row, col];
                    Excel.DisplayFormat display = null;
                    try {
                        // 双选时共享同一个显示格式对象，整块区域只遍历一次。
                        if (displayed) display = cell.DisplayFormat;
                        visit(cell, display, values == null ? raw : values[row, col]);
                    } finally {
                        Release(display);
                        Release(cell);
                    }
                }
            }
        }

        static void EachArea(Excel.Range range, Action<Excel.Range> visit) {
            Excel.Areas areas = range.Areas;
            try {
                int count = areas.Count;
                for (int i = 1; i <= count; i++) {
                    Excel.Range area = areas[i];
                    try { visit(area); }
                    finally { Release(area); }
                }
            } finally { Release(areas); }
        }

        static int Length(Excel.Range dimension) {
            try { return dimension.Count; }
            finally { Release(dimension); }
        }

        static void Release(object temporary) {
            if (temporary != null) Marshal.ReleaseComObject(temporary);
        }
    }
}
