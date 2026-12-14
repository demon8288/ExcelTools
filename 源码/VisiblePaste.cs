using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal static class VisiblePaste {
        const string Key = @"HKEY_CURRENT_USER\Software\Chage\ExcelToolbox\Preferences";
        const string Setting = "FilteredPasteMode";

        internal static void Reset(IWin32Window owner) {
            Registry.SetValue(Key, Setting, (int)PasteChoice.Ask);
            MessageBox.Show(owner, "已恢复提示。下次将连续数据粘贴到含筛选隐藏行的区域时，可以重新选择粘贴方式。", "可见粘贴");
        }

        internal static void Run(Excel.Application app, IWin32Window owner) {
            var target = app.Selection as Excel.Range;
            CheckTarget(app, target);
            var data = VisiblePasteData.Get(app, target);
            if (data == null) return;
            PasteChoice remember = PasteChoice.Ask;
            bool pasted = Paste(app, target, data, delegate {
                object saved = Registry.GetValue(Key, Setting, null);
                if (object.Equals(saved, (int)PasteChoice.Visible)) return PasteChoice.Visible;
                if (object.Equals(saved, (int)PasteChoice.Continuous)) return PasteChoice.Continuous;
                using (var dialog = new VisiblePasteDialog()) {
                    if (dialog.ShowDialog(owner) != DialogResult.OK) return null;
                    if (dialog.Remember) remember = dialog.Choice;
                    return dialog.Choice;
                }
            }, (count, hidden) => MessageBox.Show(owner, "目标范围内已有 " + count + " 个非空单元格。" +
                (hidden ? "本次还会写入隐藏行。" : "") + "\n是否覆盖这些内容？", "可见粘贴",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes);
            if (pasted && remember != PasteChoice.Ask) {
                try { Registry.SetValue(Key, Setting, (int)remember); }
                catch (Exception) { MessageBox.Show(owner, "数据已粘贴，但未能记住本次选择。", "可见粘贴"); }
            }
        }

        // A filter hides entire rows, including cells to the right of the filter columns.
        static int FilterEnd(Excel.Worksheet sheet, int row) {
            int end = 0;
            var filter = sheet.AutoFilter;
            if (filter != null && filter.FilterMode) {
                var range = filter.Range;
                int last = range.Row + range.Rows.Count - 1;
                if (row > range.Row && row <= last) end = last;
            }
            foreach (Excel.ListObject table in sheet.ListObjects) {
                var body = table.DataBodyRange;
                if (body == null || table.AutoFilter == null || !table.AutoFilter.FilterMode) continue;
                int last = body.Row + body.Rows.Count - 1;
                if (row >= body.Row && row <= last) end = end == 0 ? last : Math.Min(end, last);
            }
            return end;
        }

        static int CheckTarget(Excel.Application app, Excel.Range target) {
            if (target == null || app.ActiveWindow.SelectedSheets.Count != 1)
                throw new InvalidOperationException("请在一张工作表上选择粘贴位置。");
            if (target.Worksheet.ProtectContents)
                throw new InvalidOperationException("目标工作表已受保护，无法粘贴。");
            int end = FilterEnd(target.Worksheet, target.Row);
            if (end == 0)
                throw new InvalidOperationException("请先应用筛选条件，再选择筛选后的数据行。不要选表头，仅打开筛选箭头也不会启用可见粘贴。");
            foreach (Excel.Range part in target.Areas)
                if (part.Row + part.Rows.Count - 1 > end || FilterEnd(part.Worksheet, part.Row) != end)
                    throw new InvalidOperationException("目标区域超出了筛选范围，请只选择筛选后的数据行。");
            return end;
        }

        static List<Excel.Range> Targets(Excel.Range target, int end, VisiblePasteData data,
                                          Func<PasteChoice?> choose, out bool hidden) {
            hidden = false;
            bool startOnly = Convert.ToDouble(target.CountLarge) == 1;
            if (target.Column + data.Columns - 1 > target.Worksheet.Columns.Count ||
                (!startOnly && target.Columns.Count != data.Columns))
                throw new InvalidOperationException("复制了 " + data.Columns + " 列，请点选粘贴首格，或选择同样列数的区域。");
            var span = startOnly ? target.Resize[end - target.Row + 1, data.Columns] : target;
            var visible = VisiblePasteData.VisibleParts(span);
            int available = 0;
            foreach (var part in visible) available += part.Rows.Count;
            bool gaps = span.Areas.Count == 1 && available < span.Rows.Count &&
                (!startOnly || visible.Count == 0 || visible[0].Row != span.Row || visible[0].Rows.Count < data.Rows);
            if (gaps && !data.Filtered) {
                PasteChoice? mode = choose();
                if (!mode.HasValue) return null;
                if (mode.Value == PasteChoice.Continuous) {
                    if (data.Rows > span.Rows.Count)
                        throw new InvalidOperationException("连续粘贴需要 " + data.Rows + " 行，目标范围只有 " + span.Rows.Count + " 行。");
                    hidden = true;
                    // Excel can skip filtered rows during one rectangular array assignment.
                    // Address each physical row explicitly without changing the active filter.
                    var physical = new List<Excel.Range>();
                    for (int i = 1; i <= data.Rows; i++)
                        physical.Add(((Excel.Range)span.Cells[i, 1]).Resize[1, data.Columns]);
                    return physical;
                }
            }
            if (available < data.Rows || (!startOnly && available != data.Rows))
                throw new InvalidOperationException("复制了 " + data.Rows + " 行，目标范围有 " + available +
                    " 个可见行。请点选有足够可见行的首格，或选择相同行数的可见区域。");
            int remaining = data.Rows;
            var result = new List<Excel.Range>();
            foreach (var part in visible) {
                int take = Math.Min(remaining, part.Rows.Count);
                result.Add(part.Resize[take, data.Columns]);
                remaining -= take;
                if (remaining == 0) break;
            }
            return result;
        }

        sealed class Block {
            internal Excel.Range Range;
            internal object[,] Before, After;
        }

        static void CheckWritable(Excel.Range cells) {
            if (!object.Equals(cells.MergeCells, false))
                throw new InvalidOperationException("目标区域含合并单元格，请先拆分。");
            if (!object.Equals(cells.HasFormula, false) || !object.Equals(cells.HasArray, false) || MergeSelection.HasSpill(cells))
                throw new InvalidOperationException("目标区域含公式或数组结果，已停止粘贴。");
            if (cells.Hyperlinks.Count > 0)
                throw new InvalidOperationException("目标区域有超链接，请避开链接所在的单元格。");
        }

        static void Write(Excel.Range range, object[,] values) {
            // The Excel prefix keeps text identifiers, dates stored as text and literal '=' strings intact.
            var input = (object[,])values.Clone();
            for (int r = 0; r < input.GetLength(0); r++)
                for (int c = 0; c < input.GetLength(1); c++)
                    if (input[r, c] is string) input[r, c] = "'" + (string)input[r, c];
            if (input.Length == 1) range.Value2 = input[0, 0];
            else range.Value2 = input;
            var actual = VisiblePasteData.Snapshot(range);
            for (int r = 0; r < actual.GetLength(0); r++)
                for (int c = 0; c < actual.GetLength(1); c++)
                    if (!object.Equals(actual[r, c], values[r, c]))
                        throw new InvalidOperationException("Excel 未能完整写入 " + range.Address[false, false] + "。");
        }

        internal static bool Paste(Excel.Application app, Excel.Range target, VisiblePasteData data,
                                   Func<PasteChoice?> choose, Func<int, bool, bool> confirm) {
            int end = CheckTarget(app, target);
            bool hidden;
            var ranges = Targets(target, end, data, choose, out hidden);
            if (ranges == null) return false;
            int occupied = 0, offset = 0;
            var blocks = new List<Block>();
            foreach (var range in ranges) {
                CheckWritable(range);
                var before = VisiblePasteData.Snapshot(range);
                foreach (var item in before) {
                    if (item is int || item is ErrorWrapper)
                        throw new InvalidOperationException("目标区域含有错误值，请先修正。");
                    if (item != null) occupied++;
                }
                var after = new object[before.GetLength(0), data.Columns];
                Array.Copy(data.Values, offset, after, 0, after.Length);
                offset += after.Length;
                blocks.Add(new Block { Range = range, Before = before, After = after });
            }
            if (occupied > 0 && !confirm(occupied, hidden)) return false;
            bool events = app.EnableEvents, updating = app.ScreenUpdating;
            int touched = 0;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                foreach (var block in blocks) {
                    touched++;
                    Write(block.Range, block.After);
                }
                return true;
            } catch (Exception ex) {
                var failed = new List<string>();
                for (int i = touched - 1; i >= 0; i--) {
                    try { Write(blocks[i].Range, blocks[i].Before); }
                    catch (Exception) { failed.Add(blocks[i].Range.Address[false, false]); }
                }
                throw new InvalidOperationException("粘贴未完成。" +
                    (failed.Count == 0 ? "已还原原有内容。" : "以下范围未能还原，请检查 " + string.Join("、", failed)) +
                    "\n" + ex.Message, ex);
            } finally {
                app.EnableEvents = events;
                app.ScreenUpdating = updating;
            }
        }
    }
}
