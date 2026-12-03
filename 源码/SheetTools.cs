using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    public static partial class Operations {
        const string IndexName = "_ChageToolbox_Index_v1";
        const string EntryTip = "查哥工具箱 · 打开工作表";
        const string ReturnTip = "查哥工具箱 · 返回目录";
        const string ReturnText = "返回目录";

        public static int HiddenCount(Excel.Workbook book) {
            return NormalSheets(book).Count(s => s.Visible != Excel.XlSheetVisibility.xlSheetVisible);
        }

        static string FirstCell(string sheet) {
            return "'" + sheet.Replace("'", "''") + "'!$A$1";
        }

        static Excel.Worksheet FindIndex(Excel.Workbook book) {
            Excel.Name marker;
            try { marker = book.Names.Item(IndexName); }
            catch (COMException) { return null; }
            // A deleted index leaves a #REF! name. Recreate its sheet on the next run.
            if (marker.RefersTo.EndsWith("#REF!")) return null;
            return marker.RefersToRange.Worksheet;
        }

        sealed class ReturnSlot {
            public Excel.Worksheet Sheet;
            public Excel.Range Old, Target;
        }

        static ReturnSlot LocateReturn(Excel.Worksheet sheet) {
            if (sheet.ProtectContents)
                throw new InvalidOperationException("请先解除工作表「" + sheet.Name + "」的保护，再添加返回链接。");
            Excel.Range row = sheet.Rows[1];
            var slot = new ReturnSlot { Sheet = sheet };
            foreach (Excel.Hyperlink link in row.Hyperlinks) {
                if (link.ScreenTip == ReturnTip && Equals(link.Range.Value2, ReturnText) && !(bool)link.Range.HasFormula) {
                    slot.Old = link.Range;
                    break;
                }
            }
            var last = row.Find("*", row.Cells[1,1], Excel.XlFindLookIn.xlFormulas,
                Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious,
                MatchCase:false, MatchByte:false, SearchFormat:false);
            if (last != null && slot.Old != null && last.Column == slot.Old.Column) {
                slot.Target = slot.Old;
                return slot;
            }
            int column = last == null ? 1 : last.MergeArea.Column + last.MergeArea.Columns.Count;
            int limit = row.Columns.Count;
            while (column <= limit) {
                Excel.Range cell = sheet.Cells[1,column];
                if (!(bool)cell.MergeCells && cell.Hyperlinks.Count == 0) {
                    slot.Target = cell;
                    return slot;
                }
                column = cell.MergeArea.Column + cell.MergeArea.Columns.Count;
            }
            throw new InvalidOperationException("工作表「" + sheet.Name + "」的首行右侧没有可放置返回链接的空单元格。");
        }

        public static Excel.Worksheet BuildIndex(Excel.Workbook book, bool addReturns, bool showHidden) {
            var app = book.Application;
            var index = FindIndex(book);
            var sheets = NormalSheets(book);
            if (sheets.Length == 0) throw new InvalidOperationException("当前工作簿没有普通工作表。");
            bool hasHidden = sheets.Any(s => s.Visible != Excel.XlSheetVisibility.xlSheetVisible);
            if (hasHidden && !showHidden) throw new InvalidOperationException("显示隐藏表后才能从目录跳转。");
            if (book.ProtectStructure && (index == null || index.Index != 1 || hasHidden))
                throw new InvalidOperationException("请先解除工作簿结构保护，再生成目录。");
            if (index != null && index.ProtectContents)
                throw new InvalidOperationException("请先解除目录工作表的保护，再刷新目录。");
            var entries = sheets.Where(s => index == null || s.Name != index.Name).ToArray();
            var returns = addReturns ? entries.Select(LocateReturn).ToArray() : new ReturnSlot[0];
            bool events = app.EnableEvents, screen = app.ScreenUpdating;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                if (index == null) {
                    var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (dynamic page in book.Sheets) names.Add((string)page.Name);
                    index = (Excel.Worksheet)book.Worksheets.Add(Before:book.Sheets[1]);
                    index.Name = UniqueName("目录", names, false);
                    book.Names.Add(IndexName, RefersTo:"=" + FirstCell(index.Name), Visible:false);
                }
                if (hasHidden)
                    foreach (var sheet in sheets)
                        if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible) sheet.Visible = Excel.XlSheetVisibility.xlSheetVisible;
                if (index.Index != 1) index.Move(Before:book.Sheets[1]);
                Excel.Range column = index.Columns[1];
                var links = column.Hyperlinks;
                for (int i = links.Count; i >= 1; i--) {
                    var link = links[i];
                    if (link.ScreenTip == EntryTip) link.Range.Clear();
                }
                Header(index, new[]{"工作表目录"});
                for (int i = 0; i < entries.Length; i++) {
                    Excel.Range cell = index.Cells[i+2,1];
                    index.Hyperlinks.Add(cell, "", FirstCell(entries[i].Name), EntryTip, entries[i].Name);
                }
                column.AutoFit();
                foreach (var slot in returns) {
                    if (slot.Old != null && slot.Old.Column == slot.Target.Column) {
                        slot.Old.Hyperlinks[1].SubAddress = IndexName;
                    } else {
                        slot.Sheet.Hyperlinks.Add(slot.Target, "", IndexName, ReturnTip, ReturnText);
                        if (slot.Old != null) slot.Old.ClearContents();
                    }
                }
                ((Excel._Worksheet)index).Activate();
                index.Range["A1"].Select();
                return index;
            } finally { app.EnableEvents = events; app.ScreenUpdating = screen; }
        }

        public static string ExportWorksheets(Excel.Workbook source, string parent) {
            var app = source.Application;
            var sheets = NormalSheets(source);
            if (sheets.Length == 0) throw new InvalidOperationException("当前工作簿没有普通工作表。");
            if (source.ProtectStructure) throw new InvalidOperationException("请先解除工作簿结构保护，再逐表导出。");
            bool hidden = HiddenCount(source) > 0;
            if (hidden && source.HasPassword)
                throw new InvalidOperationException("含隐藏表的加密工作簿请先另存为不加密的副本，再逐表导出。");
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Workbook open in app.Workbooks)
                if (open.Name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                    names.Add(Path.GetFileNameWithoutExtension(open.Name));
            string id = Guid.NewGuid().ToString("N");
            string stage = Path.Combine(parent, ".查哥导出-" + id);
            string destination = Path.Combine(parent, "逐表导出_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_" + id.Substring(0,8));
            string snapshot = null;
            Excel.Workbook privateBook = null;
            bool events = app.EnableEvents, alerts = app.DisplayAlerts, screen = app.ScreenUpdating;
            Directory.CreateDirectory(stage);
            try {
                app.EnableEvents = false;
                app.DisplayAlerts = false;
                app.ScreenUpdating = false;
                if (hidden) {
                    string ext = Path.GetExtension(source.Name);
                    if (String.IsNullOrEmpty(ext)) ext = source.HasVBProject ? ".xlsm" : ".xlsx";
                    snapshot = Path.Combine(Path.GetTempPath(), "Chage-" + id + ext);
                    source.SaveCopyAs(snapshot);
                    privateBook = OpenInput(app, snapshot);
                    foreach (var sheet in NormalSheets(privateBook)) sheet.Visible = Excel.XlSheetVisibility.xlSheetVisible;
                }
                foreach (var original in sheets) {
                    var tab = original.Visible == Excel.XlSheetVisibility.xlSheetVisible ? original :
                        (Excel.Worksheet)privateBook.Worksheets[original.Name];
                    try {
                        tab.Copy();
                        var single = app.ActiveWorkbook;
                        if (single == source || single == privateBook) throw new InvalidOperationException("Excel 未生成独立工作簿。");
                        try {
                            if (single.Sheets.Count != 1) throw new InvalidOperationException("导出的工作簿应只有一张工作表。");
                            // External workbook formulas have no self-contained target in the exported sheet.
                            var links = single.LinkSources(Excel.XlLink.xlExcelLinks) as Array;
                            if (links != null) foreach (string link in links) single.BreakLink(link, Excel.XlLinkType.xlLinkTypeExcelLinks);
                            string name = UniqueName(original.Name, names, true);
                            single.SaveAs(Path.Combine(stage, name + ".xlsx"), Excel.XlFileFormat.xlOpenXMLWorkbook, AddToMru:false);
                        } finally { single.Close(false); }
                    } catch (Exception ex) {
                        throw new InvalidOperationException("工作表「" + original.Name + "」导出失败：" + ex.Message, ex);
                    }
                }
                Directory.Move(stage, destination);
                return destination;
            } finally {
                try {
                    if (privateBook != null) privateBook.Close(false);
                    if (snapshot != null && File.Exists(snapshot)) File.Delete(snapshot);
                    if (Directory.Exists(stage)) Directory.Delete(stage, true);
                    source.Activate();
                } finally { app.DisplayAlerts = alerts; app.EnableEvents = events; app.ScreenUpdating = screen; }
            }
        }
    }
}
