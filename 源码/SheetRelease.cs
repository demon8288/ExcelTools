using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    public static partial class Operations {
        internal delegate void SheetReleaseAction(Excel.Workbook workbook, Excel.Worksheet worksheet);

        // 用你的 C# 语句替换标有 TODO 的整行。正常返回即记为已执行。
        internal static void CustomSheetRelease(Excel.Workbook workbook, Excel.Worksheet worksheet) {
            throw new SkipSheet("尚未填写自定义语句。"); // ' TODO: 在此填写自定义的语句
        }

        private sealed class SkipSheet : Exception {
            public SkipSheet(string reason) : base(reason) { }
        }

        internal static Excel.Workbook RunSheetRelease(Excel.Workbook workbook,
                SheetReleaseAction execute) {
            var app = workbook.Application;
            string workbookName = workbook.Name;
            var sheets = NormalSheets(workbook);
            if (sheets.Length == 0)
                throw new InvalidOperationException("当前工作簿中没有普通工作表。");

            var entries = new object[sheets.Length, 4];
            for (int i = 0; i < sheets.Length; i++) {
                entries[i, 0] = Literal(workbookName);
                entries[i, 1] = Literal("第 " + (i + 1) + " 张普通工作表");
                try {
                    entries[i, 1] = Literal(sheets[i].Name);
                    execute(workbook, sheets[i]);
                    entries[i, 2] = "已执行";
                } catch (SkipSheet skipped) {
                    entries[i, 2] = "未执行";
                    entries[i, 3] = Literal(skipped.Message);
                } catch (Exception error) {
                    entries[i, 2] = "失败";
                    entries[i, 3] = Literal(error.Message);
                }
            }

            var log = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
            try {
                var page = (Excel.Worksheet)log.Worksheets[1];
                page.Name = "解除日志";
                Header(page, new[] {"工作簿", "工作表", "结果", "原因"});
                Excel.Range rows = page.Cells[2, 1].Resize[sheets.Length, 4];
                rows.Value2 = entries;
                Fit(page);
                return log;
            } catch {
                log.Close(false);
                throw;
            }
        }
    }
}
