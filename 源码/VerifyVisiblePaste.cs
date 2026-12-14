using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifyVisiblePaste {
    static readonly int[] Rows = {2, 8, 14, 20};
    static void Check(bool ok, string name) {
        if (!ok) throw new Exception(name);
        Console.WriteLine("OK " + name);
    }
    static void Reject(Action action, string reason) {
        try { action(); }
        catch (InvalidOperationException ex) {
            Check(ex.Message.Contains(reason), "拦截 " + reason + " / " + ex.Message);
            return;
        }
        throw new Exception("未拦截 " + reason);
    }
    static PasteChoice? NoChoice() { throw new Exception("不应询问粘贴方式"); }
    static bool NoOverwrite(int count, bool hidden) { throw new Exception("不应覆盖已有内容"); }

    static void Dialog(string path) {
        var ui = new XmlDocument();
        ui.LoadXml(new Ribbon().GetCustomUI(null));
        Check(ui.SelectNodes("//*[@id='pasteVisible' and @label='可见粘贴' and @onAction='Click']").Count == 1 &&
            ui.SelectNodes("//*[@id='pasteVisibleReset' and @onAction='Click']").Count == 1, "按钮及恢复提示菜单");
        foreach (int size in new[] {16, 32}) {
            using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("pasteVisible-" + size + ".png"))
            using (var image = new Bitmap(stream))
                Check(image.Width == size && image.Height == size, "内嵌图标 " + size);
        }
        using (var form = new VisiblePasteDialog()) {
            form.ShowInTaskbar = false;
            form.StartPosition = FormStartPosition.Manual;
            form.Location = new Point(-20000, -20000);
            form.Show();
            using (var image = new Bitmap(form.Width, form.Height)) {
                form.DrawToBitmap(image, new Rectangle(Point.Empty, form.Size));
                image.Save(path, ImageFormat.Png);
            }
            Check(form.Choice == PasteChoice.Visible && !form.Remember, "默认跳过隐藏行，不自动记住");
            form.Controls.OfType<RadioButton>().Single(c => c.Text.Contains("连续")).Checked = true;
            form.Controls.OfType<CheckBox>().Single().Checked = true;
            Check(form.Choice == PasteChoice.Continuous && form.Remember, "可改选连续粘贴并记住");
            form.CancelButton.PerformClick();
            Check(form.DialogResult == DialogResult.Cancel, "可取消");
        }
        Console.WriteLine("OK 界面预览 " + path);
    }

    static void Filter(X.Worksheet sheet, bool table) {
        sheet.Range["A1"].Value2 = "部门";
        sheet.Range["A2:A20"].Value2 = 2d;
        foreach (int row in Rows) sheet.Cells[row, 1].Value2 = 1d;
        if (table) {
            sheet.Range["B1"].Value2 = "粘贴值";
            var list = sheet.ListObjects.Add(X.XlListObjectSourceType.xlSrcRange, sheet.Range["A1:B20"],
                Type.Missing, X.XlYesNoGuess.xlYes);
            list.Range.AutoFilter(1, "1");
        } else sheet.Range["A1:A20"].AutoFilter(1, "1");
        Check(sheet.FilterMode && sheet.Range["C2:C20"].SpecialCells(X.XlCellType.xlCellTypeVisible).Count == 4,
            sheet.Name + " 可见行 2、8、14、20");
    }

    static void Results(X.Workbook book) {
        var sheet = (X.Worksheet)book.Worksheets[1];
        var choices = (X.Worksheet)book.Worksheets[2];
        Check((string)sheet.Range["A1"].Value2 == "部门" && sheet.FilterMode && choices.FilterMode, "标题和筛选均保留");
        for (int row = 2; row <= 20; row++) {
            int index = Array.IndexOf(Rows, row);
            object visible = index < 0 ? null : (object)((index + 1) * 10d);
            object continuous = row > 5 ? null : (object)((row - 1) * 10d);
            if (!object.Equals(sheet.Cells[row, 1].Value2, index >= 0 ? 1d : 2d) ||
                sheet.Cells[row, 2].Value2 != null || !object.Equals(sheet.Cells[row, 3].Value2, index >= 0 ? (object)1d : null) ||
                !object.Equals(choices.Cells[row, 3].Value2, visible) || !object.Equals(choices.Cells[row, 5].Value2, continuous))
                throw new Exception("可见或连续粘贴行号不符 " + row);
        }
        Check(sheet.Range["C21"].Value2 == null && choices.Range["C21"].Value2 == null,
            "筛选结果 A 至 C，连续源 10/20/30/40 分别落在 C2、8、14、20 和 E2:E5，未越界");
    }

    static void Cases(X.Application app, X.Workbook book) {
        var screen = (X.Worksheet)book.Worksheets[1];
        var choices = (X.Worksheet)book.Worksheets.Add(After: screen);
        var plain = (X.Worksheet)book.Worksheets.Add(After: choices);
        var table = (X.Worksheet)book.Worksheets.Add(After: plain);
        screen.Name = "筛选到筛选";
        choices.Name = "两种粘贴";
        plain.Name = "连续来源";
        table.Name = "表格筛选";
        Filter(screen, false);
        Filter(choices, false);
        Filter(table, true);
        plain.Range["A1"].Value2 = "数据";
        plain.Range["A2:A5"].Value2 = new object[,] {{10d},{20d},{30d},{40d}};
        var normal = VisiblePasteData.Read(plain.Range["A2:A5"]);
        var filtered = VisiblePasteData.Read(screen.Range["A2:A20"]);
        Check(!normal.Filtered && filtered.Filtered && filtered.Rows == 4, "区分普通连续来源与筛选来源");
        Reject(() => VisiblePaste.Paste(app, plain.Range["C2"], normal, NoChoice, NoOverwrite), "筛选条件");
        plain.Range["A1:A5"].AutoFilter(1, "10");
        plain.ShowAllData();
        Check(plain.AutoFilterMode && !plain.FilterMode, "测试表只显示箭头，未应用条件");
        Reject(() => VisiblePaste.Paste(app, plain.Range["C2"], normal, NoChoice, NoOverwrite), "筛选条件");
        Reject(() => VisiblePaste.Paste(app, screen.Range["C1"], filtered, NoChoice, NoOverwrite), "表头");
        Reject(() => VisiblePaste.Paste(app, screen.Range["C8"], filtered, NoChoice, NoOverwrite), "可见行");
        Reject(() => VisiblePaste.Paste(app, screen.Range["C2:C14"], filtered, NoChoice, NoOverwrite), "可见行");
        Check(!VisiblePaste.Paste(app, choices.Range["C2"], normal, () => null, NoOverwrite) &&
            app.WorksheetFunction.CountA(choices.Range["C2:C20"]) == 0, "取消方式选择未写入");
        int prompts = 0;
        app.EnableEvents = app.ScreenUpdating = true;
        VisiblePaste.Paste(app, screen.Range["C2:C20"], filtered, NoChoice, NoOverwrite);
        VisiblePaste.Paste(app, choices.Range["C2"], normal, () => { prompts++; return PasteChoice.Visible; }, NoOverwrite);
        VisiblePaste.Paste(app, choices.Range["E2:E20"], normal, () => { prompts++; return PasteChoice.Continuous; }, NoOverwrite);
        Check(prompts == 2 && app.EnableEvents && app.ScreenUpdating, "仅连续来源询问方式，保留 Excel 状态");
        Check(!VisiblePaste.Paste(app, choices.Range["C2"], filtered, NoChoice, (count, hidden) => {
            Check(count == 4 && !hidden, "可见范围覆盖确认"); return false;
        }), "取消覆盖");
        app.EnableEvents = app.ScreenUpdating = false;
        VisiblePaste.Paste(app, table.Range["B2"], normal, () => PasteChoice.Visible, NoOverwrite);
        Check((double)table.Range["B20"].Value2 == 40d && table.Range["B3"].Value2 == null &&
            !app.EnableEvents && !app.ScreenUpdating, "Excel 表格筛选和关闭的开关");
        choices.Range["G2:G20"].Value2 = "隐藏行原文";
        foreach (int i in Rows) choices.Cells[i, 7].Value2 = (double)i;
        choices.Range["I3"].Formula = "=123";
        var distinct = VisiblePasteData.Read(choices.Range["G2:G20"]);
        VisiblePaste.Paste(app, choices.Range["I2"], distinct, NoChoice, NoOverwrite);
        Check((double)choices.Range["I8"].Value2 == 8d && (double)choices.Range["I20"].Value2 == 20d &&
            (string)choices.Range["I3"].Formula == "=123", "不同值按可见顺序写入，保留隐藏公式");
        plain.Range["C2"].NumberFormat = "@";
        plain.Range["C2"].Value2 = "00123";
        plain.Range["C3"].NumberFormat = "@";
        plain.Range["C3"].Value2 = "=1+2";
        plain.Range["C4"].Formula = "=3+4";
        plain.Range["D2:D5"].Value2 = new object[,] {{"甲\n乙"}, {0d}, {false}, {"  前后  "}};
        var mixed = VisiblePasteData.Read(plain.Range["C2:D5"]);
        choices.Range["K2:K20"].NumberFormat = "00000";
        VisiblePaste.Paste(app, choices.Range["K2"], mixed, () => PasteChoice.Visible, NoOverwrite);
        Check((string)choices.Range["K2"].Value2 == "00123" && (string)choices.Range["K8"].Value2 == "=1+2" &&
            object.Equals(choices.Range["K8"].HasFormula, false) && (double)choices.Range["K14"].Value2 == 7d &&
            (string)choices.Range["K14"].Text == "00007" && choices.Range["K20"].Value2 == null &&
            (string)choices.Range["L2"].Value2 == "甲\n乙" && (string)choices.Range["L20"].Value2 == "  前后  ",
            "多列、空白占位、前导零、公式取值、文本不求值、换行和目标格式");
        choices.Range["M20"].Formula = "=2";
        Reject(() => VisiblePaste.Paste(app, choices.Range["M2"], filtered, NoChoice, NoOverwrite), "公式");
        Check(choices.Range["M2"].Value2 == null, "末行不能写时首行未修改");
        choices.Range["N14:O14"].Merge();
        Reject(() => VisiblePaste.Paste(app, choices.Range["N2"], filtered, NoChoice, NoOverwrite), "合并");
        choices.Protect();
        Reject(() => VisiblePaste.Paste(app, choices.Range["P2"], filtered, NoChoice, NoOverwrite), "保护");
        choices.Unprotect();
        Results(book);
        ((X._Worksheet)screen).Activate();
        screen.Range["C2"].Select();
    }

    [DllImport("user32.dll")]
    static extern uint GetClipboardSequenceNumber();

    // Only the opt-in copy test touches the clipboard. Keep existing images/text in memory
    // and decline the test when an application-specific format cannot be restored.
    static void NativeCopy(X.Application app, X.Workbook book) {
        uint original = GetClipboardSequenceNumber(), ours = original;
        var old = Clipboard.GetDataObject();
        var saved = new DataObject();
        string[] formats = old == null ? new string[0] : old.GetFormats(false);
        string[] supported = {"Text", "UnicodeText", "OEMText", "Locale", "HTML Format", "Rich Text Format",
            "PNG", "Bitmap", "DeviceIndependentBitmap", "Format17", "JFIF", "System.String", "System.Drawing.Bitmap",
            "DataObject", "Ole Private Data", "ExcludeClipboardContentFromMonitorProcessing",
            "CanIncludeInClipboardHistory", "CanUploadToCloudClipboard"};
        if (formats.Except(supported).Any()) throw new Exception("剪贴板正被其他应用使用，未做改动。");
        foreach (string format in formats) {
            object content = old.GetData(format, false);
            if (content != null) saved.SetData(format, false, content);
        }
        if (formats.Length > 0 && saved.GetFormats(false).Length == 0) throw new Exception("无法保留原剪贴板。");
        try {
            CopyCases(app, book, range => {
                if (ours != GetClipboardSequenceNumber()) throw new Exception("剪贴板已改变，停止测试。");
                range.Copy();
                ours = GetClipboardSequenceNumber();
            });
        } finally {
            if (ours != original && ours == GetClipboardSequenceNumber()) {
                app.CutCopyMode = (X.XlCutCopyMode)0;
                if (formats.Length == 0) Clipboard.Clear();
                else Clipboard.SetDataObject(saved, true);
                Console.WriteLine("OK 已恢复剪贴板");
            }
        }
    }

    static void CopyCases(X.Application app, X.Workbook book, Action<X.Range> copy) {
        var screen = (X.Worksheet)book.Worksheets[1];
        var plain = (X.Worksheet)book.Worksheets[3];
        ((X._Worksheet)screen).Activate();
        copy(screen.Range["A2:A20"]);
        screen.Range["E2"].Select();
        var filtered = VisiblePasteData.FromCopy(app, Clipboard.GetDataObject());
        Check(filtered != null && filtered.Filtered && filtered.Rows == 4, "真实 Excel 筛选复制识别");
        VisiblePaste.Paste(app, screen.Range["E2"], filtered, NoChoice, NoOverwrite);
        ((X._Worksheet)plain).Activate();
        copy(plain.Range["A2:A5"]);
        ((X._Worksheet)screen).Activate();
        screen.Range["G2"].Select();
        var normal = VisiblePasteData.FromCopy(app, Clipboard.GetDataObject());
        Check(normal != null && !normal.Filtered && normal.Rows == 4, "真实 Excel 跨表连续复制识别");
        VisiblePaste.Paste(app, screen.Range["G2"], normal, () => PasteChoice.Visible, NoOverwrite);
        Check((double)screen.Range["E20"].Value2 == 1d && screen.Range["E3"].Value2 == null &&
            (double)screen.Range["G20"].Value2 == 40d && screen.Range["G3"].Value2 == null, "真实复制的最终落点");
    }

    internal static void Run(X.Application app, bool native) {
        Application.EnableVisualStyles();
        string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "验收");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "可见粘贴-" + Guid.NewGuid().ToString("N").Substring(0, 8));
        Dialog(path + ".png");
        Console.WriteLine("Excel " + app.Version + " " + app.OperatingSystem);
        var book = app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try {
            Cases(app, book);
            book.SaveAs(path + ".xlsx", X.XlFileFormat.xlOpenXMLWorkbook);
            if (native) NativeCopy(app, book);
        } finally { book.Close(false); }
        book = app.Workbooks.Open(path + ".xlsx", UpdateLinks: 0, ReadOnly: true);
        try { Results(book); }
        finally { book.Close(false); }
        Console.WriteLine("OK 保存重开 " + path + ".xlsx");
    }
}
