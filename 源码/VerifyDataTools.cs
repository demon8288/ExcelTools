using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

internal static class VerifyDataTools {
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr handle, out uint process);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool IsWow64Process(IntPtr handle, out bool underWow);

    static void Check(bool success, string test) {
        if (!success) throw new Exception(test);
        Console.WriteLine("OK " + test);
    }
    static void Refuses(Action action, string reason) {
        try { action(); }
        catch (InvalidOperationException e) {
            Check(e.Message.Contains(reason), "阻止写入 " + e.Message);
            return;
        }
        throw new Exception("未阻止写入：" + reason);
    }

    static void CheckDialogs(Excel.Worksheet sheet, string folder) {
        var doc = new XmlDocument();
        var dll = typeof(DataTools).Assembly;
        using (var xml = dll.GetManifestResourceStream("ribbon.xml")) doc.Load(xml);
        foreach (var id in new[] { "residentId", "bankAmount", "colorStats" }) {
            var button = doc.SelectSingleNode("//*[@id='" + id + "']");
            Check(button != null && button.Attributes["onAction"].Value == "Click" &&
                button.ParentNode.Attributes["label"].Value == "数据处理", id + " 功能区入口");
            foreach (int size in new[] { 16, 32 })
                using (var stream = dll.GetManifestResourceStream(id + "-" + size + ".png"))
                using (var icon = new Bitmap(stream))
                    Check(icon.Width == size && icon.Height == size, id + " 图标 " + size);

            using (var form = new DataToolsDialog(id, sheet.Range["A2:A6"])) {
                var boxes = form.Controls.OfType<CheckBox>().ToArray();
                var radios = form.Controls.OfType<RadioButton>().ToArray();
                if (id == "residentId") {
                    var date = form.Controls.OfType<DateTimePicker>().Single();
                    Check(boxes.Length == 5 && !boxes.Last().Checked && date.Value.Date == DateTime.Today, "身份证选项默认值");
                    boxes[2].Checked = false;
                    Check(!date.Enabled, "不提取年龄时禁用截止日");
                    boxes[2].Checked = true;
                } else if (id == "bankAmount") {
                    radios[1].Checked = true;
                    Check(radios.Length == 2 && !radios[0].Checked && form.Controls.OfType<Label>().Any(
                        l => l.Text.Contains("贰佰圆正")), "切换转换方向");
                    radios[0].Checked = true;
                } else {
                    Check(radios.Length == 2 && boxes.Length == 10 && boxes[0].Checked && boxes[1].Checked,
                        "填充色和字体色、默认条件格式和可见单元格");
                    for (int i = 2; i < 9; i++) boxes[i].Checked = i == 5;
                    Check(!boxes[9].Checked, "单项不带表头");
                    boxes[2].Checked = boxes[6].Checked = true;
                    Check(boxes[9].Checked, "多项带表头");
                }
                if (!String.IsNullOrEmpty(folder)) {
                    Directory.CreateDirectory(folder);
                    form.StartPosition = FormStartPosition.Manual;
                    form.Location = new Point(-16000, -16000);
                    form.Show();
                    form.Update();
                    using (var bmp = new Bitmap(form.Width, form.Height)) {
                        form.DrawToBitmap(bmp, new Rectangle(Point.Empty, bmp.Size));
                        bmp.Save(Path.Combine(folder, id + ".png"), System.Drawing.Imaging.ImageFormat.Png);
                    }
                    form.Hide();
                }
            }
        }
    }

    // Use actual controls with ranges from the disposable workbook. No mouse or keyboard
    // automation, registry writes, or interaction with the user's active Excel instance.
    static void CheckDialogActions(Excel.Worksheet sheet) {
        var source = sheet.Range["A1:A3"];
        source.Value2 = new object[,] { { 100d }, { 200d }, { 300d } };
        sheet.Range["A1:A2"].Font.Color = 255;
        sheet.Range["A3"].Font.Color = 0;
        using (var form = new DataToolsDialog("colorStats", source)) {
            form.StartPosition = FormStartPosition.Manual;
            form.Location = new Point(-16000, -16000);
            form.Show();
            var boxes = form.Controls.OfType<CheckBox>().ToArray();
            for (int i = 2; i < 9; i++) boxes[i].Checked = i == 2 || i == 5;
            var buttons = form.Controls.OfType<Button>().ToArray();
            form.Controls.OfType<RadioButton>().Last().Checked = true;
            buttons.Single(b => b.Text == "识别选区颜色").PerformClick();
            var palette = form.Controls.OfType<ComboBox>().Single();
            palette.DroppedDown = false;
            Check(palette.Items.Count == 2 && palette.Items.Contains(255), "弹窗按字体颜色列出两个色块");
            palette.SelectedItem = 255;
            var output = buttons.Last(b => b.Text == "选择…");
            output.PerformClick();
            form.ApplySelection(sheet.Range["D2"]);
            form.Execute();
            Check((string)sheet.Range["E2"].Value2 == "求和" && (double)sheet.Range["D3"].Value2 == 2 &&
                (double)sheet.Range["E3"].Value2 == 300, "弹窗自动列色并写入多项统计");
            buttons.Single(b => b.Text == "样本取色…").PerformClick();
            form.ApplySelection(sheet.Range["A3"]);
            boxes[9].Checked = false;
            output.PerformClick();
            form.ApplySelection(sheet.Range["D5"]);
            form.Execute();
            Check((double)sheet.Range["D5"].Value2 == 1 && (double)sheet.Range["E5"].Value2 == 300,
                "弹窗重新点选字体样本、取消表头");
        }
        using (var next = new DataToolsDialog("colorStats", source)) {
            var boxes = next.Controls.OfType<CheckBox>().Skip(2).Take(7).ToArray();
            Check(boxes.Count(b => b.Checked) == 2 && boxes[0].Checked && boxes[3].Checked,
                "再次打开窗口记住统计项目");
        }
    }

    static void CheckFilteredOutput(Excel.Worksheet sheet) {
        var selection = sheet.Range["A1:D5"];
        selection.Value2 = new object[,] { { "部门", "金额", "大写", "其他" },
            { "乙", 10d, null, null }, { "甲", 20d, null, null },
            { "乙", 30d, null, null }, { "甲", 40d, null, null } };
        sheet.Range["F2:F5"].NumberFormat = "@";
        for (int r = 2; r <= 5; r++) sheet.Range["F" + r].Value2 =
            r % 2 == 0 ? "999999202402090023" : "999999202402100017";
        selection.AutoFilter(1, "甲");
        try {
            DataTools.Amounts(sheet.Range["B2:B5"], sheet.Range["C2"], true);
            string[] expected = { "壹拾元整", "贰拾元整", "叁拾元整", "肆拾元整" };
            for (int i = 0; i < expected.Length; i++) {
                string address = "C" + (2 + i);
                object actual = sheet.Range[address].Value2;
                Check(expected[i].Equals(actual), "筛选中逐行对齐 " + address + " 实际 " + actual);
            }
            DataTools.Ids(sheet.Range["F2:F5"], sheet.Range["G2"], new[] { true, false, false, true },
                false, DateTime.Today);
            for (int r = 2; r <= 5; r++)
                Check((string)sheet.Range["H" + r].Value2 == (r % 2 == 0 ? "兔" : "龙") &&
                    sheet.Range["G" + r].Value2 is double && sheet.Range["G" + r].Value is DateTime,
                    "筛选中日期和属相逐行对齐 " + r + " 日期=" + sheet.Range["G" + r].Value2 +
                    " 格式=" + sheet.Range["G" + r].NumberFormat + " 属相=" + sheet.Range["H" + r].Value2);
            sheet.Range["B2:B5"].Interior.Color = 65535;
            sheet.Range["D2:D5"].Interior.Color = 65535;
            sheet.Range["D2:D5"].Value2 = 1d;
            sheet.Range["D2"].EntireColumn.Hidden = true;
            var separate = sheet.Application.Union(sheet.Range["B2:B5"], sheet.Range["D2:D5"]);
            DataTools.Statistics(separate, sheet.Range["J7"], null, false, true, true, 65535,
                new[] { true, false, false, true, false, false, false }, false);
            Check((double)sheet.Range["J7"].Value2 == 2 && (double)sheet.Range["K7"].Value2 == 60,
                "首行被筛掉且另一块区域隐藏时按可见范围计算");
            Check(sheet.FilterMode && true.Equals(sheet.Range["B2"].EntireRow.Hidden),
                "不改变筛选状态");
        } finally {
            sheet.Range["D2"].EntireColumn.Hidden = false;
            sheet.AutoFilterMode = false;
        }
    }

    static void CheckWrite(Excel.Worksheet sheet) {
        var a = sheet.Range["A2:A4"];
        a.Value2 = new object[,] { { 100d }, { 200d }, { 300d } };
        a.Interior.Color = 65535;
        var first = sheet.Range["A2"];
        var sum = new[] { false, false, false, true, false, false, false };
        var counts = new[] { true, false, false, true, true, false, false };
        var start = sheet.Range["E2"];
        var last = sheet.Range["G3"];
        last.Formula = "=\"\"";
        Refuses(() => DataTools.Statistics(a, start, first, false, true, true, 0, counts, true), "已有内容");
        Check(start.Value2 == null && (bool)last.HasFormula, "表头和结果整体检查，保留空字符串公式");
        last.ClearContents();
        DataTools.Statistics(a, start, first, false, true, true, 0, counts, true);
        Check((string)start.Value2 == "同色单元格数" && (double)last.Value2 == 200 &&
            (double)sheet.Range["F3"].Value2 == 600 && (double)sheet.Range["E3"].Value2 == 3,
            "统计项目和表头顺序、样本取色");
        first.Interior.Color = 255;
        DataTools.Statistics(a, sheet.Range["H3"], null, false, true, true, 65535, sum, false);
        Check((double)sheet.Range["H3"].Value2 == 500 && (double)sheet.Range["F3"].Value2 == 600 &&
            !(bool)sheet.Range["H3"].HasFormula, "改色后重新写入固定值，保留原统计值");
        var empty = sheet.Range["J3"];
        Refuses(() => DataTools.Statistics(a, empty, empty, false, true, true, 0, sum, false), "重叠");
        Refuses(() => DataTools.Amounts(a, first, true), "重叠");
        sheet.Range["L4:M4"].Merge();
        Refuses(() => DataTools.Amounts(a, sheet.Range["L2"], true), "合并");
        sheet.Range["P4"].Value2 = "原值";
        Refuses(() => DataTools.Ids(a, sheet.Range["O2"], new[] { true, true, false, false }, false, DateTime.Today), "已有内容");
        Check(sheet.Range["O2"].Value2 == null && (string)sheet.Range["P4"].Value2 == "原值", "身份证输出末格冲突时整批未写入");
        Refuses(() => DataTools.Amounts(a, sheet.Range["XFD1048576"], true), "边界");
        Check((double)first.Value2 == 100 && empty.Value2 == null, "原区域和空白样本未改变");
    }

    internal static void Run(string folder) {
        VerifyResidentId.Run();
        Check(true, "身份证算法、校验码、生日、春节、闰日和旧号");
        VerifyBankAmount.Run();
        Application.EnableVisualStyles();
        int[] previous = Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToArray();
        var app = new Excel.Application();
        uint pid;
        GetWindowThreadProcessId(new IntPtr(app.Hwnd), out pid);
        if (pid == 0 || previous.Contains((int)pid))
            throw new Exception("未取得独立 Excel，取消验收。");
        Excel.Workbook book = null;
        try {
            bool wow;
            using (var process = Process.GetProcessById((int)pid)) {
                if (!IsWow64Process(process.Handle, out wow)) throw new Exception("无法确认 Excel 位数。");
            }
            Console.WriteLine("Excel " + app.Version + " build " + app.Build + " " +
                (Environment.Is64BitOperatingSystem && !wow ? "x64" : "x86") + " PID " + pid);
            app.DisplayAlerts = false;
            book = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
            Excel.Worksheet first = (Excel.Worksheet)book.Sheets[1];
            CheckDialogs(first, folder);
            VerifyResidentId.RunExcel(first);
            Check(true, "身份证实机提取、日期系统、单项和多项");
            VerifyBankAmount.RunExcel((Excel.Worksheet)book.Worksheets.Add());
            Check(true, "金额实机双向转换和源公式保护");
            VerifyColorStats.Run(app, (Excel.Worksheet)book.Worksheets.Add());
            CheckWrite((Excel.Worksheet)book.Worksheets.Add());
            CheckFilteredOutput((Excel.Worksheet)book.Worksheets.Add());
            CheckDialogActions((Excel.Worksheet)book.Worksheets.Add());
            Check(app.EnableEvents, "事件状态恢复");
        } finally {
            try { if (book != null) book.Close(false); }
            finally { app.Quit(); }
        }
    }
}
