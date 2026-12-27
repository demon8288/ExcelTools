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

    static CheckBox Box(Form form, string caption) {
        return form.Controls.OfType<CheckBox>().Single(c => c.Text == caption);
    }

    static void SaveForm(Form form, string folder, string name) {
        if (String.IsNullOrEmpty(folder)) return;
        Directory.CreateDirectory(folder);
        form.Update();
        using (var bmp = new Bitmap(form.Width, form.Height)) {
            form.DrawToBitmap(bmp, new Rectangle(Point.Empty, bmp.Size));
            bmp.Save(Path.Combine(folder, name + ".png"), System.Drawing.Imaging.ImageFormat.Png);
        }
    }

    static void CheckDialogs(Excel.Worksheet sheet, string folder, bool colorOnly) {
        var doc = new XmlDocument();
        var dll = typeof(DataTools).Assembly;
        using (var xml = dll.GetManifestResourceStream("ribbon.xml")) doc.Load(xml);
        foreach (var id in new[] { "residentId", "bankAmount", "colorStats" }) {
            if (colorOnly && id != "colorStats") continue;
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
                    Check(radios.Length == 0 && Box(form, "填充颜色").Checked && !Box(form, "字体颜色").Checked &&
                        Box(form, "包含条件格式产生的颜色").Checked && Box(form, "仅统计可见单元格").Checked,
                        "默认仅勾选填充颜色，包含条件格式且仅统计可见单元格");
                    foreach (string label in ColorStats.Labels) Box(form, label).Checked = label == "求和";
                    Check(!Box(form, "写入表头").Checked, "单项不带表头");
                    Box(form, "同色单元格数").Checked = Box(form, "平均值").Checked = true;
                    Check(Box(form, "写入表头").Checked, "多项带表头");
                }
                if (!String.IsNullOrEmpty(folder)) {
                    form.StartPosition = FormStartPosition.Manual;
                    form.Location = new Point(-16000, -16000);
                    form.Show();
                    SaveForm(form, folder, colorOnly ? "colorStats-single" : id);
                    form.Hide();
                }
            }
        }
    }

    // Use actual controls with ranges from the disposable workbook. No mouse or keyboard
    // automation, registry writes, or interaction with the user's active Excel instance.
    static void CheckDialogActions(Excel.Worksheet sheet, string folder) {
        var source = sheet.Range["A2:A4"];
        source.Value2 = new object[,] { { 100d }, { 200d }, { 300d } };
        source.Interior.Color = 65535;
        sheet.Range["A3"].Interior.Color = 16777215;
        sheet.Range["A2"].Font.Color = 0;
        sheet.Range["A3:A4"].Font.Color = 255;
        using (var form = new DataToolsDialog("colorStats", source)) {
            form.StartPosition = FormStartPosition.Manual;
            form.Location = new Point(-16000, -16000);
            form.Show();
            var fill = Box(form, "填充颜色");
            var font = Box(form, "字体颜色");
            var headers = Box(form, "写入表头");
            foreach (string label in ColorStats.Labels) Box(form, label).Checked = label == "求和";
            var buttons = form.Controls.OfType<Button>().ToArray();
            var confirm = buttons.Single(b => b.Text == "确定");
            var pickFill = buttons.Single(b => b.AccessibleName == "填充颜色样本取色");
            var pickFont = buttons.Single(b => b.AccessibleName == "字体颜色样本取色");
            var scanFill = buttons.Single(b => b.AccessibleName == "填充颜色识别选区颜色");
            var scanFont = buttons.Single(b => b.AccessibleName == "字体颜色识别选区颜色");
            var fillList = form.Controls.OfType<ComboBox>().Single(c => c.AccessibleName == "填充颜色目标色");
            var fontList = form.Controls.OfType<ComboBox>().Single(c => c.AccessibleName == "字体颜色目标色");
            var output = buttons.Last(b => b.Text == "选择…");
            Action<string> locate = address => { output.PerformClick(); form.ApplySelection(sheet.Range[address]); };
            locate("D2");
            fill.Checked = false;
            Check(!confirm.Enabled && !pickFill.Enabled && !scanFont.Enabled, "未勾选时禁用提交和取色");
            Refuses(() => form.Execute(), "至少勾选");
            fill.Checked = true;
            Refuses(() => form.Execute(), "填充颜色");
            pickFill.PerformClick();
            form.ApplySelection(sheet.Range["A2"]);
            Check(confirm.Enabled && !fontList.Enabled, "填充样本单选可提交");
            form.Execute();
            Check((double)sheet.Range["D2"].Value2 == 400, "单选黄底写入 400");
            font.Checked = true;
            locate("D3");
            Check(!confirm.Enabled && (int)fillList.SelectedItem == 65535, "勾选字体后保留底色，缺字色不提交");
            Refuses(() => form.Execute(), "字体颜色");
            scanFont.PerformClick();
            fontList.DroppedDown = false;
            Check(fontList.Items.Count == 2 && fontList.Items.Contains(255) && !confirm.Enabled,
                "列出两种字色后等待明确选色");
            fontList.SelectedItem = 255;
            form.Execute();
            Check((double)sheet.Range["D3"].Value2 == 300, "填充样本与自动识别字色组合得 300");
            fill.Checked = false;
            locate("D4");
            form.Execute();
            Check((double)sheet.Range["D4"].Value2 == 500, "单选红字忽略上次底色，写入 500");
            fill.Checked = true;
            pickFont.PerformClick();
            form.ApplySelection(sheet.Range["A3"]);
            Box(form, "同色单元格数").Checked = true;
            locate("F2");
            Check(headers.Checked && confirm.Enabled, "两项独立取样，多选指标自动带表头");
            SaveForm(form, folder, "colorStats-dual");
            form.Execute();
            Check((string)sheet.Range["G2"].Value2 == "求和" && (double)sheet.Range["F3"].Value2 == 1 &&
                (double)sheet.Range["G3"].Value2 == 300, "两个不同样本只输出一组结果");
            scanFill.PerformClick();
            fillList.DroppedDown = false;
            Check(fillList.Items.Count == 2 && (int)fontList.SelectedItem == 255, "识别选区填充色时保留字体样本");
            fillList.SelectedItem = 16777215;
            headers.Checked = false;
            locate("F5");
            form.Execute();
            Check((double)sheet.Range["F5"].Value2 == 1 && (double)sheet.Range["G5"].Value2 == 200,
                "自动识别底色与字体样本混用，手动取消表头");
            scanFont.PerformClick();
            fontList.DroppedDown = false;
            fontList.SelectedItem = 255;
            fillList.SelectedItem = 65535;
            locate("F7");
            form.Execute();
            Check((double)sheet.Range["F7"].Value2 == 1 && (double)sheet.Range["G7"].Value2 == 300,
                "两个颜色列表分别选色，仅统计黄底红字");
            Box(form, "求和").Checked = Box(form, "同色单元格数").Checked = false;
            Check(!confirm.Enabled, "未选统计项目时禁止提交");
            Refuses(() => form.Execute(), "统计项目");
            Box(form, "求和").Checked = Box(form, "同色单元格数").Checked = true;
            Box(form, "仅统计可见单元格").Checked = false;
            Check(!confirm.Enabled && !(fillList.SelectedItem is int) && !(fontList.SelectedItem is int),
                "更改可见范围重置两个目标色");
            pickFill.PerformClick(); form.ApplySelection(sheet.Range["A2"]);
            pickFont.PerformClick(); form.ApplySelection(sheet.Range["A3"]);
            Box(form, "包含条件格式产生的颜色").Checked = false;
            Check(!confirm.Enabled && !(fillList.SelectedItem is int) && !(fontList.SelectedItem is int),
                "更改条件格式开关重置两个目标色");
            pickFill.PerformClick(); form.ApplySelection(sheet.Range["A2"]);
            pickFont.PerformClick(); form.ApplySelection(sheet.Range["A3"]);
            buttons.First(b => b.Text == "选择…").PerformClick();
            form.ApplySelection(sheet.Range["A2:A3"]);
            Check(!confirm.Enabled && !(fillList.SelectedItem is int) && !(fontList.SelectedItem is int),
                "重新选择来源区域后要求重新取色");
        }
        using (var next = new DataToolsDialog("colorStats", source)) {
            var boxes = ColorStats.Labels.Select(label => Box(next, label)).ToArray();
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
            DataTools.Statistics(separate, sheet.Range["J7"], 65535, null, true, true,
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

    static void CheckWrite(Excel.Worksheet sheet, bool colorOnly) {
        var a = sheet.Range["A2:A4"];
        a.Value2 = new object[,] { { 100d }, { 200d }, { 300d } };
        a.Interior.Color = 65535;
        var first = sheet.Range["A2"];
        var sum = new[] { false, false, false, true, false, false, false };
        var counts = new[] { true, false, false, true, true, false, false };
        var start = sheet.Range["E2"];
        var last = sheet.Range["G3"];
        last.Formula = "=\"\"";
        Refuses(() => DataTools.Statistics(a, start, null, null, true, true, counts, true, first), "已有内容");
        Check(start.Value2 == null && (bool)last.HasFormula, "表头和结果整体检查，保留空字符串公式");
        last.ClearContents();
        DataTools.Statistics(a, start, null, null, true, true, counts, true, first);
        Check((string)start.Value2 == "同色单元格数" && (double)last.Value2 == 200 &&
            (double)sheet.Range["F3"].Value2 == 600 && (double)sheet.Range["E3"].Value2 == 3,
            "统计项目和表头顺序、样本取色");
        first.Interior.Color = 255;
        DataTools.Statistics(a, sheet.Range["H3"], 65535, null, true, true, sum, false);
        Check((double)sheet.Range["H3"].Value2 == 500 && (double)sheet.Range["F3"].Value2 == 600 &&
            !(bool)sheet.Range["H3"].HasFormula, "改色后重新写入固定值，保留原统计值");
        var empty = sheet.Range["J3"];
        var fontSample = sheet.Range["N3"];
        empty.Interior.Color = 65535;
        fontSample.Font.Color = 255;
        Refuses(() => DataTools.Statistics(a, sheet.Range["H2"], null, null, true, true, counts, true,
            empty, fontSample), "重叠");
        Refuses(() => DataTools.Statistics(a, sheet.Range["L2"], null, null, true, true, counts, true,
            empty, fontSample), "重叠");
        Refuses(() => DataTools.Statistics(a, first, 65535, 255, true, true, sum, false), "重叠");
        Check(empty.Value2 == null && fontSample.Value2 == null &&
            sheet.Range["L2"].Value2 == null && (double)first.Value2 == 100, "保护源区域及两个空白样本格");
        if (colorOnly) return;
        Refuses(() => DataTools.Amounts(a, first, true), "重叠");
        sheet.Range["L4:M4"].Merge();
        Refuses(() => DataTools.Amounts(a, sheet.Range["L2"], true), "合并");
        sheet.Range["P4"].Value2 = "原值";
        Refuses(() => DataTools.Ids(a, sheet.Range["O2"], new[] { true, true, false, false }, false, DateTime.Today), "已有内容");
        Check(sheet.Range["O2"].Value2 == null && (string)sheet.Range["P4"].Value2 == "原值", "身份证输出末格冲突时整批未写入");
        Refuses(() => DataTools.Amounts(a, sheet.Range["XFD1048576"], true), "边界");
        Check((double)first.Value2 == 100 && empty.Value2 == null, "原区域和空白样本未改变");
    }

    internal static void Run(string folder, bool colorOnly = false) {
        if (!colorOnly) {
            VerifyResidentId.Run();
            Check(true, "身份证算法、校验码、生日、春节、闰日和旧号");
            VerifyBankAmount.Run();
        }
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
            CheckDialogs(first, folder, colorOnly);
            if (!colorOnly) {
                VerifyResidentId.RunExcel(first);
                Check(true, "身份证实机提取、日期系统、单项和多项");
                VerifyBankAmount.RunExcel((Excel.Worksheet)book.Worksheets.Add());
                Check(true, "金额实机双向转换和源公式保护");
            }
            VerifyColorStats.Run(app, (Excel.Worksheet)book.Worksheets.Add());
            CheckWrite((Excel.Worksheet)book.Worksheets.Add(), colorOnly);
            if (!colorOnly) CheckFilteredOutput((Excel.Worksheet)book.Worksheets.Add());
            CheckDialogActions((Excel.Worksheet)book.Worksheets.Add(), folder);
            Check(app.EnableEvents, "事件状态恢复");
        } finally {
            try { if (book != null) book.Close(false); }
            finally { app.Quit(); }
        }
    }
}
