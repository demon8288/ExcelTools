using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    internal sealed class DataToolsDialog : Form {
        enum Pick { Source, Output, FillSample, FontSample }
        sealed class ColorRow {
            internal readonly CheckBox Option = new CheckBox();
            internal readonly ComboBox Palette = new ComboBox();
            readonly ToolTip detail = new ToolTip();
            Excel.Range sample;
            internal string SampleAddress { get; private set; }

            internal ColorRow() {
                Palette.Disposed += delegate { detail.Dispose(); };
            }
            internal int? Color {
                get { return Option.Checked ? Palette.SelectedItem as int? : null; }
            }
            internal Excel.Range ActiveSample {
                get { return Option.Checked ? sample : null; }
            }
            internal void SetColors(int[] colors = null, Excel.Range picked = null) {
                sample = picked;
                SampleAddress = picked == null ? null : picked.Address[false, false];
                detail.SetToolTip(Palette, picked == null ? null : "取色样本 " + Address(picked));
                Palette.BeginUpdate();
                try {
                    Palette.Items.Clear();
                    if (colors == null) Palette.Items.Add("请选择颜色");
                    else foreach (int color in colors) Palette.Items.Add(color);
                    // 多个候选颜色时，等待用户明确选择，避免自动按第一个色块统计。
                    Palette.SelectedIndex = Palette.Items.Count == 1 ? 0 : -1;
                } finally { Palette.EndUpdate(); }
            }
        }
        readonly string kind;
        readonly Color accent = Color.FromArgb(12, 117, 84);
        readonly TextBox input = new TextBox(), output = new TextBox();
        readonly CheckBox legacy = new CheckBox(), displayed = new CheckBox(), visibleOnly = new CheckBox(),
                          headers = new CheckBox();
        readonly RadioButton toUpper = new RadioButton();
        readonly DateTimePicker cutoff = new DateTimePicker();
        ColorRow fill, font;
        readonly Label hint = new Label();
        readonly Button submit = new Button();
        CheckBox[] checks;
        Pick pending;
        Excel.Range source, start;
        int y;
        bool headerEdited;
        readonly string sourceName, title;
        const string Settings = @"Software\Chage\ExcelToolbox";
        const string StatsKey = "ColorStatisticsItems";
        static int lastItems = -1;

        // Persist the seven flags only. Do not store selections, cell values or paths.
        static int LoadItems() {
            if (lastItems > 0) return lastItems;
            try {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(Settings)) {
                    object stored = key == null ? null : key.GetValue(StatsKey);
                    if (stored is int) {
                        int flags = (int)stored;
                        if (flags > 0 && flags < (1 << ColorStats.Labels.Length)) return flags;
                    }
                }
            } catch (System.Security.SecurityException) {
            } catch (UnauthorizedAccessException) {
            } catch (System.IO.IOException) { }
            return 1 << 3; // 求和
        }

        static void SaveItems() {
            try {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Settings))
                    key.SetValue(StatsKey, lastItems, RegistryValueKind.DWord);
            } catch (System.Security.SecurityException) {
            } catch (UnauthorizedAccessException) {
            } catch (System.IO.IOException) { }
        }

        internal DataToolsDialog(string id, Excel.Range selection) {
            kind = id;
            title = id == "residentId" ? "身份证提取" : id == "bankAmount" ? "金额互转" : "颜色统计";
            sourceName = id == "residentId" ? "身份证区域" : id == "bankAmount" ? "金额区域" : "统计区域";
            SuspendLayout();
            Text = title + " · 查哥工具箱";
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Microsoft YaHei UI", 10F);
            ForeColor = Color.FromArgb(33, 54, 49);
            BackColor = Color.White;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = MinimizeBox = MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            var mark = Place(new PictureBox(), "", 21, 18, 32, 32);
            using (var s = typeof(DataToolsDialog).Assembly.GetManifestResourceStream(id + "-32.png"))
            using (var original = new Bitmap(s)) mark.Image = new Bitmap(original);
            mark.SizeMode = PictureBoxSizeMode.Zoom;
            mark.Disposed += delegate { mark.Image.Dispose(); };
            var heading = Caption(title, 64, 15, 202, 36);
            heading.Font = new Font(Font.FontFamily, 14F, FontStyle.Bold);
            heading.ForeColor = accent;
            var subtitle = Caption(id == "residentId" ? "单列号码 · 不含表头" :
                id == "bankAmount" ? "按来源区域逐格转换" : "双选时，两个条件须同时满足",
                262, 17, 248, 32);
            subtitle.TextAlign = ContentAlignment.MiddleRight;
            subtitle.ForeColor = Color.DimGray;
            y = 67;
            RangeRow(input, sourceName, Pick.Source);
            if (selection != null) { source = selection; input.Text = Address(selection); }
            if (id == "residentId") IdentityOptions();
            else if (id == "bankAmount") AmountOptions();
            else ColorOptions();
            Divider();
            RangeRow(output, "输出起点", Pick.Output);
            Place(hint, "", 22, y - 3, 493, 36);
            hint.Font = new Font(Font.FontFamily, 9F);
            hint.ForeColor = Color.FromArgb(79, 99, 93);
            y += 43;
            var cancel = Place(new Button(), "取消", 292, y, 99, 35);
            cancel.DialogResult = DialogResult.Cancel;
            CancelButton = cancel;
            Place(submit, "确定", 403, y, 109, 35);
            submit.FlatStyle = FlatStyle.Flat;
            submit.FlatAppearance.BorderSize = 0;
            submit.BackColor = accent;
            submit.ForeColor = Color.White;
            submit.DialogResult = DialogResult.OK;
            AcceptButton = submit;
            ClientSize = new Size(534, y + 53);
            Explain();
            ResumeLayout(true);
        }

        T Place<T>(T c, string text, int x, int top, int w, int h) where T : Control {
            c.Text = text;
            c.SetBounds(x, top, w, h);
            Controls.Add(c);
            return c;
        }

        Label Caption(string text, int x, int top, int width, int height) {
            return Place(new Label { TextAlign = ContentAlignment.MiddleLeft }, text, x, top, width, height);
        }

        void Divider() {
            y += 3;
            Place(new Panel { BackColor = Color.FromArgb(218, 230, 224) }, "", 22, y, 490, 1);
            y += 16;
        }

        Button Picker(string text, Pick which, int x, int top, int width) {
            var button = Place(new Button(), text, x, top, width, 32);
            button.Click += delegate {
                // Return control to Excel before opening its native range picker.
                pending = which;
                DialogResult = DialogResult.Retry;
            };
            return button;
        }

        void RangeRow(TextBox box, string label, Pick which) {
            Caption(label, 22, y, 95, 32);
            box.ReadOnly = true;
            box.TabStop = false;
            box.BackColor = Color.FromArgb(248, 250, 249);
            box.AccessibleName = label;
            Place(box, "", 118, y + 4, 298, 28);
            Picker("选择…", which, 427, y, 85);
            y += 45;
        }

        void IdentityOptions() {
            Caption("提取项目", 22, y, 95, 30);
            checks = ResidentId.Labels.Select((name, i) =>
                Place(new CheckBox { Checked = true }, name, 118 + 101 * i, y, 99, 30)).ToArray();
            y += 39;
            Caption("年龄截止日", 22, y, 95, 30);
            cutoff.Format = DateTimePickerFormat.Custom;
            cutoff.CustomFormat = "yyyy-MM-dd";
            cutoff.Value = DateTime.Today;
            cutoff.AccessibleName = "年龄截止日";
            cutoff.SetBounds(118, y + 2, 155, 30);
            Controls.Add(cutoff);
            Caption("按周岁计算，属相以春节为界", 288, y, 230, 30);
            y += 39;
            Place(legacy, "兼容 15 位旧身份证号码", 118, y, 353, 29);
            y += 42;
            foreach (var field in checks)
                field.CheckedChanged += delegate { cutoff.Enabled = checks[2].Checked; Explain(); };
        }

        void AmountOptions() {
            Caption("转换方向", 22, y, 95, 30);
            Place(toUpper, "数字转大写", 118, y, 170, 30);
            Place(new RadioButton(), "大写转数值", 300, y, 170, 30);
            toUpper.Checked = true;
            y += 39;
            var example = Caption("", 118, y, 394, 48);
            example.ForeColor = accent;
            EventHandler update = delegate {
                example.Text = toUpper.Checked ?
                    "325.036  →  叁佰贰拾伍元零肆分\n逐笔四舍五入到分，输出不加“人民币”。" :
                    "贰佰圆正  →  200.00\n兼容“人民币”前缀、元或圆、整或正。";
            };
            toUpper.CheckedChanged += update;
            update(null, EventArgs.Empty);
            y += 59;
        }

        void ColorOptions() {
            Place(displayed, "包含条件格式产生的颜色", 22, y, 246, 28);
            Place(visibleOnly, "仅统计可见单元格", 295, y, 215, 28);
            displayed.Checked = visibleOnly.Checked = true;
            y += 36;
            Divider();
            fill = AddColorRow(false);
            font = AddColorRow(true);
            displayed.CheckedChanged += delegate { ClearColors(); };
            visibleOnly.CheckedChanged += delegate { ClearColors(); };
            Divider();
            int selected = LoadItems();
            checks = ColorStats.Labels.Select((name, i) =>
                Place(new CheckBox { Checked = (selected & (1 << i)) != 0 }, name,
                    22 + (i % 4) * 128, y + (i / 4) * 35, 127, 29)).ToArray();
            y += 35;
            Place(headers, "写入表头", 406, y, 112, 29);
            headers.ForeColor = accent;
            headers.Checked = checks.Count(c => c.Checked) > 1;
            headers.Click += delegate { headerEdited = true; };
            headers.CheckedChanged += delegate { Explain(); };
            foreach (var metric in checks)
                metric.CheckedChanged += delegate {
                    if (!headerEdited) headers.Checked = checks.Count(c => c.Checked) > 1;
                    Explain();
                };
            y += 41;
        }

        ColorRow AddColorRow(bool isFont) {
            var row = new ColorRow();
            var name = isFont ? "字体颜色" : "填充颜色";
            Place(row.Option, name, 22, y, 94, 32);
            row.Option.Checked = !isFont;
            var pick = Picker("样本取色…", isFont ? Pick.FontSample : Pick.FillSample, 118, y, 96);
            var scan = Place(new Button(), "识别选区颜色", 220, y, 114, 32);
            var palette = row.Palette;
            pick.AccessibleName = name + "样本取色";
            scan.AccessibleName = name + "识别选区颜色";
            palette.DropDownStyle = ComboBoxStyle.DropDownList;
            palette.AccessibleName = name + "目标色";
            palette.DrawMode = DrawMode.OwnerDrawFixed;
            palette.ItemHeight = 24;
            palette.DrawItem += (s, e) => DrawColor(row, e);
            Place(palette, "", 341, y + 1, 171, 30);
            row.SetColors();
            scan.Click += delegate { ScanColors(row, isFont); };
            pick.Enabled = scan.Enabled = palette.Enabled = row.Option.Checked;
            row.Option.CheckedChanged += delegate {
                pick.Enabled = scan.Enabled = palette.Enabled = row.Option.Checked;
                Explain();
            };
            palette.SelectedIndexChanged += delegate { Explain(); };
            y += 41;
            return row;
        }

        void ScanColors(ColorRow row, bool isFont) {
            try {
                if (source == null) throw new InvalidOperationException("请选择统计区域。");
                if (!ConfirmLarge(this)) return;
                UseWaitCursor = true;
                int[] colors = ColorStats.Colors(source, isFont, displayed.Checked, visibleOnly.Checked);
                if (colors.Length == 0) throw new InvalidOperationException("没有可用的单一颜色，请核对选区和筛选条件。");
                row.SetColors(colors);
                Explain();
                row.Palette.DroppedDown = true;
            } catch (Exception e) { Warn(this, e.Message); }
            finally { UseWaitCursor = false; }
        }

        void ClearColors() {
            fill.SetColors();
            font.SetColors();
            Explain();
        }

        static void DrawColor(ColorRow row, DrawItemEventArgs e) {
            var palette = row.Palette;
            e.DrawBackground();
            if (e.Index >= palette.Items.Count) return;
            var item = e.Index < 0 ? "请选择颜色" : palette.Items[e.Index];
            var rect = e.Bounds;
            string label = item.ToString();
            if (item is int) {
                int rgb = (int)item;
                Color color = rgb == ColorStats.NoFill ? Color.White : ColorTranslator.FromOle(rgb);
                var tile = new Rectangle(rect.X + 5, rect.Y + 4, rect.Height, rect.Height - 8);
                using (var brush = new SolidBrush(rgb == ColorStats.NoFill ? Color.White : color))
                    e.Graphics.FillRectangle(brush, tile);
                e.Graphics.DrawRectangle(Pens.Gray, tile);
                if (rgb == ColorStats.NoFill)
                    e.Graphics.DrawLine(Pens.IndianRed, tile.Left, tile.Bottom, tile.Right, tile.Top);
                rect.X += tile.Width + 10;
                rect.Width -= tile.Width + 10;
                label = rgb == ColorStats.NoFill ? "无填充" : "#" + (color.ToArgb() & 0xffffff).ToString("X6");
                if (row.SampleAddress != null) label = row.SampleAddress + "   " + label;
            }
            TextRenderer.DrawText(e.Graphics, label, e.Font, rect, e.ForeColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            e.DrawFocusRectangle();
        }

        static string Address(Excel.Range cells) {
            return "[" + ((Excel.Workbook)cells.Worksheet.Parent).Name + "]" +
                cells.Worksheet.Name + "!" + cells.Address[false, false];
        }

        string MissingCondition() {
            if (!fill.Option.Checked && !font.Option.Checked) return "请至少勾选填充颜色或字体颜色中的一项。";
            if (fill.Option.Checked && !fill.Color.HasValue) return "请为填充颜色选择样本或识别选区颜色。";
            if (font.Option.Checked && !font.Color.HasValue) return "请为字体颜色选择样本或识别选区颜色。";
            if (!checks.Any(c => c.Checked)) return "请至少勾选一个统计项目。";
            return null;
        }

        void Explain() {
            int count = checks == null ? 0 : checks.Count(box => box.Checked);
            string shape = kind == "residentId" ? "向右写入 " + count + " 列，空行保留原位。" :
                kind == "bankAmount" ? "输出区域的行数、列数与来源一致。" :
                "写入 " + (headers.Checked ? "2" : "1") + " 行 " + count + " 列固定值。改色后请重新统计。";
            hint.Text = shape + "\n请选择空白位置，已有内容不会被覆盖。";
            submit.Enabled = checks == null || count > 0;
            if (kind == "colorStats") {
                string message = MissingCondition();
                submit.Enabled = message == null;
                submit.BackColor = submit.Enabled ? accent : Color.FromArgb(219, 227, 224);
                if (message != null) hint.Text = message + "\n更换统计区域或修改范围选项后，请重新取色。";
            }
        }

        void Warn(IWin32Window parent, string message) {
            MessageBox.Show(parent, message, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        bool ConfirmLarge(IWin32Window owner) {
            double cells = Convert.ToDouble(source.CountLarge);
            if (cells <= (kind == "colorStats" ? 50000 : 500000)) return true;
            return MessageBox.Show(owner, "所选区域包含 " + cells.ToString("N0") +
                " 个单元格，处理可能需要较长时间。建议仅框选需要的数据区域。\n\n继续处理吗？",
                title, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
        }

        void SelectRange(Excel.Application app) {
            string prompt = pending == Pick.Output ? "请选择空白区域的起始单元格。" :
                pending == Pick.FillSample ? "请选择一个单元格作为填充颜色样本。" :
                pending == Pick.FontSample ? "请选择一个单元格作为字体颜色样本。" :
                kind == "residentId" ? "请选择一列身份证号码，不含表头。" : "请选择" + sourceName + "。";
            ApplySelection(app.InputBox(prompt, title + " · 选择区域", Type: 8) as Excel.Range);
        }

        internal void ApplySelection(Excel.Range picked) {
            if (picked == null) return;
            if (pending == Pick.Source) {
                if (kind != "colorStats") DataTools.RequireSource(picked, kind == "residentId");
                source = picked;
                input.Text = Address(source);
                if (kind == "colorStats") ClearColors();
            } else if (pending == Pick.Output) {
                DataTools.RequireCell(picked, "输出起点");
                start = picked;
                output.Text = Address(start);
            } else {
                bool isFont = pending == Pick.FontSample;
                ColorRow row = isFont ? font : fill;
                int color = ColorStats.Sample(picked, isFont, displayed.Checked);
                row.SetColors(new[] { color }, picked);
            }
        }

        internal int Execute() {
            if (kind == "residentId")
                DataTools.Ids(source, start, checks.Select(c => c.Checked).ToArray(), legacy.Checked, cutoff.Value);
            else if (kind == "bankAmount")
                DataTools.Amounts(source, start, toUpper.Checked);
            else {
                string message = MissingCondition();
                if (message != null) throw new InvalidOperationException(message);
                var selected = checks.Select(c => c.Checked).ToArray();
                int skipped = DataTools.Statistics(source, start, fill.Color, font.Color, displayed.Checked,
                    visibleOnly.Checked, selected, headers.Checked, fill.ActiveSample, font.ActiveSample);
                lastItems = 0;
                for (int i = 0; i < selected.Length; i++) if (selected[i]) lastItems |= 1 << i;
                return skipped;
            }
            return 0;
        }

        internal static void Run(Excel.Application app, IWin32Window owner, string id) {
            using (var dialog = new DataToolsDialog(id, app.Selection as Excel.Range)) {
                while (true) {
                    var reply = dialog.ShowDialog(owner);
                    if (reply != DialogResult.OK && reply != DialogResult.Retry) return;
                    try {
                        if (reply == DialogResult.Retry) {
                            dialog.SelectRange(app);
                            continue;
                        }
                        if (dialog.source == null) throw new InvalidOperationException("请先选择" + dialog.sourceName + "。");
                        if (dialog.start == null) throw new InvalidOperationException("请点击“输出起点”旁的“选择…”按钮，指定一个空白单元格。");
                        if (!dialog.ConfirmLarge(owner)) continue;
                        int skipped;
                        var cursor = Cursor.Current;
                        try {
                            Cursor.Current = Cursors.WaitCursor;
                            skipped = dialog.Execute();
                        } finally { Cursor.Current = cursor; }
                        if (id == "colorStats") SaveItems();
                        if (skipped > 0)
                            dialog.Warn(owner, "统计完成。已跳过 " + skipped + " 个无法确定单一颜色的单元格。");
                        return;
                    } catch (Exception e) { dialog.Warn(owner, e.Message); }
                }
            }
        }
    }
}
