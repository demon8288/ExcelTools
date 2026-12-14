using System;
using System.Drawing;
using System.Windows.Forms;

namespace Chage {
    internal enum PasteChoice { Ask, Visible, Continuous }

    internal sealed class VisiblePasteDialog : Form {
        readonly RadioButton visible;
        readonly CheckBox remember;
        internal PasteChoice Choice { get { return visible.Checked ? PasteChoice.Visible : PasteChoice.Continuous; } }
        internal bool Remember { get { return remember.Checked; } }

        internal VisiblePasteDialog() {
            SuspendLayout();
            Text = "可见粘贴";
            Font = new Font("Microsoft YaHei UI", 9f);
            BackColor = Color.FromArgb(39, 39, 39);
            ForeColor = Color.White;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(474, 190);
            var title = new Label { Text = "目标区域有筛选隐藏单元格，请选择粘贴方式",
                Font = new Font(Font.FontFamily, 11f, FontStyle.Bold), AutoSize = true, Left = 16, Top = 22 };
            visible = new RadioButton { Text = "粘贴到可见区域，跳过隐藏单元格（推荐）",
                Left = 19, Top = 68, AutoSize = true, Checked = true, TabIndex = 0 };
            var continuous = new RadioButton { Text = "粘贴到连续区域，含隐藏单元格",
                Left = 19, Top = 101, AutoSize = true, TabIndex = 1 };
            remember = new CheckBox { Text = "记住本次选择，不再询问", Left = 19, Top = 148, AutoSize = true, TabIndex = 2 };
            var ok = MakeButton("确定", 302, 142, Color.FromArgb(34, 112, 240), DialogResult.OK, 3);
            var cancel = MakeButton("取消", 386, 142, Color.FromArgb(66, 66, 66), DialogResult.Cancel, 4);
            var close = MakeButton("×", 431, 13, BackColor, DialogResult.Cancel, 5);
            close.Width = 32;
            close.Font = new Font("Segoe UI", 13f);
            close.AccessibleName = "关闭";
            Controls.AddRange(new Control[] {title, visible, continuous, remember, ok, cancel, close});
            AcceptButton = ok;
            CancelButton = cancel;
            ResumeLayout(true);
        }

        static Button MakeButton(string text, int x, int y, Color color, DialogResult result, int tabIndex) {
            var button = new Button { Text = text, Left = x, Top = y, Width = 72, Height = 32,
                UseVisualStyleBackColor = false, BackColor = color, FlatStyle = FlatStyle.Flat,
                DialogResult = result, TabIndex = tabIndex };
            button.FlatAppearance.BorderSize = 0;
            return button;
        }
    }
}
