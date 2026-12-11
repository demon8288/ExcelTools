using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    [ComVisible(true), Guid("41534238-F8DD-4AB9-A923-E490659DB198"), ProgId(AiPaneHost.ProgId),
        ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class AiPaneHost : UserControl {
        internal const string ProgId = "Chage.ExcelAiPane";

        internal AiPaneControl Attach(Excel.Window window) {
            var content = new AiPaneControl { Dock = DockStyle.Fill };
            Controls.Add(content);
            content.Attach(window, new AiSettings(), AiChatClient.Shared);
            return content;
        }
    }

    internal sealed class AiPaneControl : UserControl {
        internal static readonly Color Green = Color.FromArgb(22, 117, 83);
        static readonly Color Ink = Color.FromArgb(31, 47, 40);
        readonly ComboBox provider = new ComboBox { Name = "provider", AccessibleName = "AI 平台",
            DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        readonly ComboBox model = new ComboBox { Name = "model", AccessibleName = "DeepSeek 模型",
            DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        readonly TextBox customModel = new TextBox { Name = "customModel", AccessibleName = "硅基流动模型 ID",
            Dock = DockStyle.Fill, Text = AiPlatform.SiliconFlow.DefaultModel };
        readonly Label modelLabel = HeaderLabel("模型");
        readonly LinkLabel catalog = new LinkLabel { Text = "模型广场", AutoSize = true, Anchor = AnchorStyles.Left };
        readonly Button configure = ButtonFor("settings", "设置");
        readonly TextBox question = new TextBox { Name = "question", AccessibleName = "输入问题", Multiline = true,
            AcceptsReturn = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, MaxLength = 120000 };
        readonly CheckBox selection = new CheckBox { Name = "selection", Text = "根据所选区域进行处理", AutoSize = true };
        readonly CheckBox formulas = new CheckBox { Name = "formulas", Text = "附带公式", AutoSize = true, Enabled = false };
        readonly Label address = new Label { Name = "address", AutoEllipsis = true, Dock = DockStyle.Fill,
            Visible = false, ForeColor = Green, TextAlign = ContentAlignment.MiddleLeft };
        readonly Label status = new Label { Name = "status", AutoSize = true, ForeColor = Color.FromArgb(148, 63, 22) };
        readonly FlowLayoutPanel transcript = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoScroll = true,
            FlowDirection = FlowDirection.TopDown, WrapContents = false, BackColor = Color.White };
        readonly Button send = ButtonFor("send", "发送");
        readonly Dictionary<AiPlatform, List<AiMessage>> histories = new Dictionary<AiPlatform, List<AiMessage>> {
            { AiPlatform.DeepSeek, new List<AiMessage>() }, { AiPlatform.SiliconFlow, new List<AiMessage>() } };
        Excel.Window window;
        AiSettings settings;
        AiChatClient client;
        CancellationTokenSource active;
        bool closing, modelEdited;

        static Label HeaderLabel(string text) {
            return new Label { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 4, 0) };
        }

        static TableLayoutPanel CreateTable(int columns) {
            return new TableLayoutPanel { AutoSize = true, ColumnCount = columns, Dock = DockStyle.Top,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = Padding.Empty, Padding = Padding.Empty };
        }

        static Button ButtonFor(string name, string text) {
            var button = new Button { Name = name, Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                UseVisualStyleBackColor = false, FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Color.Black,
                Padding = new Padding(4, 1, 4, 1), Margin = new Padding(3, 0, 0, 0) };
            button.FlatAppearance.BorderColor = Color.FromArgb(181, 199, 189);
            return button;
        }

        public AiPaneControl() {
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = Color.FromArgb(246, 249, 247);
            ForeColor = Ink;
            question.BackColor = Color.White;
            question.ForeColor = Ink;
            model.BackColor = Color.White;
            model.ForeColor = Ink;
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 7, Padding = new Padding(8) };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var header = CreateTable(4);
            header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            provider.Items.AddRange(new object[] { AiPlatform.DeepSeek, AiPlatform.SiliconFlow });
            provider.SelectedIndex = 0;
            model.Items.AddRange(new object[] { "Flash", "V4 Pro" });
            model.SelectedIndex = 0;
            var fresh = ButtonFor("newChat", "新对话");
            header.Controls.Add(HeaderLabel("平台"), 0, 0);
            header.Controls.Add(provider, 1, 0);
            header.Controls.Add(fresh, 2, 0);
            header.Controls.Add(configure, 3, 0);
            header.Controls.Add(modelLabel, 0, 1);
            var modelSlot = new Panel { Dock = DockStyle.Top, Height = Math.Max(model.PreferredHeight, customModel.PreferredHeight),
                Margin = new Padding(3, 3, 0, 0) };
            modelSlot.Controls.AddRange(new Control[] { model, customModel });
            header.Controls.Add(modelSlot, 1, 1);
            header.SetColumnSpan(modelSlot, 2);
            header.Controls.Add(catalog, 3, 1);
            root.Controls.Add(header, 0, 0);
            transcript.ClientSizeChanged += delegate {
                if (closing || transcript.Disposing) return;
                foreach (TurnView turn in transcript.Controls) turn.Fit(TranscriptWidth);
            };
            transcript.Margin = new Padding(0, 8, 0, 5);
            root.Controls.Add(transcript, 0, 1);
            root.Controls.Add(status, 0, 2);
            root.Controls.Add(question, 0, 3);
            var flags = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, Margin = Padding.Empty };
            flags.Controls.Add(selection);
            flags.Controls.Add(formulas);
            root.Controls.Add(flags, 0, 4);
            address.Height = Font.Height + 5;
            root.Controls.Add(address, 0, 5);
            send.BackColor = Green;
            send.FlatAppearance.BorderColor = Green;
            send.ForeColor = Color.White;
            send.UseVisualStyleBackColor = false;
            send.Anchor = AnchorStyles.Right;
            send.MinimumSize = new Size(68, 28);
            root.Controls.Add(send, 0, 6);
            Controls.Add(root);
            SizeChanged += delegate {
                if (!closing) status.MaximumSize = new Size(Math.Max(140, ClientSize.Width - 25), 0);
            };
            SetStatus("");
            fresh.Click += delegate { ResetChat(); };
            configure.Click += delegate { Configure(); };
            catalog.LinkClicked += delegate { AiKeyDialog.OpenPage(this, AiPlatform.ModelsPage); };
            provider.SelectedIndexChanged += delegate {
                ShowPlatform();
                if (settings == null) return;
                try { settings.SavePlatform(Platform); }
                catch (Exception) { SetStatus("未能保存平台选择，本次选择仍可使用。"); }
            };
            model.SelectedIndexChanged += delegate {
                if (settings == null || Platform != AiPlatform.DeepSeek) return;
                try { settings.SaveModel(AiPlatform.DeepSeek, Model); }
                catch (Exception) { SetStatus("未能保存默认模型，本次选择仍可使用。"); }
            };
            customModel.TextChanged += delegate { if (settings != null) modelEdited = true; };
            customModel.Validated += delegate {
                try { RememberCustomModel(); }
                catch (InvalidOperationException ex) { SetStatus(ex.Message); }
                catch (Exception) { SetStatus("未能保存硅基流动模型 ID，请重新输入后重试。"); }
            };
            selection.CheckedChanged += delegate {
                formulas.Enabled = selection.Checked;
                if (!selection.Checked) formulas.Checked = false;
                address.Visible = selection.Checked;
                RefreshAddress();
            };
            question.KeyDown += async delegate(object sender, KeyEventArgs e) {
                if (e.KeyData != (Keys.Control | Keys.Enter)) return;
                e.SuppressKeyPress = true;
                await Submit();
            };
            send.Click += async delegate { await Submit(); };
            ShowPlatform();
        }

        AiPlatform Platform { get { return (AiPlatform)provider.SelectedItem; } }
        string Model { get { return Platform == AiPlatform.SiliconFlow ? customModel.Text :
            (model.SelectedIndex == 1 ? AiPlatform.Pro : AiPlatform.Flash); } }
        int TranscriptWidth { get { return Math.Max(100, transcript.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 2); } }

        void RememberCustomModel() {
            if (!modelEdited || settings == null) return;
            settings.SaveModel(AiPlatform.SiliconFlow, customModel.Text);
            modelEdited = false;
        }

        void ShowPlatform() {
            bool custom = Platform == AiPlatform.SiliconFlow;
            model.Visible = !custom;
            customModel.Visible = catalog.Visible = custom;
            modelLabel.Text = custom ? "模型 ID" : "模型";
            TurnView last = null;
            foreach (TurnView turn in transcript.Controls) {
                turn.Visible = turn.Platform == Platform;
                if (turn.Platform == Platform) last = turn;
            }
            if (last != null) transcript.ScrollControlIntoView(last);
            SetStatus("");
        }

        internal void Attach(Excel.Window owner, AiSettings preferences, AiChatClient service) {
            window = owner;
            client = service;
            try {
                model.SelectedIndex = preferences.ReadModel(AiPlatform.DeepSeek) == AiPlatform.Pro ? 1 : 0;
                customModel.Text = preferences.ReadModel(AiPlatform.SiliconFlow);
                provider.SelectedItem = preferences.ReadPlatform();
            } catch (Exception) { SetStatus("无法读取上次的平台或模型选择，请核对侧栏设置。"); }
            settings = preferences;
        }

        Excel.Range SelectedRange() {
            var range = window == null ? null : window.Selection as Excel.Range;
            if (range == null) throw new InvalidOperationException("请先在工作表中选中要发送的单元格。");
            return range;
        }

        internal void RefreshAddress() {
            if (!selection.Checked || IsDisposed) return;
            try { address.Text = "将发送　" + AiSelection.Describe(SelectedRange()); }
            catch (Exception) { address.Text = "请选择工作表中的单元格"; }
        }

        void Configure() {
            if (settings == null) return;
            using (var dialog = new AiKeyDialog(settings, Platform)) {
                if (dialog.ShowDialog(this) == DialogResult.OK) SetStatus("");
            }
        }

        void SetStatus(string text) {
            status.MaximumSize = new Size(Math.Max(140, ClientSize.Width - 25), 0);
            status.ForeColor = text.Length == 0 ? Color.FromArgb(79, 97, 88) : Color.FromArgb(138, 69, 30);
            status.Text = text.Length == 0 ? "输入问题，按 Ctrl + Enter 发送" : text;
        }

        void SetBusy(bool busy) {
            send.Enabled = !busy;
            question.ReadOnly = busy;
            send.Text = busy ? "回答中…" : "发送";
            provider.Enabled = model.Enabled = customModel.Enabled = configure.Enabled = !busy;
        }

        void ResetChat() {
            var previous = active;
            active = null;
            if (previous != null) previous.Cancel();
            histories[Platform].Clear();
            ClearTurns();
            question.Clear();
            SetStatus("");
            SetBusy(false);
        }

        void ClearTurns() {
            for (int i = transcript.Controls.Count - 1; i >= 0; i--) {
                var turn = (TurnView)transcript.Controls[i];
                if (turn.Platform != Platform) continue;
                transcript.Controls.Remove(turn);
                turn.Dispose();
            }
        }

        // Excel can replace the ambient synchronization context between two sends.
        // Keep every continuation that touches WinForms or Excel on this pane's STA.
        readonly PaneContext paneContext = new PaneContext();
        sealed class PaneContext : SynchronizationContext {
            readonly WindowsFormsSynchronizationContext dispatcher = new WindowsFormsSynchronizationContext();

            public override void Post(SendOrPostCallback callback, object state) {
                dispatcher.Post(delegate { Invoke(callback, state); }, null);
            }

            internal void Invoke(SendOrPostCallback callback, object state) {
                var previous = Current;
                try { SetSynchronizationContext(this); callback(state); }
                finally { SetSynchronizationContext(previous); }
            }
        }

        Task Submit() {
            Task task = null;
            paneContext.Invoke(delegate { task = SubmitOnPane(); }, null);
            return task;
        }

        async Task SubmitOnPane() {
            if (active != null || settings == null) return;
            string prompt = question.Text.Trim();
            if (prompt.Length == 0) { SetStatus("请输入问题。"); return; }
            var platform = Platform;
            string key, modelId;
            try {
                modelId = platform.ModelId(Model);
                if (platform == AiPlatform.SiliconFlow) RememberCustomModel();
            }
            catch (InvalidOperationException ex) { SetStatus(ex.Message); return; }
            catch (Exception) { SetStatus("无法保存硅基流动模型 ID，请检查本机账户权限后重试。"); return; }
            try { key = settings.ReadKey(platform); }
            catch (Exception) { SetStatus("无法读取已保存的密钥，请在「设置」中重新保存。"); return; }
            if (key.Length == 0) { SetStatus("请先在「设置」中保存" + platform.Name + " API 密钥。"); return; }
            var request = new CancellationTokenSource();
            active = request;
            SetStatus("");
            TurnView turn = null;
            var pending = new StringBuilder();
            using (var flush = new System.Windows.Forms.Timer { Interval = 70 }) {
                Action showPending = delegate {
                    if (active != request || turn == null || turn.IsDisposed) return;
                    string next;
                    lock (pending) { next = pending.ToString(); pending.Clear(); }
                    if (next.Length > 0) turn.Append(next);
                };
                try {
                    string content = prompt, reference = "";
                    var originalSheet = window == null ? null : window.ActiveSheet as Excel.Worksheet;
                    var range = selection.Checked ? SelectedRange() : null;
                    bool includeFormulas = formulas.Checked;
                    SetBusy(true);
                    SetStatus("正在理解指令…");
                    string selectedAddress = range == null ? null : range.get_Address(false, false, Excel.XlReferenceStyle.xlA1, false);
                    var command = await AiWriteRequest.Resolve(prompt, AiSelection.SingleColumn(range), selectedAddress, originalSheet == null ? null : originalSheet.Name,
                        client, platform, key, modelId, request.Token);
                    if (active != request || IsDisposed) return;
                    var fill = command != null && command.Grid == null ? new AiSentimentFill(command) : null;
                    AiGridWrite grid = null;
                    if (command != null) {
                        if (!AiSentimentFill.IsCurrentSheet(window, originalSheet))
                            throw new InvalidOperationException("工作表已切换。请回到原工作表重新发送。");
                        if (command.Grid != null) {
                            grid = new AiGridWrite(command.Grid, window, originalSheet, range, includeFormulas);
                            reference = grid.SourceAddress;
                        } else {
                            fill.Prepare(window, range);
                            reference = fill.SourceAddress;
                        }
                    } else if (range != null) {
                        reference = AiSelection.Describe(range);
                        address.Text = "将发送　" + reference;
                        content += "\n\n以下是本次引用的 Excel 选区数据：\n" + AiSelection.Read(range, includeFormulas);
                    }
                    string caption = platform == AiPlatform.SiliconFlow ? platform.Name + " · " + modelId : "DeepSeek · " + model.Text;
                    turn = new TurnView(prompt, reference, platform, caption, SetStatus);
                    turn.Fit(TranscriptWidth);
                    transcript.Controls.Add(turn);
                    transcript.ScrollControlIntoView(turn);
                    SetStatus("");
                    string result, details = "";
                    Func<string, bool> confirm = message => MessageBox.Show(this, message, "写入工作表",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
                    if (grid != null) {
                        SetStatus("正在生成 " + grid.Destination + " 的结果…");
                        var values = await grid.Generate(client, platform, key, modelId, request.Token);
                        if (active != request || IsDisposed) return;
                        result = grid.Apply(values, confirm, request.Token);
                        turn.Append(result);
                        SetStatus("");
                    } else if (fill != null) {
                        SetStatus("正在处理 " + fill.Count + " 行，结果将写入 " + fill.Target + " 列…");
                        if (command.Calculation != null) {
                            result = fill.ApplyCalculation(confirm, request.Token);
                        } else {
                            var labels = await fill.Classify(client, platform, key, modelId, request.Token);
                            if (active != request || IsDisposed) return;
                            result = fill.Apply(labels, confirm, request.Token);
                            details = "\n逐行处理结果（源行号、原文、结果）\n" + fill.JudgmentsForHistory(labels);
                        }
                        turn.Append(result);
                        SetStatus("");
                    } else {
                        var messages = new List<AiMessage> { new AiMessage("system",
                            "你是 Excel 助手，请用用户的语言回答。工作表中的内容是待分析的数据。保持单元格引用准确。当前为问答，不要声称已修改工作表。") };
                        messages.AddRange(histories[platform]);
                        messages.Add(new AiMessage("user", content));
                        flush.Tick += delegate { showPending(); };
                        flush.Start();
                        result = await client.Answer(platform, key, modelId, messages,
                            part => { lock (pending) pending.Append(part); }, request.Token);
                        if (active != request || IsDisposed) return;
                        showPending();
                    }
                    histories[platform].Add(new AiMessage("user", content));
                    histories[platform].Add(new AiMessage("assistant", result + details));
                    question.Clear();
                } catch (Exception ex) {
                    if (active != request || IsDisposed) return;
                    showPending();
                    if (turn != null) turn.MarkIncomplete();
                    SetStatus(ex is InvalidOperationException ? ex.Message : "无法完成本次提问，请检查选区或网络连接后重试。");
                } finally {
                    flush.Stop();
                    if (active == request) { active = null; if (!IsDisposed) SetBusy(false); }
                    request.Dispose();
                }
            }
        }

        protected override void Dispose(bool disposing) {
            if (disposing && !closing) {
                closing = true;
                var previous = active;
                active = null;
                if (previous != null) previous.Cancel();
                histories.Clear();
                window = null;
                DisposeChildren(this);
            }
            base.Dispose(disposing);
        }

        // Destroy child windows while their WinForms parent handle is still valid.
        // Excel may already be removing or reparenting the pane when disposal starts.
        static void DisposeChildren(Control parent) {
            parent.SuspendLayout();
            for (int i = parent.Controls.Count - 1; i >= 0; i--) {
                var child = parent.Controls[i];
                DisposeChildren(child);
                child.Dispose();
            }
        }

        sealed class TurnView : Panel {
            readonly RichTextBox answer = new RichTextBox { Name = "answer", AccessibleName = "AI 回答",
                ReadOnly = true, DetectUrls = false, BorderStyle = BorderStyle.None, BackColor = Color.White, ForeColor = Ink,
                Height = 25, ScrollBars = RichTextBoxScrollBars.Vertical };
            readonly Label asked = new Label { Name = "asked", BackColor = Color.FromArgb(230, 244, 236),
                Padding = new Padding(5), AutoEllipsis = true, ForeColor = Ink };
            readonly Label author = new Label { AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Green };
            readonly Button copy = ButtonFor("copy", "复制");

            internal readonly AiPlatform Platform;

            internal TurnView(string prompt, string reference, AiPlatform platform, string modelName, Action<string> notify) {
                Platform = platform;
                Margin = Padding.Empty;
                asked.Text = "你　" + prompt + (reference.Length == 0 ? "" : "\n选区　" + reference);
                author.Text = modelName;
                copy.Enabled = false;
                Controls.AddRange(new Control[] { asked, author, copy, answer });
                copy.Click += delegate {
                    try { Clipboard.SetText(answer.Text); notify("已复制回答。"); }
                    catch (ExternalException) { notify("剪贴板正忙，请再点一次「复制」。"); }
                };
            }

            internal void Fit(int width) {
                if (IsDisposed || Disposing) return;
                int inner = Math.Max(64, width - 14);
                int labelHeight = TextRenderer.MeasureText(asked.Text, Font, new Size(inner - 10, 0),
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix).Height + 10;
                asked.SetBounds(7, 5, inner, Math.Min(220, labelHeight));
                copy.Location = new Point(Math.Max(7, width - copy.Width - 7), asked.Bottom + 2);
                author.SetBounds(7, copy.Top, Math.Max(1, copy.Left - 12), copy.Height);
                answer.SetBounds(7, copy.Bottom + 4, inner, answer.Height);
                Size = new Size(width, answer.Bottom + 8);
            }

            internal void Append(string text) {
                answer.AppendText(text);
                int lines = answer.GetLineFromCharIndex(Math.Max(0, answer.TextLength - 1)) + 1;
                answer.Height = Math.Min(340, Math.Max(1, lines) * answer.Font.Height + 10);
                Height = answer.Bottom + 8;
                copy.Enabled = true;
            }
            internal void MarkIncomplete() { author.Text += "（未完成）"; }
        }
    }

    internal sealed class AiKeyDialog : Form {
        internal AiKeyDialog(AiSettings settings, AiPlatform platform) {
            Text = platform.Name + "设置";
            Font = new Font("Microsoft YaHei UI", 9F);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(410, 164);
            var label = new Label { Text = platform.Name + " API 密钥", AutoSize = true, Location = new Point(15, 16) };
            var apply = new LinkLabel { Text = "申请密钥", AutoSize = true, Location = new Point(327, 16) };
            var key = new TextBox { Name = "apiKey", AccessibleName = label.Text,
                Location = new Point(15, 45), Width = 380, UseSystemPasswordChar = true };
            var reveal = new CheckBox { Text = "显示密钥", AutoSize = true, Location = new Point(15, 82) };
            var clear = new Button { Text = "清空", Location = new Point(105, 77) };
            var save = new Button { Text = "保存", Location = new Point(232, 121) };
            var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Location = new Point(320, 121) };
            Controls.AddRange(new Control[] { label, apply, key, reveal, clear, save, cancel });
            AcceptButton = save;
            CancelButton = cancel;
            try { key.Text = settings.ReadKey(platform); }
            catch (Exception) { label.Text = "请重新输入" + platform.Name + " API 密钥"; }
            apply.LinkClicked += delegate { OpenPage(this, platform.KeysPage); };
            reveal.CheckedChanged += delegate { key.UseSystemPasswordChar = !reveal.Checked; };
            clear.Click += delegate { key.Clear(); key.Focus(); };
            save.Click += delegate {
                try { settings.SaveKey(platform, key.Text); DialogResult = DialogResult.OK; }
                catch (Exception ex) { MessageBox.Show(this, ex is InvalidOperationException ? ex.Message :
                    "无法在当前 Windows 账户中保存密钥，请检查账户权限后重试。", Text); }
            };
        }

        internal static void OpenPage(IWin32Window parent, string url) {
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
            catch (Exception) { MessageBox.Show(parent, url, "请在浏览器中打开"); }
        }
    }
}
