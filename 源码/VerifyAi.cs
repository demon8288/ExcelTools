using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using System.Xml;
using Microsoft.Win32;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

internal static class VerifyAi {
    static void Check(bool ok, string message) {
        if (!ok) throw new Exception("AI 验收失败：" + message);
        Console.WriteLine("OK " + message);
    }

    sealed class FakeChat : HttpMessageHandler {
        internal readonly List<string[]> Conversations = new List<string[]>();
        internal AiPlatform Platform = AiPlatform.DeepSeek;
        internal string ExpectedKey = "offline-test-key";
        internal string Model;
        internal HttpStatusCode Status = HttpStatusCode.OK;
        internal bool Timeout;
        internal bool BreakStream;
        internal Func<string[], string> Reply;

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token) {
            if (request.RequestUri.AbsoluteUri != Platform.Endpoint || request.Headers.Authorization.Scheme != "Bearer" ||
                request.Headers.Authorization.Parameter != ExpectedKey)
                throw new Exception("模拟请求的目标地址或密钥有误");
            var json = new JavaScriptSerializer();
            var body = (Dictionary<string, object>)json.DeserializeObject(await request.Content.ReadAsStringAsync());
            Model = (string)body["model"];
            if (!Object.Equals(body["stream"], true)) throw new Exception("缺少流式开关");
            Conversations.Add(((object[])body["messages"]).Cast<Dictionary<string, object>>()
                .Select(m => (string)m["content"]).ToArray());
            await Task.Delay(Timeout ? 30000 : 20, token).ConfigureAwait(false);
            if (Reply != null) {
                string reply = Reply(Conversations.Last());
                string packet = json.Serialize(new { choices = new[] { new { delta = new { content = reply }, finish_reason = "stop" } } });
                return new HttpResponseMessage(Status) { Content = new StringContent("data: " + packet + "\n\ndata: [DONE]\n\n", Encoding.UTF8, "text/event-stream") };
            }
            string events = ": keepalive\n\ndata: {\"choices\":[{\"delta\":{\"reasoning_content\":\"内部片段\"}}]}\n\n" +
                "data: {\"choices\":[{\"delta\":{\"content\":\"模拟\"}}]}\n\n" +
                "data: {\"choices\":[{\"delta\":{\"content\":\"回答\"},\"finish_reason\":\"stop\"}]}\n\n";
            if (!BreakStream) events += "data: [DONE]\n\n";
            return new HttpResponseMessage(Status) { Content = new StringContent(events, Encoding.UTF8, "text/event-stream") };
        }
    }

    static T Find<T>(Control pane, string name) where T : Control {
        return (T)pane.Controls.Find(name, true).Last();
    }

    static void PumpUntil(Func<bool> done) {
        var watch = Stopwatch.StartNew();
        while (!done()) {
            if (watch.ElapsedMilliseconds > 8000) throw new Exception("测试窗口等待超时");
            Application.DoEvents();
            Thread.Sleep(10);
        }
    }

    static void Send(AiPaneControl pane, string text) {
        Find<TextBox>(pane, "question").Text = text;
        var button = Find<Button>(pane, "send");
        button.PerformClick();
        PumpUntil(() => button.Enabled);
    }


    internal static void Run() {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        var assembly = typeof(AiPaneHost).Assembly;
        var ribbon = new XmlDocument();
        using (var xml = assembly.GetManifestResourceStream("ribbon.xml")) ribbon.Load(xml);
        Check(ribbon.SelectSingleNode("//*[@id='askAI' and @onAction='Click' and @label='呼叫 AI']/parent::*[@id='chageAI']/following-sibling::*[1][@id='chageAbout']") != null,
            "呼叫 AI 位于关于查哥前的 AI 助手组");
        foreach (int size in new[] { 16, 32 }) {
            using (var asset = assembly.GetManifestResourceStream("askAI-" + size + ".png"))
            using (var icon = System.Drawing.Image.FromStream(asset))
                Check(icon.Width == size && icon.Height == size, size + " 像素的 AI 气泡图标");
        }
        string path = @"Software\Chage\ExcelToolboxAiVerify-" + Guid.NewGuid().ToString("N");
        var settings = new AiSettings(path);
        Excel.Application app = null;
        Excel.Workbook book = null, otherBook = null;
        try {
            settings.SaveKey(AiPlatform.DeepSeek, "offline-test-key");
            using (var reg = Registry.CurrentUser.OpenSubKey(path + @"\DeepSeek")) {
                var encrypted = (byte[])reg.GetValue("ApiKey");
                Check(!Encoding.UTF8.GetString(encrypted).Contains("offline-test-key") && settings.ReadKey(AiPlatform.DeepSeek) == "offline-test-key",
                    "当前 Windows 账户的密钥加密保存并可重新读取");
            }
            app = new Excel.Application { DisplayAlerts = false };
            book = app.Workbooks.Add();
            var window = book.Windows[1];
            var sheet = (Excel.Worksheet)book.Worksheets[1];
            sheet.Name = "培训反馈";
            sheet.Range["A1:E4"].Value2 = new object[,] {
                {"编号", "反馈", "报名", "到课", "完成率"},
                {7, "练习很实用", 10, 8, ""},
                {8, "隐藏反馈标记", 10, 2, ""},
                {9, "希望增加实操", 20, 18, ""}
            };
            sheet.Range["A2:A4"].NumberFormat = "0000";
            sheet.Range["E2:E4"].FormulaR1C1 = "=RC[-1]/RC[-2]";
            sheet.Range["E2:E4"].NumberFormat = "0%";
            sheet.Range["F2"].Value2 = 46000;
            sheet.Range["F2"].NumberFormat = "yyyy-mm-dd";
            sheet.Range["A:F"].ColumnWidth = 18;
            sheet.Range["A1:E4"].AutoFilter(4, ">=8");
            var selected = sheet.Range["A1:F4"];
            selected.Select();
            string values = AiSelection.Read(selected, false);
            Check(values.Contains("0007") && values.Contains("80%") && values.Contains("2025-12-09") &&
                !values.Contains("隐藏反馈标记") && !values.Contains("D2/C2"), "筛选后的显示值、百分比、日期和前导零");
            string formulas = AiSelection.Read(sheet.Range["E2"], true);
            Check(formulas.Contains("80%") && formulas.Contains("=D2/C2") && !formulas.Contains("A2="), "单一公式单元格的边界");
            var multi = app.Union(sheet.Range["A2"], sheet.Range["E4"]);
            string sparse = AiSelection.Read(multi, false);
            Check(sparse.Contains("A2=") && sparse.Contains("E4=") && !sparse.Contains("B2="), "不连续选区保持坐标");
            sheet.Range["B:B"].EntireColumn.Hidden = true;
            Check(!AiSelection.Read(selected, false).Contains("练习很实用"), "隐藏列排除");
            sheet.Range["B:B"].EntireColumn.Hidden = false;
            try { AiSelection.Read(sheet.Range["A:A"], false); throw new Exception("全列没有被限制"); }
            catch (InvalidOperationException ex) { Check(ex.Message.Contains("选区过大"), "大选区的中文提示"); }

            using (var handler = new FakeChat())
            using (var http = new HttpClient(handler))
            using (var form = new Form { ShowInTaskbar = false, Opacity = 0, Width = 410, Height = 600 })
            using (var pane = new AiPaneControl { Dock = DockStyle.Fill }) {
                var service = new AiChatClient(http, TimeSpan.FromMilliseconds(900));
                form.Controls.Add(pane);
                pane.Attach(window, settings, service);
                form.Show();
                int black = System.Drawing.Color.Black.ToArgb();
                Check(Find<Button>(pane, "newChat").ForeColor.ToArgb() == black && Find<Button>(pane, "settings").ForeColor.ToArgb() == black,
                    "新对话与设置使用纯黑文字");
                Send(pane, "怎样写完成率公式？");
                Check(handler.Model == AiPlatform.Flash && handler.Conversations.Last().Last() == "怎样写完成率公式？", "Flash 普通提问仅发送问题");
                Check(Find<RichTextBox>(pane, "answer").Text == "模拟回答", "流式分片拼接及最终回答");
                var clipboard = Clipboard.GetDataObject();
                if (clipboard == null || clipboard.GetFormats(false).Length == 0) {
                    Find<Button>(pane, "copy").PerformClick();
                    Check(Clipboard.GetText() == "模拟回答", "每条回答的复制按钮");
                    Clipboard.Clear();
                } else {
                    Check(Find<Button>(pane, "copy").Enabled, "复制按钮可用，本轮保留用户已有的剪贴板");
                }
                Find<CheckBox>(pane, "selection").Checked = true;
                Find<CheckBox>(pane, "formulas").Checked = true;
                Find<ComboBox>(pane, "model").SelectedIndex = 1;
                Send(pane, "结合选区解释");
                var sent = handler.Conversations.Last();
                Check(sent.Length == 4 && sent[2] == "模拟回答" && sent[3].Contains("培训反馈!A1:F4") &&
                    sent[3].Contains("=D2/C2") && !sent[3].Contains("隐藏反馈标记") && handler.Model == AiPlatform.Pro &&
                    settings.ReadModel(AiPlatform.DeepSeek) == AiPlatform.Pro, "V4 Pro 追问、地址、公式和模型记忆");
                otherBook = app.Workbooks.Add();
                ((Excel.Worksheet)otherBook.ActiveSheet).Range["B7"].Select();
                using (var other = new AiPaneControl { Dock = DockStyle.Fill }) {
                    form.Controls.Add(other);
                    other.BringToFront();
                    other.Attach(otherBook.Windows[1], settings, service);
                    Send(other, "新窗口的问题");
                    Check(handler.Conversations.Last().Length == 2 && other.Controls.Find("asked", true).Length == 1,
                        "另一个 Excel 窗口的独立对话");
                    form.Controls.Remove(other);
                }
                Console.WriteLine("OK 关闭第二个验收面板");
                book.Activate();
                Find<Button>(pane, "newChat").PerformClick();
                Find<CheckBox>(pane, "selection").Checked = false;
                Check(pane.Controls.Find("asked", true).Length == 0, "新对话清理当前记录");
                handler.Status = HttpStatusCode.Unauthorized;
                Send(pane, "原问题");
                Check(Find<Label>(pane, "status").Text.Contains("密钥无效") && Find<TextBox>(pane, "question").Text == "原问题",
                    "无效密钥提示并保留原问题");
                handler.Status = HttpStatusCode.OK;
                handler.Timeout = true;
                Send(pane, "超时测试");
                Check(Find<Label>(pane, "status").Text.Contains("超时"), "网络超时的中文提示");
                handler.Timeout = false;
                handler.BreakStream = true;
                Send(pane, "中断测试");
                Check(Find<Label>(pane, "status").Text.Contains("完整") && handler.Conversations.Last().Length == 2,
                    "中断的回答不进入后续对话");
                settings.SaveKey(AiPlatform.DeepSeek, "");
                int requests = handler.Conversations.Count;
                Send(pane, "尚无密钥");
                Check(settings.ReadKey(AiPlatform.DeepSeek) == "" && requests == handler.Conversations.Count &&
                    Find<Label>(pane, "status").Text.Contains("设置"), "清除密钥及未配置时的提示");
            }
            Console.WriteLine("Excel " + app.Version + "；独立实例，验收程序 " + (Environment.Is64BitProcess ? "64" : "32") + " 位");
        } finally {
            if (otherBook != null) otherBook.Close(false);
            if (book != null) book.Close(false);
            if (app != null) app.Quit();
            Registry.CurrentUser.DeleteSubKeyTree(path, false);
        }
    }

    static void Rejected(Action action, string reason) {
        try { action(); }
        catch (InvalidOperationException ex) { Check(ex.Message.Contains(reason), reason); return; }
        throw new Exception("验收应当拦截此操作：" + reason);
    }

    static AiWriteRequest TestPlan(string prompt, string source, string target, params string[] categories) {
        string plan = new JavaScriptSerializer().Serialize(new { action = "fill", source, target, labels = categories });
        return AiWriteRequest.FromAnswer(prompt, null, AiWriteRequest.References(prompt), plan);
    }

    internal static void Fill() {
        const string instruction = "根据 AA 列的留言，把情绪写入 AB 列";
        var fill = new AiSentimentFill(TestPlan(instruction, "AA", "AB"));
        Check(fill.Source == "AA" && fill.Target == "AB" &&
            TestPlan("请把 ａ 列留言的情绪填到 ｂ 列。", "A", "B") != null, "直接指令支持不同列标和全角字母");
        Check(TestPlan("请解释怎么根据 A 列的留言，把情绪写入 B 列", "A", "B") == null &&
            TestPlan("根据A列的留言不要把情绪写入B列", "A", "B") == null, "咨询和明确否定不写入");
        Rejected(() => TestPlan(instruction, "AA", "AC"), "明确");
        Rejected(() => TestPlan("根据A列的留言，把情绪写入B列和C列", "A", "B"), "一个目标列");
        Rejected(() => TestPlan("A2的处理结果写到Other!C4", "A2", "C4"), "指定的工作表");
        Check(TestPlan("根据A的内容，把结论放到B", "A", "B") != null, "省略列字仍能识别地址");
        Rejected(() => TestPlan("根据A列的留言，把情绪写入A列", "A", "A"), "相同");
        Rejected(() => TestPlan("根据A列的留言，把情绪写入XFE列", "A", "XFE"), "XFD");
        var labelsForTest = new[] { "正面", "负面", "中立" };
        foreach (string bad in new[] { "[]", "[[8,\"中立\"]]", "[[2,\"=1+1\"]]", "[[2,\"正面\"],[2,\"负面\"]]" })
            Rejected(() => AiSentimentFill.ReadLabels(bad, new[] { 2 }, labelsForTest), "不匹配");
        var custom = TestPlan("看 A2:A7 的内容，请在 C10:C15 分别标上‘甲类’或‘乙类’", "A2:A7", "C10:C15", "甲类", "乙类");
        Check(custom.Source.First == 2 && custom.Target.First == 10 && custom.Target.Last == 15 && custom.Labels.Length == 2, "自定义类别与指定目标范围");
        Rejected(() => AiSentimentFill.ReadLabels("[[2,\"旧类别\"]]", new[] { 2 }, custom.Labels), "不匹配");
        Rejected(() => TestPlan(instruction, "AA", "AB", "未要求的标签"), "分类名称");

        Excel.Application app = null;
        Excel.Workbook book = null;
        try {
            app = new Excel.Application { DisplayAlerts = false };
            book = app.Workbooks.Add();
            var window = book.Windows[1];
            var sheet = (Excel.Worksheet)book.ActiveSheet;
            sheet.Range["AA1", "AB7"].Value2 = new object[,] {
                { "留言", "情绪" }, { "包装破损", null }, { "筛掉的客户", "隐藏值" }, { "包装破损", "原有批注" },
                { null, "空行旁的值" }, { "周二收到包裹", null }, { "很满意", null } };
            sheet.Range["AB7"].Formula = "=\"原公式\"";
            sheet.Range["AA3"].EntireRow.Hidden = true;
            fill.Prepare(window, null);
            Check(fill.Count == 4, "只读取可见非空留言，跳过表头");
            var labels = AiSentimentFill.ReadLabels("[[7,\"正面\"],[6,\"中立\"],[4,\"负面\"],[2,\"负面\"]]", new[] { 2, 4, 6, 7 }, labelsForTest);
            string note = fill.Apply(labels, message => false, CancellationToken.None);
            Check(note.Contains("写入 2 条") && (string)sheet.Range["AB2"].Value2 == "负面" &&
                (string)sheet.Range["AB6"].Value2 == "中立" && (string)sheet.Range["AB1"].Value2 == "情绪" &&
                (string)sheet.Range["AB3"].Value2 == "隐藏值" && (string)sheet.Range["AB4"].Value2 == "原有批注" &&
                (string)sheet.Range["AB5"].Value2 == "空行旁的值" && (bool)sheet.Range["AB7"].HasFormula,
                "乱序模型结果按行号回填，保留隐藏行、空行、已有内容及公式");
            fill.Prepare(window, sheet.Range["AA4"]);
            var one = new Dictionary<int, string> { { 4, "负面" } };
            bool asked = false;
            fill.Apply(one, message => { asked = true; return true; }, CancellationToken.None);
            Check(asked && (string)sheet.Range["AB4"].Value2 == "负面", "限定单行，确认后替换已有普通值");
            fill.Prepare(window, null);
            note = fill.Apply(labels, message => { throw new Exception("一致结果不应询问覆盖"); }, CancellationToken.None);
            Check(note.Contains("写入 0 条"), "重复执行保留已有正确结果");

            sheet.Range["AB2"].ClearContents();
            fill.Prepare(window, null);
            sheet.Range["AA4"].Value2 = "在等待时修改了留言";
            Rejected(() => fill.Apply(labels, message => true, CancellationToken.None), "已变化");
            Check(sheet.Range["AB2"].Value2 == null, "等待时更改内容不会写入任何行");
            fill.Prepare(window, null);
            sheet.Range["AB6"].Value2 = "手工填写";
            Rejected(() => fill.Apply(labels, message => true, CancellationToken.None), "已变化");
            fill.Prepare(window, null);
            var other = (Excel.Worksheet)book.Worksheets.Add();
            Rejected(() => fill.Apply(labels, message => true, CancellationToken.None), "已切换");
            Check(other.Range["AB2"].Value2 == null, "切换工作表不会错填");
            other.Range["A1", "B6"].Value2 = new object[,] {
                { "客人原话", "情绪标签" }, { "周二签收", null }, { "销售组原话", "分析" },
                { "很喜欢", null }, { "排除这条", null }, { "合作愉快", null } };
            var table = other.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, other.Range["A3:B6"],
                Type.Missing, Excel.XlYesNoGuess.xlYes);
            table.ShowTotals = true;
            table.Range.AutoFilter(1, "<>排除这条");
            var normal = new AiSentimentFill(TestPlan("根据A列的留言，把情绪写入B列", "A", "B"));
            normal.Prepare(window, null);
            Check(normal.Count == 3, "识别结果列表头及结构化表格，跳过汇总行和筛掉的留言");
            normal.Apply(new Dictionary<int, string> { { 2, "中立" }, { 4, "正面" }, { 6, "正面" } },
                message => { throw new Exception("不应改写表头"); }, CancellationToken.None);
            Check((string)other.Range["B1"].Value2 == "情绪标签" && (string)other.Range["B3"].Value2 == "分析" &&
                other.Range["B5"].Value2 == null && (string)other.Range["B6"].Value2 == "正面", "真实筛选后仍按工作表行号填写");
            ((Excel._Worksheet)sheet).Activate();
            fill.Prepare(window, sheet.Range["AA2"]);
            try { fill.Apply(new Dictionary<int, string> { { 2, "负面" } }, message => true, new CancellationToken(true)); }
            catch (OperationCanceledException) { }
            Check(sheet.Range["AB2"].Value2 == null, "取消后不写入");
            var offsetFill = new AiSentimentFill(TestPlan("将AA2:AA4的原话整理后写到AC10:AC12", "AA2:AA4", "AC10:AC12"));
            offsetFill.Prepare(window, null);
            offsetFill.Apply(new Dictionary<int, string> { { 2, "=1+1" }, { 4, "001" } }, message => true, CancellationToken.None);
            Check((string)sheet.Range["AC10"].Value2 == "=1+1" && !(bool)sheet.Range["AC10"].HasFormula &&
                sheet.Range["AC11"].Value2 == null && (string)sheet.Range["AC12"].Value2 == "001",
                "文本按指定起点写入，保留筛选间隔、前导零和等号原文");
            Rejected(() => new AiSentimentFill(TestPlan("将AA2:AA4的原话写入AC20", "AA2:AA4", "AC20")).Prepare(window, null), "容纳不下");
            RepeatedWrite(window, sheet);
            sheet.Protect();
            Rejected(() => fill.Apply(new Dictionary<int, string> { { 2, "负面" } }, message => true, CancellationToken.None), "受保护");
            Check(sheet.Range["AB2"].Value2 == null, "受保护的结果格未被修改");
        } finally {
            if (book != null) book.Close(false);
            if (app != null) app.Quit();
        }
    }

    static void RepeatedWrite(Excel.Window window, Excel.Worksheet sheet) {
        string path = @"Software\Chage\VerifyWrite-" + Guid.NewGuid().ToString("N");
        var settings = new AiSettings(path);
        var json = new JavaScriptSerializer();
        var previous = SynchronizationContext.Current;
        try {
            settings.SaveKey(AiPlatform.DeepSeek, "offline-test-key");
            using (var handler = new FakeChat())
            using (var http = new HttpClient(handler))
            using (var form = new Form { ShowInTaskbar = false, Opacity = 0 })
            using (var pane = new AiPaneControl { Dock = DockStyle.Fill }) {
                form.Controls.Add(pane);
                pane.Attach(window, settings, new AiChatClient(http));
                sheet.Range["Z20:Z21"].Value2 = new object[,] { { "样本甲" }, { "样本乙" } };
                sheet.Range["Z20:Z21"].Select();
                form.Show();
                Find<CheckBox>(pane, "selection").Checked = true;
                for (int i = 0; i < 2; i++) {
                    string[] labels = i == 0 ? new[] { "甲类", "乙类" } : new[] { "第一组", "第二组" };
                    string destination = i == 0 ? "AE30:AE31" : "AF40:AF41";
                    string prompt = "请按所选原文用“" + labels[0] + "”或“" + labels[1] + "”标注，结果放到" + destination;
                    handler.Reply = messages => {
                        var data = (Dictionary<string, object>)json.DeserializeObject(messages.Last());
                        if (messages.Length != 2 || !Object.Equals(data["instruction"], prompt)) throw new Exception("混入了其他轮次的指令");
                        if (data.ContainsKey("references"))
                            return json.Serialize(new { action = "fill", source = "selection", target = destination, labels });
                        if (!((object[])data["labels"]).Cast<string>().SequenceEqual(labels)) throw new Exception("没有沿用当前指令的分类");
                        return json.Serialize(((object[])data["rows"]).Cast<object[]>().Select(r =>
                            new object[] { r[0], Object.Equals(r[1], "样本甲") ? labels[0] : labels[1] }).ToArray());
                    };
                    if (i == 1) sheet.Range["Z20:Z21"].Value2 = new object[,] { { "样本乙" }, { "样本甲" } };
                    SynchronizationContext.SetSynchronizationContext(new SynchronizationContext());
                    Send(pane, prompt);
                    Check(Find<TextBox>(pane, "question").Text.Length == 0 &&
                        (string)sheet.Range[destination.Split(':')[0]].Value2 == labels[i] &&
                        (string)sheet.Range[destination.Split(':')[1]].Value2 == labels[1 - i],
                        "换用 Office 线程上下文后仍按本轮标签、原文与地址写入");
                }
            }
        } finally {
            SynchronizationContext.SetSynchronizationContext(previous);
            Registry.CurrentUser.DeleteSubKeyTree(path, false);
        }
    }

    internal static void Platforms() {
        var official = AiPlatform.DeepSeek;
        var silicon = AiPlatform.SiliconFlow;
        string path = @"Software\Chage\VerifyAiPlatforms-" + Guid.NewGuid().ToString("N");
        var settings = new AiSettings(path);
        try {
            settings.SaveKey(official, "offline-test-key");
            settings.SaveModel(official, AiPlatform.Pro);
            byte[] legacy;
            using (var reg = Registry.CurrentUser.OpenSubKey(path + @"\DeepSeek"))
                legacy = (byte[])reg.GetValue("ApiKey");
            Check(settings.ReadPlatform() == official && settings.ReadKey(silicon) == "",
                "沿用旧版 DeepSeek 配置，未配置的硅基流动没有密钥");
            using (var handler = new FakeChat())
            using (var http = new HttpClient(handler))
            using (var form = new Form { ShowInTaskbar = false, Width = 365, Height = 600, Opacity = 0 })
            using (var pane = new AiPaneControl { Dock = DockStyle.Fill }) {
                form.Controls.Add(pane);
                pane.Attach(null, settings, new AiChatClient(http));
                form.Show();
                var provider = Find<ComboBox>(pane, "provider");
                var id = Find<TextBox>(pane, "customModel");
                var status = Find<Label>(pane, "status");
                Check(provider.SelectedItem == official && Find<ComboBox>(pane, "model").SelectedIndex == 1, "升级后保留官方模型选择");
                Send(pane, "仅官方平台的旧话题");
                provider.SelectedItem = silicon;
                Send(pane, "新平台没有密钥");
                Check(handler.Conversations.Count == 1 && status.Text.Contains("硅基流动") && id.Visible &&
                    id.Text == "deepseek-ai/DeepSeek-V4.1-Flash",
                    "切换平台展示可编辑模型 ID，缺少该平台密钥时不发送");
                settings.SaveKey(silicon, "offline-silicon-only");
                using (var dialog = new AiKeyDialog(settings, silicon)) {
                    var keyBox = Find<TextBox>(dialog, "apiKey");
                    Check(keyBox.UseSystemPasswordChar && keyBox.Text == "offline-silicon-only", "设置窗口仅展示当前平台的遮罩密钥");
                }
                using (var reg = Registry.CurrentUser.OpenSubKey(path + @"\SiliconFlow"))
                    Check(!Encoding.UTF8.GetString((byte[])reg.GetValue("ApiKey")).Contains("offline-silicon-only"), "硅基流动密钥在独立配置中加密保存");
                const string typed = "Pro/Example-Lab/Chat.Future-2.1";
                id.Text = "  " + typed + "  ";
                handler.Platform = silicon;
                handler.ExpectedKey = "offline-silicon-only";
                Send(pane, "硅基流动首题");
                Check(handler.Model == typed && settings.ReadModel(silicon) == typed && handler.Conversations.Last().Length == 2,
                    "自定义 ID 保留前缀及大小写，硅基流动只收到自己的密钥与对话");
                Send(pane, "继续硅基流动的话题");
                Check(handler.Conversations.Last()[1] == "硅基流动首题" && new AiSettings(path).ReadPlatform() == silicon,
                    "硅基流动可以追问，下一次打开时记住平台");
                int sent = handler.Conversations.Count;
                foreach (string invalid in new[] { "", "two words", "https://example.com/model", "sk-fake-value" }) {
                    id.Text = invalid;
                    Send(pane, "检查模型 ID");
                    Check(handler.Conversations.Count == sent && status.Text.Contains("模型 ID"), "无效模型输入在本地提示");
                }
                id.Text = typed;
                handler.Status = HttpStatusCode.BadRequest;
                Send(pane, "模型不存在");
                Check(status.Text.Contains("硅基流动") && status.Text.Contains("模型 ID"), "模型不可用时提示核对模型广场");
                handler.Status = HttpStatusCode.Unauthorized;
                Send(pane, "错误的硅基流动密钥");
                Check(status.Text.Contains("硅基流动密钥无效"), "无效密钥提示指向当前平台");
                handler.Status = HttpStatusCode.OK;
                provider.SelectedItem = official;
                handler.Platform = official;
                handler.ExpectedKey = "offline-test-key";
                Send(pane, "继续官方的话题");
                string[] resumed = handler.Conversations.Last();
                Check(handler.Model == AiPlatform.Pro && resumed.Length == 4 && resumed[1] == "仅官方平台的旧话题",
                    "切回 DeepSeek 恢复其原有模型和对话");
                provider.SelectedItem = silicon;
                Find<Button>(pane, "newChat").PerformClick();
                Check(!pane.Controls.Find("answer", true).Any(c => c.Visible), "新对话清除当前平台记录");
                provider.SelectedItem = official;
                Check(pane.Controls.Find("answer", true).Any(c => c.Visible), "另一个平台的回答仍可查看");
            }
            settings.SaveKey(silicon, "");
            using (var reg = Registry.CurrentUser.OpenSubKey(path + @"\DeepSeek"))
                Check(legacy.SequenceEqual((byte[])reg.GetValue("ApiKey")) && settings.ReadKey(official) == "offline-test-key" &&
                    settings.ReadKey(silicon) == "", "清除硅基流动密钥不影响既有 DeepSeek 密钥");
        } finally { Registry.CurrentUser.DeleteSubKeyTree(path, false); }
    }

    internal static int Live() {
        string key = new AiSettings().ReadKey(AiPlatform.DeepSeek);
        if (String.IsNullOrWhiteSpace(key)) key = Environment.GetEnvironmentVariable("DEEPSEEK_API_KEY");
        if (String.IsNullOrWhiteSpace(key)) key = Environment.GetEnvironmentVariable("DEEPSEEK_API_KEY", EnvironmentVariableTarget.User);
        if (String.IsNullOrWhiteSpace(key)) {
            Console.WriteLine("待联网实测：Flash、V4 Pro。当前账户未配置 DeepSeek 官方 API 密钥。");
            return 2;
        }
        int failures = 0;
        foreach (string model in new[] { AiPlatform.Flash, AiPlatform.Pro }) {
            try {
                string result = AiChatClient.Shared.Answer(AiPlatform.DeepSeek, key, model, new[] { new AiMessage("user", "请只回复 OK。") },
                    unused => { }, CancellationToken.None).GetAwaiter().GetResult();
                Check(result.Trim().Length > 0, "官方联网问答 " + model);
            } catch (Exception ex) { Console.WriteLine(model + " 实测失败：" + ex.Message); failures++; }
        }
        return failures == 0 ? 0 : 1;
    }
}
