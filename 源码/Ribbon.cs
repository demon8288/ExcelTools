using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Office=Microsoft.Office.Core;
using Excel=Microsoft.Office.Interop.Excel;

[assembly:AssemblyVersion("1.0.0.0")]
[assembly:AssemblyTitle("查哥工具箱")]
[assembly:System.Runtime.CompilerServices.InternalsVisibleTo("Verify")]
[assembly:ComVisible(false)]
namespace Chage {
    [ComVisible(true), Guid("3E1C642F-7782-4A6B-90DB-4637C1770EC7"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IButtons {
        [DispId(1)] object Icon(Office.IRibbonControl control);
        [DispId(2)] void Click(Office.IRibbonControl control);
        [DispId(3)] void RibbonLoaded(Office.IRibbonUI ribbon);
        [DispId(4)] string VersionLabel(Office.IRibbonControl control);
        [DispId(5)] string UpdateLabel(Office.IRibbonControl control);
    }

    internal sealed class Picture : AxHost {
        private Picture():base(""){}
        public static object Load(string id,int pixels) {
            using(var s=typeof(Picture).Assembly.GetManifestResourceStream(id+"-"+pixels+".png"))
            using(var bitmap=new Bitmap(s)) return GetIPictureDispFromPicture(bitmap);
        }
    }

    [ComVisible(true), Guid("BF695240-0AD2-4D00-BBF5-8E43778FFA6B"), ProgId("Chage.ExcelToolbox"),
        ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IButtons))]
    public sealed class Ribbon : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer, IButtons {
        Excel.Application app;
        readonly AiPanes aiPanes = new AiPanes();
        public void CTPFactoryAvailable(Office.ICTPFactory factory) { aiPanes.Factory = factory; }
        Spotlight spotlight;
        Office.IRibbonUI ribbonUI;
        UpdateChecks updates;
        readonly Dictionary<string,object> images=new Dictionary<string,object>();
        public void OnConnection(object application,ext_ConnectMode mode,object addin,ref Array custom){
            app=(Excel.Application)application;
            spotlight=new Spotlight(app);
            updates=new UpdateChecks(ReadyForUpdate, ToolboxRelease.Fetch,
                (manual, release) => UpdateChecks.Show(new WindowHandle(app.Hwnd), manual, release), RefreshUpdateLabel);
        }
        public void OnDisconnection(ext_DisconnectMode mode,ref Array custom){aiPanes.Dispose();CloseUpdates();CloseSpotlight();images.Clear();app=null;}
        public void OnAddInsUpdate(ref Array custom){}
        public void OnStartupComplete(ref Array custom){}
        public void OnBeginShutdown(ref Array custom){aiPanes.Dispose();CloseUpdates();CloseSpotlight();}
        bool ReadyForUpdate() {
            try { return app != null && app.Visible && app.Interactive && app.Ready; }
            catch (COMException) { return false; }
        }
        void RefreshUpdateLabel() {
            try { if (ribbonUI != null) ribbonUI.InvalidateControl("checkUpdates"); }
            catch (COMException) { } // Excel may already be closing its ribbon.
        }
        void CloseUpdates() {
            if (updates != null) { updates.Dispose(); updates = null; }
            ribbonUI = null;
        }
        public void RibbonLoaded(Office.IRibbonUI ribbon) { ribbonUI = ribbon; }
        public string VersionLabel(Office.IRibbonControl control) { return "版本 v" + ToolboxVersion.Number; }
        public string UpdateLabel(Office.IRibbonControl control) {
            return updates != null && updates.Manual ? "正在检查…" : "检查更新";
        }
        void CloseSpotlight() { if(spotlight!=null){spotlight.Dispose();spotlight=null;} }
        public string GetCustomUI(string ribbonID) {
            using(var reader=new StreamReader(typeof(Ribbon).Assembly.GetManifestResourceStream("ribbon.xml")))return reader.ReadToEnd();
        }
        public object Icon(Office.IRibbonControl control) {
            // 折叠组可通过 tag 复用按钮图片，组和按钮仍有各自的 ID 和操作。
            string imageId = control.Tag;
            if (string.IsNullOrEmpty(imageId)) imageId = control.Id;
            object result;
            if (!images.TryGetValue(imageId, out result))
                images[imageId] = result = Picture.Load(imageId, 32);
            return result;
        }
        public void Click(Office.IRibbonControl control) {
            var owner=new WindowHandle(app.Hwnd);
            try {
                switch (control.Id) {
                    case "askAI": aiPanes.Toggle(app, control.Context as Excel.Window ?? app.ActiveWindow); return;
                    case "checkUpdates": updates.CheckNow(); return;
                    case "officialAccount": ShowQr(owner,"关注公众号","official.png"); return;
                    case "contactChage": ShowQr(owner,"联系查哥","contact.jpg"); return;
                    case "qqGroup": ShowQr(owner,"加入QQ群","group.jpg"); return;
                    case "donate": ShowDonation(owner); return;
                    case "chageHome":
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("https://www.claioffice.com/") { UseShellExecute=true });
                        return;
                }
                if (control.Id == "listFiles") {
                    using (var picker = new FolderBrowserDialog {Description="选择要列出文件的文件夹，仅提取本层文件。",ShowNewFolderButton=false}) {
                        if (picker.ShowDialog(owner) == DialogResult.OK) Operations.ListFileNames(app,picker.SelectedPath);
                    }
                    return;
                }
                if(control.Id=="collect" || control.Id=="stack") {
                    bool keepSheets=control.Id=="collect";
                    const string reminder="如果也要合并当前打开的工作簿，请点“取消”，先保存并关闭该工作簿，再新建一个空白工作簿，从“查哥工具箱”重新运行本功能，并选择刚才关闭的文件。\n\n只合并其他文件，或已在空白工作簿中准备好，请点“确定”继续选择文件。";
                    if(MessageBox.Show(owner,reminder,"跨工作簿合并提醒",MessageBoxButtons.OKCancel,
                        MessageBoxIcon.Information)!=DialogResult.OK)return;
                    using(var dialog=new MultiBookForm(keepSheets)) {
                        if(dialog.ShowDialog(owner)!=DialogResult.OK)return;
                        var result=Operations.MergeFiles(app,dialog.Files,keepSheets,dialog.HeaderRow);
                        string summary=keepSheets?"新工作簿中保留了 "+result.Sheets+" 张工作表。":
                            result.Sheets+" 张工作表合并为一张明细表，共 "+result.Rows+" 条记录。"+
                            (result.Empty==0?"":"其中 "+result.Empty+" 张在表头行及以下为空。");
                        MessageBox.Show(owner,"已处理 "+result.Books+" 个工作簿。"+summary+"\n请按需保存新工作簿。","合并完成");
                    }
                    return;
                }
                var wb=app.ActiveWorkbook;
                if(wb==null)throw new InvalidOperationException("请先打开要处理的工作簿。");
                switch(control.Id) {
                    case "residentId": case "bankAmount": case "colorStats":
                        DataToolsDialog.Run(app, owner, control.Id);
                        return;
                    case "mergeVertical":
                        if (VerticalMerge.Run(app) == 0)
                            MessageBox.Show(owner, "没有找到连续相同的值或可并入上方的空白单元格。", "纵向合并");
                        break;
                    case "mergeIntoOne":
                        MergeIntoOne.Run(app);
                        break;
                    case "splitLines":
                        SplitLines.Run(app);
                        break;
                    case "unmergeFill":
                        UnmergeFill.Run(app);
                        break;
                    case "pasteVisible":
                        VisiblePaste.Run(app, owner);
                        break;
                    case "pasteVisibleReset":
                        VisiblePaste.Reset(owner);
                        break;
                    case "removeHyperlinks":
                        string linkResult = SheetHyperlinks.Remove(app.ActiveSheet as Excel.Worksheet, count =>
                            MessageBox.Show(owner, "当前工作表中有 " + count + " 处 HYPERLINK 公式。去除链接会将这些公式转为当前计算结果。是否继续？",
                                "去除超链接", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes);
                        if (linkResult != null) MessageBox.Show(owner, linkResult, "去除超链接");
                        break;
                    case "releaseSheets":
                        Operations.RunSheetRelease(wb, Operations.CustomSheetRelease);
                        break;
                    case "showSheets":
                        int revealed=Operations.RevealSheets(wb);
                        MessageBox.Show(owner,revealed==0?"当前工作簿的所有工作表都已显示。":"已显示 "+revealed+" 张工作表。请按需保存当前工作簿。","取消隐藏所有工作表");
                        break;
                    case "spotlight":
                        spotlight.SetEnabled(!spotlight.Enabled);
                        break;
                    case "spotColor":
                        using(var dialog=new ColorDialog {Color=spotlight.Tint,FullOpen=true}) {
                            if(dialog.ShowDialog(owner)==DialogResult.OK) {
                                spotlight.Tint=dialog.Color;
                                spotlight.SetEnabled(true);
                            }
                        }
                        break;
                    case "nameBooks": case "nameSheets":
                        var selected = app.Selection as Excel.Range;
                        if (selected == null) throw new InvalidOperationException("请先选中要用作名称的单元格。");
                        if (control.Id == "nameBooks") {
                            using (var picker = new FolderBrowserDialog {Description="选择保存文件夹，每个非空名称将生成一份空白 .xlsx 工作簿。"}) {
                                if (picker.ShowDialog(owner) != DialogResult.OK) return;
                                int count = Operations.CreateNamedBooks(selected,picker.SelectedPath);
                                MessageBox.Show(owner,"已创建 "+count+" 个工作簿。\n"+picker.SelectedPath,"按名称建工作簿");
                            }
                        } else {
                            int count = Operations.CreateNamedSheets(selected);
                            MessageBox.Show(owner,"已在当前工作簿末尾添加 "+count+" 张工作表。请按需保存工作簿。","按名称建工作表");
                        }
                        break;
                    case "merge": Merge(owner,wb); break;
                    case "files": case "tabs": Split(owner,control.Id=="files"); break;
                    case "exportSheets":
                        using(var picker=new FolderBrowserDialog {Description="选择保存位置。每张普通工作表（含隐藏表）将单独保存为一个无宏 .xlsx 文件，跨表引用按当前值保存。"}){
                            if(picker.ShowDialog(owner)!=DialogResult.OK)return;
                            string folder=Operations.ExportWorksheets(wb,picker.SelectedPath);
                            MessageBox.Show(owner,"已逐表导出 "+Directory.GetFiles(folder,"*.xlsx").Length+" 个工作簿。\n"+folder,"逐表另存工作簿");
                        }
                        break;
                    case "sheetIndex": case "backIndex":
                        bool returns=control.Id=="backIndex";
                        int hidden=Operations.HiddenCount(wb);
                        if(hidden>0 && MessageBox.Show(owner,"当前工作簿含 "+hidden+" 张隐藏工作表（包括深度隐藏）。为使每个目录项都能跳转，继续会在当前工作簿中显示这些表。是否继续？",
                            "工作表可见性",MessageBoxButtons.OKCancel,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.OK)return;
                        var index=Operations.BuildIndex(wb,returns,hidden>0);
                        MessageBox.Show(owner,"目录「"+index.Name+"」已放在最前面。"+(returns?"各表首行已添加返回目录链接。":"点击表名即可跳转。")+"\n保存当前工作簿后生效。","工作表导航");
                        break;
                }
            }catch(BatchNameErrors ex){
                using (var form = new Form {Text="请先修正以下名称 · 本次创建 0 项",StartPosition=FormStartPosition.CenterParent,
                    ClientSize=new Size(620,310),MinimizeBox=false,ShowInTaskbar=false}) {
                    var details = new TextBox {Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Both,WordWrap=false,
                        Dock=DockStyle.Fill,Text=ex.Message,Font=new Font("Microsoft YaHei UI",10)};
                    var close = new Button {Text="关闭，返回修改",Dock=DockStyle.Bottom,Height=36,DialogResult=DialogResult.OK};
                    form.Controls.Add(details);form.Controls.Add(close);form.CancelButton=close;form.AcceptButton=close;
                    form.ShowDialog(owner);
                }
            }catch(Exception ex){MessageBox.Show(owner,ex.Message,"查哥工具箱",MessageBoxButtons.OK,MessageBoxIcon.Information);}
        }
        static void ShowDonation(IWin32Window owner) {
            var assembly = typeof(Ribbon).Assembly;
            using (var wechatStream = assembly.GetManifestResourceStream("about.wechat-pay.png"))
            using (var alipayStream = assembly.GetManifestResourceStream("about.alipay.png"))
            using (var wechat = Image.FromStream(wechatStream))
            using (var alipay = Image.FromStream(alipayStream))
            using (var dialog = new Form {
                Text = "自愿捐赠 · 查哥工具箱", StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog, ShowInTaskbar = false,
                MaximizeBox = false, MinimizeBox = false, ShowIcon = false, KeyPreview = true,
                AutoScaleMode = AutoScaleMode.None, BackColor = Color.White
            }) {
                const int codeSize = 150;
                const int margin = 20;
                int labelHeight = TextRenderer.MeasureText("微信支付", dialog.Font).Height + 4;
                int imageTop = margin + labelHeight + margin;
                dialog.ClientSize = new Size(2 * codeSize + 4 * margin, imageTop + codeSize + margin);
                var codes = new[] {
                    new { Label = "微信支付", Image = wechat },
                    new { Label = "支付宝", Image = alipay }
                };
                int left = margin;
                foreach (var code in codes) {
                    dialog.Controls.Add(new Label {
                        Text = code.Label, Bounds = new Rectangle(left, margin, codeSize, labelHeight),
                        TextAlign = ContentAlignment.MiddleCenter
                    });
                    dialog.Controls.Add(new PictureBox {
                        Image = code.Image, Bounds = new Rectangle(left, imageTop, codeSize, codeSize),
                        SizeMode = PictureBoxSizeMode.Normal, AccessibleName = code.Label + "收款码",
                        AccessibleRole = AccessibleRole.Graphic
                    });
                    left += codeSize + 2 * margin;
                }
                dialog.KeyDown += (sender, e) => { if (e.KeyCode == Keys.Escape) dialog.Close(); };
                dialog.ShowDialog(owner);
            }
        }
        static void ShowQr(IWin32Window owner, string title, string file) {
            using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("about." + file))
            using (var image = Image.FromStream(stream))
            using (var dialog = new Form {
                Text = title + " · 查哥工具箱", StartPosition = FormStartPosition.CenterParent,
                ShowInTaskbar = false, MinimizeBox = false, ShowIcon = false, KeyPreview = true,
                AutoScaleMode = AutoScaleMode.None, BackColor = Color.White
            }) {
                var screen = Screen.FromHandle(owner.Handle).WorkingArea;
                double scale = Math.Min(1.0, Math.Min(screen.Width * 0.85 / image.Width, screen.Height * 0.80 / image.Height));
                dialog.ClientSize = new Size((int)(image.Width * scale), (int)(image.Height * scale));
                dialog.Controls.Add(new PictureBox {
                    Image = image, Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom,
                    AccessibleName = title + "二维码", AccessibleRole = AccessibleRole.Graphic
                });
                dialog.KeyDown += (sender, e) => { if (e.KeyCode == Keys.Escape) dialog.Close(); };
                dialog.ShowDialog(owner);
            }
        }
        void Merge(IWin32Window owner,Excel.Workbook wb) {
            using(var dialog=new MergeForm(wb)) {
                if(dialog.ShowDialog(owner)!=DialogResult.OK)return;
                var data=dialog.Names.Select(n=>Records.Read(Records.ForMerge((Excel.Worksheet)wb.Worksheets[n],dialog.HeaderRow))).ToArray();
                Operations.Merge(app,data);
                MessageBox.Show(owner,"已汇总 "+data.Length+" 张表、"+data.Sum(d=>(long)d.Rows.Count)+" 条记录。详见新工作簿的“行数核对”表。","多表合并");
            }
        }
        Excel.Range SelectedData() {
            var selection=app.Selection as Excel.Range;
            if(selection==null || selection.Areas.Count!=1)throw new InvalidOperationException("请点选明细表里的单元格，或选中一块含表头的连续区域。");
            if(selection.CountLarge>1 && selection.Rows.Count<selection.Worksheet.Rows.Count && selection.Columns.Count<selection.Worksheet.Columns.Count)return selection;
            var cell=app.ActiveCell;
            var table=cell.ListObject;
            if(table==null)return cell.CurrentRegion;
            if(!table.ShowHeaders)throw new InvalidOperationException("请先显示 Excel 表格的标题行。");
            return table.HeaderRowRange.Resize[table.ListRows.Count+1,table.ListColumns.Count];
        }
        void Split(IWin32Window owner,bool files) {
            var range=SelectedData();
            var data=Records.Read(range);
            using(var form=new SplitForm(data,files)) {
                if(form.ShowDialog(owner)!=DialogResult.OK)return;
                if(files) {
                    using(var picker=new FolderBrowserDialog {Description="选择保存位置。工具箱会在其中新建一个结果文件夹。"}) {
                        if(picker.ShowDialog(owner)!=DialogResult.OK)return;
                        var path=Operations.SplitFiles(app,data,form.Groups,picker.SelectedPath);
                        MessageBox.Show(owner,"已生成 "+form.Groups.Count+" 份独立工作簿，共 "+data.Rows.Count+" 条记录。\n"+path,"拆分完成");
                    }
                }else {
                    Operations.SplitSheets(app,data,form.Groups);
                    MessageBox.Show(owner,"已在一个新工作簿中生成 "+form.Groups.Count+" 张工作表，共 "+data.Rows.Count+" 条记录。","拆分完成");
                }
            }
        }
    }
    internal sealed class WindowHandle : IWin32Window {
        public IntPtr Handle {get; private set;}
        public WindowHandle(int hwnd){Handle=new IntPtr(hwnd);}
    }
    internal class ChoiceForm : Form {
        protected readonly TableLayoutPanel layout=new TableLayoutPanel();
        protected readonly Button confirm=new Button();
        protected ChoiceForm(string title,string action) {
            Text=title+" · 查哥工具箱";Font=new Font("Microsoft YaHei UI",10);
            StartPosition=FormStartPosition.CenterParent;ShowInTaskbar=false;
            MinimizeBox=false;MaximizeBox=false;ClientSize=new Size(540,390);
            MinimumSize=new Size(480,370);AutoScaleMode=AutoScaleMode.Dpi;
            layout.Dock=DockStyle.Fill;layout.Padding=new Padding(16);layout.ColumnCount=1;
            Controls.Add(layout);
            confirm.Text=action;confirm.AutoSize=true;confirm.DialogResult=DialogResult.OK;
            AcceptButton=confirm;
        }
        protected void Add(Control c,bool grow=false) {
            int row=layout.RowCount++;
            layout.RowStyles.Add(grow?new RowStyle(SizeType.Percent,100):new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(c,0,row);
        }
        protected void Note(string text) {Add(new Label{Text=text,AutoSize=true,MaximumSize=new Size(490,0),Margin=new Padding(3,6,3,6)});}
        protected void Finish() {
            var bar=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,FlowDirection=FlowDirection.RightToLeft};
            var cancel=new Button{Text="取消",AutoSize=true,DialogResult=DialogResult.Cancel};
            bar.Controls.Add(confirm);bar.Controls.Add(cancel);CancelButton=cancel;Add(bar);
        }
    }
    internal sealed class MergeForm : ChoiceForm {
        sealed class SheetChoice {
            public string Name,Label;
            public override string ToString(){return Label;}
        }
        readonly CheckedListBox list=new CheckedListBox{Dock=DockStyle.Fill,CheckOnClick=true};
        readonly NumericUpDown header=new NumericUpDown{Minimum=1,Maximum=1048576,Value=1,Width=88};
        public string[] Names {get{return list.CheckedItems.Cast<SheetChoice>().Select(s=>s.Name).ToArray();}}
        public int HeaderRow {get{return (int)header.Value;}}
        public MergeForm(Excel.Workbook wb):base("当前簿选表合并","合并到新工作簿") {
            Note("从「"+wb.Name+"」勾选要汇总的工作表。列顺序可以不同，表头名称需要一致。");
            var bar=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill};
            bar.Controls.Add(new Label{Text="表头所在行",AutoSize=true,Margin=new Padding(0,5,8,0)});bar.Controls.Add(header);Add(bar);
            var actions=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill};
            foreach(bool check in new[]{true,false}){
                var button=new Button{Text=check?"全选":"全不选",AutoSize=true};
                button.Click+=(s,e)=>{for(int i=0;i<list.Items.Count;i++)list.SetItemChecked(i,check);};
                actions.Controls.Add(button);
            }
            Add(actions);
            foreach(Excel.Worksheet sheet in wb.Worksheets) {
                if(sheet.Type!=Excel.XlSheetType.xlWorksheet)continue;
                bool visible=sheet.Visible==Excel.XlSheetVisibility.xlSheetVisible;
                list.Items.Add(new SheetChoice{Name=sheet.Name,Label=sheet.Name+(visible?"":"（隐藏）")},visible);
            }
            Add(list,true);Finish();confirm.Enabled=list.CheckedItems.Count>0;
            list.ItemCheck+=(s,e)=>confirm.Enabled=list.CheckedItems.Count+(e.NewValue==CheckState.Checked?1:0)-(e.CurrentValue==CheckState.Checked?1:0)>0;
        }
    }
    internal sealed class MultiBookForm : ChoiceForm {
        readonly ListBox list=new ListBox{Dock=DockStyle.Fill,HorizontalScrollbar=true,SelectionMode=SelectionMode.MultiExtended};
        readonly NumericUpDown header=new NumericUpDown{Minimum=1,Maximum=1048576,Value=1,Width=86};
        public int HeaderRow {get{return (int)header.Value;}}
        public string[] Files {get{return list.Items.Cast<string>().ToArray();}}
        public MultiBookForm(bool keep):base(keep?"多簿合为多表":"多簿合为一表","开始合并") {
            Note(keep?"每张源工作表保留为新工作簿中的一个标签，包括隐藏表和空表。同名标签由 Excel 自动区分。":
                "包含隐藏表。按单行表头对齐并追加明细，缺少的字段留空，每行标明来源工作簿和工作表。");
            var tools=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill};
            var browse=new Button{Text="添加工作簿…",AutoSize=true};
            var remove=new Button{Text="移除选中",AutoSize=true};
            tools.Controls.Add(browse);tools.Controls.Add(remove);Add(tools);Add(list,true);
            if(!keep){
                var row=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill};
                row.Controls.Add(new Label{Text="各表表头所在行",AutoSize=true});row.Controls.Add(header);Add(row);
            }
            Note("可按 Ctrl 或 Shift 多选文件，也可再次添加其他文件夹中的工作簿。");
            Finish();confirm.Enabled=false;remove.Enabled=false;
            browse.Click+=(s,e)=>{
                using(var picker=new OpenFileDialog{Title="选择工作簿",Multiselect=true,Filter="Excel 工作簿|*.xlsx;*.xlsm;*.xlsb;*.xls",RestoreDirectory=true}){
                    if(picker.ShowDialog(this)!=DialogResult.OK)return;
                    var known=new HashSet<string>(Files,StringComparer.OrdinalIgnoreCase);
                    foreach(string file in picker.FileNames)if(known.Add(file))list.Items.Add(file);
                }
                confirm.Enabled=list.Items.Count>0;
            };
            list.SelectedIndexChanged+=(s,e)=>remove.Enabled=list.SelectedIndices.Count>0;
            remove.Click+=(s,e)=>{
                foreach(var item in list.SelectedItems.Cast<string>().ToArray())list.Items.Remove(item);
                confirm.Enabled=list.Items.Count>0;
            };
        }
    }
    internal sealed class SplitForm : ChoiceForm {
        readonly ComboBox fields=new ComboBox{Dock=DockStyle.Top,DropDownStyle=ComboBoxStyle.DropDownList};
        readonly ListView preview=new ListView{Dock=DockStyle.Fill,View=View.Details,FullRowSelect=true};
        readonly Label count=new Label{AutoSize=true};
        public List<Group> Groups {get;private set;}
        public SplitForm(Records data,bool files):base(files?"按列拆成工作簿":"按列拆成工作表",files?"选择保存位置…":"生成工作表") {
            Note(data.Sheet+"  "+data.Address+"  ·  共 "+data.Rows.Count+" 条有效记录，包含筛选隐藏的行。");
            Note("选择分组字段");fields.Items.AddRange(data.Headers);Add(fields);
            preview.Columns.Add("分组值",155);preview.Columns.Add(files?"输出文件":"输出工作表",220);preview.Columns.Add("条数",65,HorizontalAlignment.Right);
            Add(preview,true);Add(count);Finish();
            fields.SelectedIndexChanged+=(s,e)=>{
                Groups=Operations.Groups(data,fields.SelectedIndex,files);
                preview.BeginUpdate();preview.Items.Clear();
                foreach(var g in Groups)preview.Items.Add(new ListViewItem(new[]{g.Label,g.Name+(files?".xlsx":""),g.Rows.Count.ToString()}));
                preview.EndUpdate();count.Text=files?"将生成 "+Groups.Count+" 个独立文件":"将在一个新工作簿中生成 "+Groups.Count+" 张工作表";
            };
            fields.SelectedIndex=Math.Max(0,Array.IndexOf(data.Headers,"部门"));
        }
    }
}

