using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
[assembly:AssemblyVersion("1.5.0.0")]
[assembly:AssemblyFileVersion("1.5.0.0")]
[assembly:AssemblyTitle("查哥工具箱安装程序")]
[assembly:AssemblyProduct("查哥工具箱")]
namespace ChageSetup {
    class SetupForm : Form {
        readonly Label status=new Label();
        readonly Button install=new Button();
        readonly Button cancel=new Button();
        bool running,complete;
        public SetupForm() {
            Text="查哥工具箱安装程序";Font=new Font("Microsoft YaHei UI",10);
            ClientSize=new Size(480,244);FormBorderStyle=FormBorderStyle.FixedDialog;
            MaximizeBox=false;StartPosition=FormStartPosition.CenterScreen;AutoScaleMode=AutoScaleMode.Dpi;
            var heading=new Label{Text="查哥工具箱 1.5.0",Font=new Font(Font.FontFamily,19,FontStyle.Bold),ForeColor=Color.FromArgb(25,106,75),AutoSize=true,Location=new Point(22,16)};
            var features=new Label{Text="合并与拆分　·　工作表导航　·　文件清单与批量创建",AutoSize=true,Location=new Point(24,66)};
            status.SetBounds(24,108,430,76);
            status.Text="请先保存并关闭 Excel。本程序会为当前 Windows 用户安装工具箱。";
            install.Text="安装";install.SetBounds(267,188,90,32);
            cancel.Text="取消";cancel.SetBounds(365,188,90,32);
            Controls.AddRange(new Control[]{heading,features,status,install,cancel});
            install.Click+=(s,e)=>StartInstall();cancel.Click+=(s,e)=>Close();AcceptButton=install;CancelButton=cancel;
            FormClosing+=(s,e)=>{if(running)e.Cancel=true;};
        }
        [DllImport("msi.dll",CharSet=CharSet.Unicode)]
        static extern int MsiQueryProductState(string product);
        static string FindExcel() {
            foreach(var hive in new[]{RegistryHive.CurrentUser,RegistryHive.LocalMachine})
            foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32}) {
                using(var root=RegistryKey.OpenBaseKey(hive,view))
                using(var key=root.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\excel.exe")) {
                    string value=key==null?null:key.GetValue(null) as string;
                    if(value!=null && File.Exists(value.Trim('"')))return value.Trim('"');
                }
            }
            throw new InvalidOperationException("未检测到 Windows 桌面版 Microsoft Excel。请先安装 Excel，再重新运行本程序。");
        }
        static string Architecture(string exe) {
            using(var file=File.Open(exe,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
            using(var reader=new BinaryReader(file)){
                file.Position=0x3c;file.Position=reader.ReadInt32();
                if(reader.ReadUInt32()!=0x4550)throw new IOException("无法识别 Excel 程序。");
                int machine=reader.ReadUInt16();if(machine==0x8664)return "x64";if(machine==0x14c)return "x86";
            }
            throw new InvalidOperationException("当前安装包支持 x64 和 x86 桌面版 Excel。");
        }
        void StartInstall() {
            if(complete){Close();return;}
            try {
                string arch=Architecture(FindExcel());
                if(Process.GetProcessesByName("EXCEL").Any(p=>p.SessionId==Process.GetCurrentProcess().SessionId)){
                    status.Text="Excel 仍在运行。请保存并关闭所有 Excel 窗口，再点击“重新检测”。";install.Text="重新检测";return;
                }
                running=true;install.Enabled=false;cancel.Enabled=false;status.Text="正在安装 Excel 工具箱…";
                var worker=new BackgroundWorker();
                worker.DoWork+=(s,e)=>InstallPackage(arch);
                worker.RunWorkerCompleted+=(s,e)=>{
                    running=false;install.Enabled=true;
                    if(e.Error!=null){status.Text=e.Error.Message;cancel.Enabled=true;install.Text="重试";return;}
                    complete=true;status.Text="安装完成。打开 Excel，在顶部点击「查哥工具箱」。";install.Text="完成";cancel.Visible=false;install.Focus();
                };
                worker.RunWorkerAsync();
            }catch(Exception e){running=false;status.Text=e.Message;install.Enabled=true;cancel.Enabled=true;}
        }
        static void InstallPackage(string arch) {
            // Isolate simultaneous runs and retain only a failure log if Windows Installer rejects the package.
            string dir=Path.Combine(Path.GetTempPath(),"ChageSetup-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            string package=Path.Combine(dir,"Toolbox.msi"),log=Path.Combine(dir,"install.log");
            bool success=false;
            try {
                using(var payload=Assembly.GetExecutingAssembly().GetManifestResourceStream(arch+".msi"))
                using(var file=new FileStream(package,FileMode.CreateNew,FileAccess.Write,FileShare.None))payload.CopyTo(file);
                string code=arch=="x64"?"{2B13FE98-BAA8-5BD5-B89E-2E7E40B22806}":"{819B2CE2-5057-5719-9425-B6A2BDC141AD}";
                string args="/i \""+package+"\" /qn /norestart /L*v \""+log+"\"";
                if(MsiQueryProductState(code)==5)args+=" REINSTALL=ALL REINSTALLMODE=amus";
                var start=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,"msiexec.exe"),args){UseShellExecute=false,CreateNoWindow=true};
                using(var process=Process.Start(start)) {
                    process.WaitForExit();int rc=process.ExitCode;
                    if(rc!=0 && rc!=3010)throw new InvalidOperationException((rc==1625?"单位策略限制此安装，请联系 IT。":rc==1618?"另一个安装程序正在运行，稍后可重试。":"安装未完成，Windows Installer 错误 "+rc+"。")+"\n日志："+log);
                }
                success=true;
            }finally{
                if(File.Exists(package))File.Delete(package);
                if(success){if(File.Exists(log))File.Delete(log);Directory.Delete(dir);}
            }
        }
        [STAThread] static void Main(){Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);Application.Run(new SetupForm());}
    }
}

