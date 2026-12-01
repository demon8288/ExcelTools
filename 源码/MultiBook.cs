using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Chage {
    public sealed class BatchResult {
        public Excel.Workbook Book;
        public int Books, Sheets, Rows, Empty;
    }

    public static partial class Operations {
        static Excel.Workbook OpenInput(Excel.Application app,string path) {
            var security=app.AutomationSecurity;
            try {
                app.AutomationSecurity=Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                return app.Workbooks.Open(path,UpdateLinks:0,ReadOnly:true,IgnoreReadOnlyRecommended:true,
                    Notify:false,AddToMru:false);
            }finally{app.AutomationSecurity=security;}
        }

        static bool SameFile(string excelPath,string localPath) {
            if(String.Equals(excelPath,localPath,StringComparison.OrdinalIgnoreCase))return true;
            Uri remote;
            if(!Uri.TryCreate(excelPath,UriKind.Absolute,out remote) || remote.Scheme!=Uri.UriSchemeHttps)return false;
            using(var providers=Registry.CurrentUser.OpenSubKey(@"Software\SyncEngines\Providers\OneDrive")) {
                if(providers!=null)foreach(var id in providers.GetSubKeyNames())using(var provider=providers.OpenSubKey(id)) {
                    if(provider!=null && MappedPath(remote,localPath,provider.GetValue("UrlNamespace") as string,provider.GetValue("MountPoint") as string))return true;
                }
            }
            using(var personal=Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\OneDrive\Accounts\Personal")) {
                return personal!=null && personal.GetValue("cid")!=null &&
                    MappedPath(remote,localPath,"https://d.docs.live.net/"+personal.GetValue("cid"),personal.GetValue("UserFolder") as string);
            }
        }
        static bool MappedPath(Uri remote,string path,string url,string root) {
            Uri prefix;
            if(String.IsNullOrEmpty(root) || String.IsNullOrEmpty(url) || !Uri.TryCreate(url.TrimEnd('/')+"/",UriKind.Absolute,out prefix))return false;
            if(!remote.AbsoluteUri.StartsWith(prefix.AbsoluteUri,StringComparison.OrdinalIgnoreCase))return false;
            string relative=Uri.UnescapeDataString(remote.AbsoluteUri.Substring(prefix.AbsoluteUri.Length)).Replace('/','\\');
            return String.Equals(Path.GetFullPath(Path.Combine(root,relative)),path,StringComparison.OrdinalIgnoreCase);
        }
        static void VisitInput(Excel.Application app,string path,Action<Excel.Workbook,bool> visit) {
            var existing=app.Workbooks.Cast<Excel.Workbook>().FirstOrDefault(b=>
                String.Equals(b.Name,Path.GetFileName(path),StringComparison.OrdinalIgnoreCase));
            if(existing!=null) {
                if(!SameFile(existing.FullName,path))
                    throw new InvalidOperationException("Excel 中另有同名文件已打开。请先保存并关闭该文件后重试。");
                bool dirty=!existing.Saved;
                try{visit(existing,false);}finally{if(dirty && existing.Saved)existing.Saved=false;}
                return;
            }
            var input=OpenInput(app,path);
            try{visit(input,true);}finally{input.Close(false);}
        }

        static Excel.Worksheet[] NormalSheets(Excel.Workbook book) {
            return book.Worksheets.Cast<Excel.Worksheet>().Where(s=>s.Type==Excel.XlSheetType.xlWorksheet).ToArray();
        }

        // A complete group copy keeps same-book formula references local, even when Excel renames duplicates.
        // Excel skips hidden sheets during a group copy. Only expose them in a disposable source.
        static void CopyGroup(Excel.Application app,Excel.Workbook input,bool owned,Excel.Worksheet anchor) {
            var tabs=NormalSheets(input);
            if(tabs.Length==0)return;
            var visibility=tabs.Select(t=>t.Visible).ToArray();
            bool hidden=visibility.Any(v=>v!=Excel.XlSheetVisibility.xlSheetVisible);
            if(hidden && input.ProtectStructure)throw new InvalidOperationException("工作簿结构受保护，无法完整复制隐藏表。请在副本中解除结构保护后重试。");
            bool hasCode=input.HasVBProject;
            Excel.Workbook work=input, privateBook=null;
            string snapshot=null, stripped=null;
            try {
                if((!owned && hidden) || hasCode) {
                    snapshot=Path.Combine(Path.GetTempPath(),"Chage-"+Guid.NewGuid().ToString("N")+Path.GetExtension(input.Name));
                    input.SaveCopyAs(snapshot);
                    work=privateBook=OpenInput(app,snapshot);
                }
                if(hasCode) {
                    stripped=Path.Combine(Path.GetTempPath(),"Chage-"+Guid.NewGuid().ToString("N")+".xlsx");
                    bool alerts=app.DisplayAlerts;
                    try{app.DisplayAlerts=false;work.SaveAs(stripped,Excel.XlFileFormat.xlOpenXMLWorkbook,AddToMru:false);}
                    finally{app.DisplayAlerts=alerts;}
                    privateBook.Close(false);privateBook=null;
                    work=privateBook=OpenInput(app,stripped);
                    if(work.HasVBProject)throw new InvalidOperationException("无法生成不含 VBA 的工作表副本。");
                }
                tabs=NormalSheets(work);
                if(hidden)foreach(var tab in tabs)tab.Visible=Excel.XlSheetVisibility.xlSheetVisible;
                var dest=(Excel.Workbook)anchor.Parent;
                int before=anchor.Index;
                if(tabs.Length==1)tabs[0].Copy(Before:anchor);
                else {
                    dynamic sheets=work.Worksheets;
                    object indices=tabs.Select(t=>(object)t.Name).ToArray();
                    Excel.Sheets group=sheets[indices];group.Copy(Before:anchor);
                }
                if(anchor.Index-before!=tabs.Length)throw new InvalidOperationException("Excel 返回的复制张数与源文件不一致。");
                for(int i=0;i<tabs.Length;i++)
                    if(visibility[i]!=Excel.XlSheetVisibility.xlSheetVisible)
                        ((Excel.Worksheet)dest.Worksheets[before+i]).Visible=visibility[i];
            }finally{
                if(privateBook!=null)privateBook.Close(false);
                if(snapshot!=null && File.Exists(snapshot))File.Delete(snapshot);
                if(stripped!=null && File.Exists(stripped))File.Delete(stripped);
            }
        }

        static string SourceTitle(string title,List<string> fields) {
            string name=title;
            for(int i=2;fields.Contains(name,StringComparer.OrdinalIgnoreCase);i++)name=title+" ("+i+")";
            return name;
        }

        public static BatchResult MergeFiles(Excel.Application app,string[] files,bool keepSheets,int header) {
            string[] paths=files.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            if(paths.Length==0)throw new InvalidOperationException("请先选择工作簿。");
            var sameNames=new HashSet<string>(paths.GroupBy(p=>Path.GetFileName(p),StringComparer.OrdinalIgnoreCase)
                .Where(g=>g.Count()>1).Select(g=>g.Key),StringComparer.OrdinalIgnoreCase);
            var result=new BatchResult();
            var fields=new List<string>();
            var fieldNames=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var original=app.ActiveWorkbook;
            bool events=app.EnableEvents,update=app.ScreenUpdating;
            var book=app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
            var output=(Excel.Worksheet)book.Worksheets[1];
            bool? date1904=null;
            try {
                app.EnableEvents=false;app.ScreenUpdating=false;
                output.Name=keepSheets?"Tmp"+Guid.NewGuid().ToString("N").Substring(0,20):"汇总明细";
                foreach(string path in paths) {
                    string name=Path.GetFileName(path);
                    string label=sameNames.Contains(name)?path:name;
                    try{
                        VisitInput(app,path,(input,owned)=>{
                            var tabs=NormalSheets(input);
                            result.Books++;
                            if(tabs.Length==0)return;
                            bool system=Convert.ToBoolean(input.Date1904);
                            if(date1904==null){date1904=system;book.Date1904=system;}
                            if(keepSheets){
                                if(date1904!=system)throw new InvalidOperationException("文件混用了 1900 和 1904 日期系统。请先统一源文件的日期系统，再保留原表合并。");
                                CopyGroup(app,input,owned,output);result.Sheets+=tabs.Length;return;
                            }
                            foreach(var tab in tabs){
                                result.Sheets++;
                                try {
                                    var range=Records.ForMerge(tab,header,true);
                                    if(range==null){result.Empty++;continue;}
                                    var data=Records.Read(range);
                                    foreach(var h in data.Headers)if(fieldNames.Add(h))fields.Add(h);
                                    if(fields.Count>16382)throw new InvalidOperationException("合并后的字段超出 Excel 列数上限。");
                                    if(data.Rows.Count>1048575-result.Rows)throw new InvalidOperationException("合并后的明细超出 Excel 行数上限。");
                                    if(date1904!=system)NormalizeDates(range,data,date1904.Value);
                                    var columns=data.Headers.Select((h,i)=>new{h,i}).ToDictionary(p=>p.h,p=>p.i,StringComparer.OrdinalIgnoreCase);
                                    int[] map=fields.Select(h=>columns.ContainsKey(h)?columns[h]:-1).ToArray();
                                    int start=result.Rows+2;
                                    if(data.Rows.Count>0){
                                        Write(output,start,data,data.Rows,map,false,3);
                                        output.Cells[start,1].Resize[data.Rows.Count,1].Value2=Literal(label);
                                        output.Cells[start,2].Resize[data.Rows.Count,1].Value2=Literal(tab.Name);
                                        result.Rows+=data.Rows.Count;
                                    }
                                }catch(Exception e){throw new InvalidOperationException("工作表「"+tab.Name+"」："+e.Message,e);}
                            }
                        });
                    }catch(Exception e){throw new InvalidOperationException(path+"\n"+e.Message,e);}
                }
                if(result.Sheets==0)throw new InvalidOperationException("所选文件中没有普通工作表。");
                if(keepSheets){
                    var copies=NormalSheets(book).Where(t=>t.Name!=output.Name).ToArray();
                    var first=copies.FirstOrDefault(t=>t.Visible==Excel.XlSheetVisibility.xlSheetVisible)??copies[0];
                    first.Visible=Excel.XlSheetVisibility.xlSheetVisible;
                    bool alerts=app.DisplayAlerts;
                    try{app.DisplayAlerts=false;output.Delete();}finally{app.DisplayAlerts=alerts;}
                    book.Activate();((Excel._Worksheet)first).Activate();
                }else {
                    if(fields.Count==0)throw new InvalidOperationException("所选表头行及以下全部为空。");
                    Header(output,new[]{SourceTitle("来源工作簿",fields),SourceTitle("来源工作表",fields)}.Concat(fields).ToArray());
                    Fit(output);book.Activate();
                }
                result.Book=book;return result;
            }catch{
                book.Close(false);if(original!=null)original.Activate();throw;
            }finally{app.ScreenUpdating=update;app.EnableEvents=events;}
        }

        static void NormalizeDates(Excel.Range range,Records data,bool target1904) {
            // Excel.Value distinguishes formatted dates from ordinary numeric measures.
            var typed=range.Value[Excel.XlRangeValueDataType.xlRangeValueDefault] as object[,];
            if(typed==null)return;
            foreach(int row in data.Rows)for(int c=1;c<=data.Headers.Length;c++){
                if(!(typed[row,c] is DateTime) || !(data.Values[row,c] is double))continue;
                string format=System.Text.RegularExpressions.Regex.Replace(data.Format(row,c-1),
                    @"\\.|""[^""]*""|\[[^\]]*\]","").ToLowerInvariant();
                bool calendar=format.Contains("y") || format.Contains("d") ||
                    (format.Contains("m") && !format.Contains("h") && !format.Contains("s"));
                if(calendar)data.Values[row,c]=(double)data.Values[row,c]+(target1904?-1462:1462);
            }
        }
    }
}

