using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using X=Microsoft.Office.Interop.Excel;
using Chage;

internal static class VerifyBatch {
    static void Check(bool value,string message){if(!value)throw new Exception(message);Console.WriteLine("OK "+message);}
    static X.Worksheet Sheet(X.Workbook b,int i){return (X.Worksheet)b.Worksheets[i];}
    static string Hash(string path){
        using(var h=System.Security.Cryptography.SHA256.Create())
        using(var f=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))return BitConverter.ToString(h.ComputeHash(f));
    }
    public static void Run(X.Application app,X.Workbook first,string firstPath,string folder){
        string dir=Path.Combine(Path.GetFullPath(folder),"多簿-"+Guid.NewGuid().ToString("N").Substring(0,8));Directory.CreateDirectory(dir);
        string path=Path.Combine(dir,"部门月报.xlsx");
        var second=app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try{
            var main=Sheet(second,1);main.Name="九月培训";
            main.Range["A1:C2"].Value2=new object[,]{{"部门","工号","备注"},{"培训部",9,"已签"}};
            main.Range["B2"].NumberFormat="00000";
            var hidden=(X.Worksheet)second.Worksheets.Add(After:main);hidden.Name="归档";
            hidden.Range["A1:B2"].Value2=new object[,]{{"部门","工号"},{"档案部",7}};
            hidden.Range["B2"].Formula="='九月培训'!B2+1"; hidden.Visible=X.XlSheetVisibility.xlSheetVeryHidden;
            var blank=(X.Worksheet)second.Worksheets.Add(After:hidden);blank.Name="空表";
            second.SaveAs(path,X.XlFileFormat.xlOpenXMLWorkbook);
        }finally{second.Close(false);}
        string hash=Hash(path);string[] paths={firstPath,path};int opened=app.Workbooks.Count;
        var keep=Operations.MergeFiles(app,paths,true,1);
        try{
            Check(keep.Books==2 && keep.Sheets==5 && keep.Book.Worksheets.Count==5,"two workbooks -> five tabs including blank and very hidden");
            var hidden=(X.Worksheet)keep.Book.Worksheets["归档"];
            var duplicate=keep.Book.Worksheets.Cast<X.Worksheet>().Single(s=>s.Name.StartsWith("九月培训") && s.Name!="九月培训");
            Check(hidden.Visible==X.XlSheetVisibility.xlSheetVeryHidden && ((string)hidden.Range["B2"].Formula).Contains(duplicate.Name) && !((string)hidden.Range["B2"].Formula).Contains("["),"hidden tab and internal formula remapped to duplicate tab");
            Check((string)duplicate.Range["B2"].Text=="00009" && (double)hidden.Range["B2"].Value2==10,"sheet format and formula result");
        }finally{keep.Book.Close(false);}
        var flat=Operations.MergeFiles(app,paths,false,1);
        try{
            var ws=Sheet(flat.Book,1);
            Check(flat.Book.Worksheets.Count==1 && flat.Rows==10 && flat.Empty==1,"two workbooks -> one sheet / ten rows / one empty sheet");
            Check((string)ws.Range["A10"].Value2=="部门月报.xlsx" && (string)ws.Range["B11"].Value2=="归档" && (string)ws.Range["C10"].Text=="00009","file and sheet provenance, reordered fields and leading zeros");
            Check((string)ws.Range["I10"].Value2=="已签" && ws.Range["I2"].Value2==null && ws.Range["D10"].Value2==null,"union of headers with absent fields blank");
        }finally{flat.Book.Close(false);}
        Check(Hash(path)==hash && app.Workbooks.Count==opened,"sources unmodified and original open book retained");

        var already=app.Workbooks.Open(path);
        try{
            // Keep the fixture dirty deterministically even in a OneDrive folder with AutoSave.
            try{((dynamic)already).AutoSaveOn=false;}catch(System.Runtime.InteropServices.COMException){}
            var live=(X.Worksheet)already.Worksheets["九月培训"];live.Range["C2"].Value2="未保存修改";
            bool savedBefore=already.Saved;
            var copy=Operations.MergeFiles(app,new[]{path},true,1);
            try{
                Check((string)((X.Worksheet)copy.Book.Worksheets["九月培训"]).Range["C2"].Value2=="未保存修改","live unsaved value copied");
                Check(savedBefore==already.Saved,"source Saved state retained");
                Check(((X.Worksheet)already.Worksheets["归档"]).Visible==X.XlSheetVisibility.xlSheetVeryHidden,"open source remains very hidden");
            }finally{copy.Book.Close(false);}
            live.Range["B1"].Value2="部门";bool failed=false;
            try{Operations.MergeFiles(app,paths,false,1);}catch(InvalidOperationException e){failed=e.Message.Contains("部门月报") && e.Message.Contains("九月培训");}
            Check(failed && app.Workbooks.Count==opened+1,"malformed headers identify source, roll back output and retain open workbooks");
        }finally{already.Close(false);}

        var formType=typeof(Operations).Assembly.GetType("Chage.MergeForm");
        using(var form=(Form)Activator.CreateInstance(formType,new object[]{first})){
            var panel=(TableLayoutPanel)form.Controls[0];
            var list=panel.Controls.OfType<CheckedListBox>().Single();
            var buttons=panel.Controls.OfType<FlowLayoutPanel>().SelectMany(x=>x.Controls.OfType<Button>()).ToArray();
            form.Show();buttons.Single(b=>b.Text=="全不选").PerformClick();
            Check(list.CheckedItems.Count==0 && !((Button)form.AcceptButton).Enabled,"clear-all disables merge");
            buttons.Single(b=>b.Text=="全选").PerformClick();Check(list.CheckedItems.Count==2,"select all current sheets");
            list.SetItemChecked(0,false);
            var chosen=(string[])formType.GetProperty("Names").GetValue(form,null);
            var partial=Operations.Merge(app,chosen.Select(n=>Records.Read(Records.ForMerge((X.Worksheet)first.Worksheets[n],1))).ToArray());
            try{Check(chosen.Length==1 && (string)Sheet(partial,1).Range["G2"].Value2=="十月培训" && Records.Read(Sheet(partial,1).UsedRange).Rows.Count==4,"only selected month merged");}finally{partial.Close(false);}
        }
    }
}

