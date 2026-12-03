using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Chage;
using X = Microsoft.Office.Interop.Excel;

internal static class VerifyNames {
    static void Check(bool result,string label) {
        if (!result) throw new Exception(label);
        Console.WriteLine("OK "+label);
    }
    static void Invalid(Action action, params string[] addresses) {
        try { action(); }
        catch (BatchNameErrors ex) {
            Check(addresses.All(a=>ex.Message.Contains(a)), "invalid names reported at "+String.Join(", ",addresses));
            return;
        }
        throw new Exception("Expected invalid names");
    }
    public static void Run(X.Application app,string folder) {
        string dir=Path.Combine(folder,"批量命名-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        string sub=Directory.CreateDirectory(Path.Combine(dir,"子目录")).FullName;
        File.WriteAllText(Path.Combine(sub,"仅子层.txt"),"");
        var empty=Operations.ListFileNames(app,dir);
        try { Check(((X.Worksheet)empty.Worksheets[1]).UsedRange.Rows.Count==1,"empty folder exports two headings only"); }
        finally { empty.Close(false); }
        string[] examples={"培训.12月.PDF","README","00123.xlsx","=1+1.txt",".env","隐藏文档.docx","'备注.csv"};
        foreach (string file in examples) File.WriteAllText(Path.Combine(dir,file),"sample");
        File.SetAttributes(Path.Combine(dir,"隐藏文档.docx"),FileAttributes.Hidden);
        var list=Operations.ListFileNames(app,dir);
        try {
            var page=(X.Worksheet)list.Worksheets[1];
            Check(page.UsedRange.Rows.Count==8 && page.UsedRange.Columns.Count==2 &&
                (string)page.Range["A1"].Value2=="文件名" && (string)page.Range["B1"].Value2=="后缀名","two-column file list excludes subfolders");
            var items=new Dictionary<string,string>();
            for (int i=2;i<=8;i++) {
                X.Range first=page.Cells[i,1];
                Check(!(bool)first.HasFormula,"filename is literal text");
                items.Add((string)first.Value2,Convert.ToString((object)page.Cells[i,2].Value2));
            }
            Check(items["培训.12月"]==".PDF" && items["README"]=="" && items["00123"]==".xlsx" &&
                items["=1+1"]==".txt" && items[".env"]=="" && items["隐藏文档"]==".docx" && items["'备注"]==".csv",
                "multi-dot, leading zeros, hidden, dotfile, quote and extensionless names");
        } finally { list.Close(false); }
        var book=app.Workbooks.Add(X.XlWBATemplate.xlWBATWorksheet);
        try {
            var names=(X.Worksheet)book.Worksheets[1];
            names.Name="名单";
            names.Range["A1"].Value2="人事部";
            names.Range["A2"].Value2=7;
            names.Range["A2"].NumberFormat="000";
            names.Range["B2"].Formula="=\"市场\"&\"部\"";
            names.Range["B3"].Formula="=\"\"";
            var selection=app.Union(names.Range["A1:A3"],names.Range["B2:B3"]);
            Check(Operations.CreateNamedBooks(selection,sub)==3,"three workbooks from non-contiguous selection with blanks");
            foreach(string n in new[]{"人事部","007","市场部"}) {
                var opened=app.Workbooks.Open(Path.Combine(sub,n+".xlsx"),ReadOnly:true);
                try { Check(opened.FileFormat==X.XlFileFormat.xlOpenXMLWorkbook && opened.Sheets.Count==1 &&
                    ((X.Worksheet)opened.Sheets[1]).Range["A1"].Value2==null,"valid blank xlsx "+n); } finally { opened.Close(false); }
            }
            Check(Operations.CreateNamedSheets(selection)==3 && book.Sheets.Count==4 &&
                ((X.Worksheet)book.Worksheets[2]).Name=="人事部" && ((X.Worksheet)book.Worksheets[3]).Name=="007" &&
                ((X.Worksheet)book.Worksheets[4]).Name=="市场部","ordered sheet names and formula results");
            names.Range["D1:D6"].Value2=new object[,]{{"可用"},{"人事部"},{"非法/部门"},{"AUX"},{"new"},{"NEW.xlsx"}};
            Invalid(()=>Operations.CreateNamedBooks(names.Range["D1:D6"],sub),"D2","D3","D4","D6");
            Check(!File.Exists(Path.Combine(sub,"可用.xlsx")) && Directory.GetFiles(sub,"*.xlsx").Length==3,"invalid batch creates no files, originals preserved");
            names.Range["D4"].Value2=new string('长',32);
            names.Range["D6"].Value2="NeW";
            names.Range["D7"].Formula="=1/0";
            Invalid(()=>Operations.CreateNamedSheets(names.Range["D1:D7"]),"D2","D3","D4","D6","D7");
            Check(book.Sheets.Count==4,"invalid batch creates no tabs");
            names.Range["F100"].Value2="季度.xlsx";
            Check(Operations.CreateNamedBooks(names.Range["F:F"],sub)==1 && File.Exists(Path.Combine(sub,"季度.xlsx")),"sparse full-column input and xlsx suffix once");
            book.Protect("test",Structure:true);
            bool stopped=false;
            try { Operations.CreateNamedSheets(names.Range["D1"]); } catch(InvalidOperationException){stopped=true;}
            Check(stopped && book.Sheets.Count==4,"protected structure stops cleanly");
        } finally { book.Close(false); }
    }
}
