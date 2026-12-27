using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using X=Microsoft.Office.Interop.Excel;
using Chage;
class Verify {
    static void Check(bool ok,string test){if(!ok)throw new Exception(test);Console.WriteLine("OK "+test);}
    [STAThread] static int Main(string[] args){
        X.Application app=null; X.Workbook source=null, merged=null, tabs=null;
        try{
            if (args.Length >= 1 && (args[0] == "--data-tools" || args[0] == "--color-stats")) {
                VerifyDataTools.Run(args.Length > 1 ? args[1] : null, args[0] == "--color-stats");
                return 0;
            }
            if (args.Length == 1 && args[0] == "--ai") { VerifyAi.Run(); return 0; }
            if (args.Length == 1 && args[0] == "--ai-fill") { VerifyAi.Fill(); return 0; }
            if (args.Length == 1 && args[0] == "--ai-calc") { VerifyAi.Calculations(); return 0; }
            if (args.Length == 1 && args[0] == "--ai-platforms") { VerifyAi.Platforms(); return 0; }
            if (args.Length == 1 && args[0] == "--ai-live") { return VerifyAi.Live(); }
            if (args.Length == 1 && args[0] == "--updates-excel") { VerifyUpdates.ExcelExit(); return 0; }
            if (args.Length == 1 && (args[0] == "--updates" || args[0] == "--updates-live")) {
                VerifyUpdates.Run(args[0] == "--updates-live");
                return 0;
            }
            app=new X.Application();app.DisplayAlerts=false;
            if (args.Length == 1 && args[0] == "--merge-vertical") { VerifyVerticalMerge.Run(app); return 0; }
            if (args.Length == 1 && args[0] == "--merge-into-one") { VerifyMergeIntoOne.Run(app); return 0; }
            if (args.Length >= 1 && args[0] == "--split-lines") { VerifySplitLines.Run(app, args.Length > 1 ? args[1] : null); return 0; }
            if (args.Length >= 1 && args[0] == "--unmerge-fill") { VerifyUnmergeFill.Run(app, args.Length > 1 ? args[1] : null); return 0; }
            if (args.Length == 1 && (args[0] == "--paste-visible" || args[0] == "--paste-visible-copy")) {
                VerifyVisiblePaste.Run(app, args[0] == "--paste-visible-copy"); return 0;
            }
            if (args.Length == 1 && args[0] == "--ai-grid") { VerifyAiGrid.Run(app); return 0; }
            if (args.Length == 1 && args[0] == "--remove-hyperlinks") { VerifyHyperlinks.Run(app); return 0; }
            if (args.Length == 1 && args[0] == "--release-sheets") { VerifySheetTools.RunRelease(app); return 0; }
            if (args.Length==2 && args[0]=="--view") { VerifyView.Run(app,Path.GetFullPath(args[1])); return 0; }
            source=app.Workbooks.Open(Path.GetFullPath(args[0]),ReadOnly:true);
            var src=source.Worksheets.Cast<X.Worksheet>().Select(w=>Records.Read(Records.ForMerge(w,1))).ToArray();
            merged=Operations.Merge(app,src);
            var detail=(X.Worksheet)merged.Worksheets[1];
            var data=Records.Read(detail.UsedRange);
            Check(data.Rows.Count==8 && (string)detail.Cells[6,2].Value2=="苏晴","8 merged rows with reordered columns");
            Check((string)detail.Cells[2,1].Text=="00123" && (string)detail.Cells[6,7].Value2=="十月培训","display format and source column");
            Check((double)((X.Worksheet)merged.Worksheets[2]).Cells[4,2].Value2==8,"audit total");
            var groups=Operations.Groups(data,2,false);
            tabs=Operations.SplitSheets(app,data,groups);
            Check(tabs.Worksheets.Count==6 && groups.Select(g=>g.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count()==6,"6 unique sheets including blank and name collisions");
            int total=0;
            foreach(var g in groups){
                var t=Records.Read(((X.Worksheet)tabs.Worksheets[g.Name]).UsedRange);
                Check(t.Rows.Count==g.Rows.Count && t.Rows.All(r=>Object.Equals(t.Values[r,3],data.Values[g.Rows[0],3])),"sheet "+g.Name);total+=t.Rows.Count;
            }
            Check(total==8,"sheet split row conservation");
            var files=Operations.Groups(data,2,true);
            var result=Operations.SplitFiles(app,data,files,Path.GetFullPath(args[1]));
            Check(Directory.GetFiles(result,"*.xlsx").Length==6,"6 ordinary xlsx files");
            foreach(var f in files){
                var b=app.Workbooks.Open(Path.Combine(result,f.Name+".xlsx"),ReadOnly:true);
                try {
                    var t=Records.Read(((X.Worksheet)b.Worksheets[1]).UsedRange);
                    Check(b.Worksheets.Count==1 && t.Rows.Count==f.Rows.Count && t.Rows.All(r=>Object.Equals(t.Values[r,3],data.Values[f.Rows[0],3])),"isolated file "+f.Name);
                }finally{b.Close(false);}
            }
            VerifyBatch.Run(app,source,Path.GetFullPath(args[0]),args[1]);
            VerifySheetTools.Run(app,Path.GetFullPath(args[1]));
            VerifyNames.Run(app,Path.GetFullPath(args[1]));
            VerifyView.Run(app,Path.GetFullPath(args[1]));
            return 0;
        }catch(Exception e){Console.Error.WriteLine(e);return 1;}
        finally{if(tabs!=null)tabs.Close(false);if(merged!=null)merged.Close(false);if(source!=null)source.Close(false);if(app!=null)app.Quit();}
    }
}
