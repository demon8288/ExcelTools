using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Chage;
using Excel = Microsoft.Office.Interop.Excel;

internal static class VerifyAiGrid {
    static void Check(bool ok, string title) {
        if (!ok) throw new Exception(title);
        Console.WriteLine("OK " + title);
    }
    static void Reject(Action attempt, string title) {
        try { attempt(); }
        catch (InvalidOperationException) { Console.WriteLine("OK " + title); return; }
        throw new Exception(title);
    }
    static AiGridPlan Plan(string instruction, string sources, string targets, string layout, string selected = null) {
        string json = "{\"action\":\"write\",\"sources\":" + sources + ",\"targets\":" + targets + ",\"layout\":\"" + layout + "\"}";
        return AiWriteRequest.FromAnswer(instruction, null, AiWriteRequest.References(instruction), json, "Test", selected).Grid;
    }
    static readonly Func<string, bool> NoPrompt = s => { throw new Exception("意外的覆盖确认"); };

    internal static void Run(Excel.Application app) {
        const string instruction = "按 A2:B4 的数据逐行填入 D2:E4";
        var rowPlan = Plan(instruction, "[\"A2:B4\"]", "[\"D2:E4\"]", "rows");
        Reject(() => Plan(instruction, "[\"A2:B4\"]", "[\"D2:E5\"]", "rows"), "拒绝扩大指令的目标范围");
        Reject(() => Plan("读取 A2，将值写到 B2", "[\"A2\"]", "[\"selection\"]", "rows", "G2"), "拒绝把输入选区冒充目标");
        Reject(() => Plan("把 Other!A2 的结果写入 B2", "[\"A2\"]", "[\"B2\"]", "block"), "拒绝借用其他表的同名地址");
        Reject(() => Plan("从 A2:C4 提取信息，写入 H2", "[\"H2\"]", "[\"A2:C4\"]", "block"),
            "拒绝把输入与指令明说的目标对调");
        Check(!AiWriteRequest.StartsAt("从 A2:A4 汇总到 H2", "H2") && AiWriteRequest.StartsAt("从 H2 开始往下填", "H2"),
            "扩展起点必须指向实际目标");
        var targets = new[] { "D2", "E2" };
        var sources = new HashSet<string> { "A2", "B2" };
        Reject(() => AiGridResult.Read("[[\"D2\",1],[\"G7\",2]]", targets, sources, new string[0]), "拒绝越界结果");
        Reject(() => AiGridResult.Read("[[\"D2\",1],[\"D2\",2]]", targets, sources, new string[0]), "拒绝重复目标");
        Reject(() => AiGridResult.Read("[[\"D2\",1]]", targets, sources, new string[0]), "拒绝缺失目标");
        Reject(() => AiGridResult.Read("[[\"D2\",{\"formula\":\"=SUM(A2:C2)\"}]]", new[]{"D2"}, sources, new string[0]),
            "公式的整段引用都须在输入范围内");

        var book = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
        try {
            var sheet = (Excel.Worksheet)book.Worksheets[1]; sheet.Name = "Test";
            var window = book.Windows[1];
            sheet.Range["A1:B4"].Value2 = new object[,] {{"ID","属性"},{"alpha",4},{"beta",6},{"gamma",8}};
            sheet.Rows[3].Hidden = true;
            var grid = new AiGridWrite(rowPlan, window, sheet, null, false);
            Check(grid.Count == 4, "同一源行的两列结果保留筛选间隔");
            var output = AiGridResult.Read("[[\"D2\",\"0017\"],[\"E2\",{\"formula\":\"=SUM(B2,B4)\"}],[\"D4\",\"=1+1\"],[\"E4\",true]]",
                new[]{"D2","E2","D4","E4"}, new HashSet<string>{"B2","B4"}, new string[0]);
            grid.Apply(output, NoPrompt, CancellationToken.None);
            Check(Object.Equals(sheet.Range["D2"].Value2,"0017") && Object.Equals(sheet.Range["D4"].Value2,"=1+1") &&
                Object.Equals(sheet.Range["D4"].HasFormula,false) && Object.Equals(sheet.Range["E2"].Value2,12d) &&
                Object.Equals(sheet.Range["E4"].Value2,true) && sheet.Range["D3"].Value2 == null, "保留前导零、等号文本、布尔值和公式类型");
            var fill = Plan("将两个标题填到选区", "[]", "[\"selection\"]", "block", "G2:H2");
            sheet.Range["G2"].Value2 = "原值";
            var generate = new AiGridWrite(fill,window,sheet,sheet.Range["G2:H2"],false);
            var pair = AiGridResult.Read("[[\"G2\",\"改写\"],[\"H2\",5]]", new[]{"G2","H2"}, new HashSet<string>(), new string[0]);
            bool asked = false;
            generate.Apply(pair, message => { asked = true; return false; }, CancellationToken.None);
            Check(asked && Object.Equals(sheet.Range["G2"].Value2,"原值") && Object.Equals(sheet.Range["H2"].Value2,5d),
                "拒绝覆盖后仍可填入空白格");

            grid = new AiGridWrite(rowPlan,window,sheet,null,false);
            sheet.Range["A2"].Value2 = "后续编辑";
            Reject(() => grid.Apply(output, NoPrompt, CancellationToken.None), "拒绝基于旧源数据的回答");
            grid = new AiGridWrite(rowPlan,window,sheet,null,false);
            sheet.Range["D2"].Value2 = "手工修改";
            Reject(() => grid.Apply(output, NoPrompt, CancellationToken.None), "保留等待期间的目标编辑");
            grid = new AiGridWrite(rowPlan,window,sheet,null,false);
            sheet.Rows[3].Hidden = false;
            Reject(() => grid.Apply(output, NoPrompt, CancellationToken.None), "筛选状态变化后不写入");
            grid = new AiGridWrite(rowPlan,window,sheet,null,false);
            var other = (Excel.Worksheet)book.Worksheets.Add(After:sheet);
            Reject(() => grid.Apply(output, NoPrompt, CancellationToken.None), "切表后不写到同地址的另一张表");
            sheet.Activate();
            var separate = Plan("读取 A2，写入选区", "[\"A2\"]", "[\"selection\"]", "block", "J2");
            var toSelection = new AiGridWrite(separate,window,sheet,sheet.Range["J2"],false);
            Check(toSelection.SourceAddress.EndsWith("!A2") && toSelection.Destination.EndsWith("!J2"), "允许显式输入与目标选区分开");
            var native = Plan("在 J4 和 M4 各填一项", "[]", "[\"J4\",\"M4\"]", "block");
            var typed = AiGridResult.Read("[[\"J4\",0.25],[\"M4\",{\"date\":\"2026-04-25\"}]]", new[]{"J4","M4"}, new HashSet<string>(), new string[0]);
            sheet.Range["M4:N4"].Merge();
            var multi = new AiGridWrite(native,window,sheet,null,false);
            Reject(() => multi.Apply(typed,NoPrompt,CancellationToken.None), "检查全部离散目标再动笔");
            Check(sheet.Range["J4"].Value2 == null, "后段不可写时第一格也不修改");
            sheet.Range["M4:N4"].UnMerge();
            multi = new AiGridWrite(native,window,sheet,null,false);
            multi.Apply(typed, NoPrompt,CancellationToken.None);
            Check(Object.Equals(sheet.Range["J4"].Value2,0.25) && Object.Equals(sheet.Range["M4"].Value2,new DateTime(2026,4,25).ToOADate()),
                "分散目标分别写入数字和 Excel 日期");
            var rollback = AiGridResult.Read("[[\"J4\",0],[\"M4\",{\"formula\":\"=1/0\"}]]",new[]{"J4","M4"},new HashSet<string>(),new string[0]);
            multi = new AiGridWrite(native,window,sheet,null,false);
            Reject(() => multi.Apply(rollback,s=>true,CancellationToken.None),"Excel 返回计算错误时还原全部写入");
            Check(Object.Equals(sheet.Range["J4"].Value2,0.25) && Object.Equals(sheet.Range["M4"].Value2,new DateTime(2026,4,25).ToOADate()),
                "还原原数值及日期");
        } finally { book.Close(false); }
    }
}
