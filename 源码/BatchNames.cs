using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    public sealed class BatchNameErrors : InvalidOperationException {
        public BatchNameErrors(List<string> errors) : base(String.Join(Environment.NewLine, errors)) {}
    }

    public static partial class Operations {
        public static Excel.Workbook ListFileNames(Excel.Application app, string folder) {
            var files = Directory.GetFiles(folder, "*", SearchOption.TopDirectoryOnly);
            Array.Sort(files, StringComparer.OrdinalIgnoreCase);
            var book = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
            try {
                var page = (Excel.Worksheet)book.Worksheets[1];
                if (files.Length >= page.Rows.Count) throw new InvalidOperationException("文件数量超过一张工作表可容纳的行数。");
                page.Name = "文件清单";
                Header(page, new[]{"文件名","后缀名"});
                for (int start = 0; start < files.Length; start += 4096) {
                    int count = Math.Min(4096, files.Length-start);
                    var values = new object[count,2];
                    for (int i = 0; i < count; i++) {
                        string name = Path.GetFileName(files[start+i]);
                        int dot = name.LastIndexOf('.');
                        bool suffix = dot > 0 && dot < name.Length-1;
                        values[i,0] = Literal(suffix ? name.Substring(0,dot) : name);
                        values[i,1] = suffix ? Literal(name.Substring(dot)) : null;
                    }
                    Excel.Range block = page.Cells[start+2,1].Resize[count,2];
                    block.NumberFormat = "@";
                    block.Value2 = values;
                }
                Fit(page);
                return book;
            } catch { book.Close(false); throw; }
        }

        sealed class NamedCell {
            public string Address, Name;
        }

        static IEnumerable<Excel.Range> PopulatedCells(Excel.Range selection) {
            var seen = new HashSet<long>();
            foreach (Excel.Range area in selection.Areas) {
                Excel.Range end = area.Cells[area.Rows.Count,area.Columns.Count];
                var cell = area.Find("*", end, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart,
                    Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext, false, false, false);
                if (cell == null) continue;
                int firstRow = cell.Row, firstCol = cell.Column;
                do {
                    if (seen.Add(((long)cell.Row << 16) + cell.Column)) yield return cell;
                    cell = area.FindNext(cell);
                } while (cell != null && (cell.Row != firstRow || cell.Column != firstCol));
            }
        }

        static string CellName(Excel.Range cell) {
            object value = cell.Value2;
            if (value == null || value is string) return value as string;
            if (value is ErrorWrapper || value is int) throw new ArgumentException("单元格含 Excel 错误值。");
            if (value is double) {
                string format = Convert.ToString(cell.NumberFormat);
                if (format == "General") return Convert.ToString(value, System.Globalization.CultureInfo.CurrentCulture);
                return cell.Application.WorksheetFunction.Text(value, format);
            }
            return Convert.ToString(cell.Text);
        }

        static string WorkbookFileName(string name) {
            return name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ? name : name + ".xlsx";
        }

        static string InvalidName(string name, string folder) {
            if (name.Any(Char.IsControl)) return "含换行、制表符或其他控制字符。";
            if (folder == null) {
                if (name.Length > 31) return "工作表名称超过 31 个字符。";
                if (name.IndexOfAny(@"\/:?*[]".ToCharArray()) >= 0) return @"工作表名不能含 \ / : ? * [ ]。";
                if (name.StartsWith("'") || name.EndsWith("'")) return "工作表名首尾不能使用单引号。";
                if (String.Equals(name,"History",StringComparison.OrdinalIgnoreCase)) return "History 是 Excel 保留的工作表名。";
            } else {
                if (name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || name.IndexOfAny(new[]{'[',']'}) >= 0)
                    return @"Excel 工作簿文件名不能含 \ / : * ? "" < > | [ ]。";
                if (Regex.IsMatch(name, @"^(CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|COM[1-9¹²³]|LPT[1-9¹²³]) *(\.|$)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                    return "Windows 保留设备名不能用作文件名。";
                if (Path.GetFileNameWithoutExtension(name).Length == 0) return "扩展名前需要有文件名。";
                if (name.Length > 255 || Path.Combine(folder,name).Length > 218) return "文件路径过长，请缩短名称或选择更短的保存路径。";
            }
            return null;
        }

        static List<NamedCell> ReadNames(Excel.Range selection, string folder) {
            if (selection == null) throw new InvalidOperationException("请先选中包含名称的单元格。");
            var book = (Excel.Workbook)selection.Worksheet.Parent;
            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (folder == null) {
                if (book.ProtectStructure) throw new InvalidOperationException("请先解除当前工作簿的结构保护，再创建工作表。");
                foreach (dynamic sheet in book.Sheets) existing.Add((string)sheet.Name);
            } else if (!Directory.Exists(folder)) throw new DirectoryNotFoundException("所选保存文件夹不存在。");
            var names = new List<NamedCell>();
            var first = new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            var errors = new List<string>();
            foreach (var cell in PopulatedCells(selection)) {
                string address = cell.Address[false,false,Excel.XlReferenceStyle.xlA1];
                string name;
                try { name = CellName(cell); }
                catch (Exception ex) { errors.Add(address+"　  "+ex.Message); continue; }
                if (String.IsNullOrWhiteSpace(name)) continue;
                string target = folder == null ? name : WorkbookFileName(name);
                string reason = InvalidName(target,folder);
                string previous;
                if (reason == null && first.TryGetValue(target,out previous)) reason = "与 "+previous+" 重名。";
                if (reason == null && existing.Contains(target)) reason = "工作簿中已有同名标签。";
                if (reason == null && folder != null) {
                    string path = Path.Combine(folder,target);
                    if (File.Exists(path) || Directory.Exists(path)) reason = "保存位置已有同名文件或文件夹。";
                }
                if (reason != null) errors.Add(address+"　「"+name+"」　"+reason);
                else {
                    first.Add(target,address);
                    names.Add(new NamedCell{Address=address,Name=target});
                }
            }
            if (errors.Count > 0) throw new BatchNameErrors(errors);
            if (names.Count == 0) throw new InvalidOperationException("选区中没有可用于命名的内容。");
            return names;
        }

        public static int CreateNamedSheets(Excel.Range selection) {
            var names = ReadNames(selection,null);
            var book = (Excel.Workbook)selection.Worksheet.Parent;
            var app = book.Application;
            var added = new List<Excel.Worksheet>();
            bool events = app.EnableEvents, screen = app.ScreenUpdating, alerts = app.DisplayAlerts;
            NamedCell current = null;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                foreach (var item in names) {
                    current = item;
                    var sheet = (Excel.Worksheet)book.Worksheets.Add(After:book.Sheets[book.Sheets.Count]);
                    added.Add(sheet);
                    sheet.Name = item.Name;
                    if (sheet.Name != item.Name) throw new InvalidOperationException("Excel 更改了这个标签名。");
                }
                return added.Count;
            } catch (Exception ex) {
                app.DisplayAlerts = false;
                for (int i=added.Count-1; i>=0; i--) added[i].Delete();
                throw new InvalidOperationException((current == null ? "" : current.Address+"　「"+current.Name+"」：")+ex.Message,ex);
            } finally { app.EnableEvents=events; app.ScreenUpdating=screen; app.DisplayAlerts=alerts; }
        }

        public static int CreateNamedBooks(Excel.Range selection, string folder) {
            if (folder == null) throw new ArgumentNullException("folder");
            folder = Path.GetFullPath(folder);
            var names = ReadNames(selection,folder);
            var app = selection.Application;
            string scratch = Path.Combine(Path.GetTempPath(),"Chage-"+Guid.NewGuid().ToString("N")+".xlsx");
            string pending = Path.Combine(folder,"."+Guid.NewGuid().ToString("N")+".tmp");
            bool events = app.EnableEvents;
            bool ownPending = false;
            int complete = 0;
            try {
                app.EnableEvents = false;
                var blank = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                try { blank.SaveAs(scratch,Excel.XlFileFormat.xlOpenXMLWorkbook,AddToMru:false); }
                finally { blank.Close(false); }
                foreach (var item in names) {
                    try {
                        using (var dest = new FileStream(pending, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                            ownPending = true;
                            using (var src = File.OpenRead(scratch)) src.CopyTo(dest);
                        }
                        File.Move(pending,Path.Combine(folder,item.Name));
                        ownPending = false;
                        complete++;
                    } catch (IOException ex) {
                        throw new IOException("已创建 "+complete+" 份。处理 "+item.Address+"「"+item.Name+"」时停止。请核对保存目录后选择剩余名称重试。\n"+ex.Message,ex);
                    }
                }
                return complete;
            } finally {
                app.EnableEvents = events;
                if (ownPending) File.Delete(pending);
                if (File.Exists(scratch)) File.Delete(scratch);
            }
        }
    }
}
