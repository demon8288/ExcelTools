using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    // Row indices in this model match the 1-based array returned by Excel.
    public sealed class Records {
        public string Sheet, Address;
        public string[] Headers;
        public object[,] Values;
        public readonly List<int> Rows = new List<int>();
        public string[] Formats;
        readonly Dictionary<int,string[]> mixed = new Dictionary<int,string[]>();
        public bool Date1904;

        public string Format(int row, int col) {
            return Formats[col] ?? mixed[col][row];
        }

        static void ReadFormats(Excel.Range origin, int col, int first, int count, string[] formats) {
            var part = origin.Cells[first,col+1].Resize[count,1];
            string format = part.NumberFormat as string;
            if (format != null || count == 1) {
                for (int i=first;i<first+count;i++) formats[i] = format ?? "General";
                return;
            }
            int half = count/2;
            ReadFormats(origin,col,first,half,formats);
            ReadFormats(origin,col,first+half,count-half,formats);
        }

        public static Records Read(Excel.Range region) {
            var ws = region.Worksheet;
            var data = new Records {Sheet=ws.Name, Address=region.Address[false,false],
                Date1904=Convert.ToBoolean(((Excel.Workbook)ws.Parent).Date1904)};
            int width=region.Columns.Count, height=region.Rows.Count;
            var raw=region.Value2;
            data.Values=raw as object[,];
            if (data.Values==null) {
                data.Values=(object[,])Array.CreateInstance(typeof(object), new[]{1,1},new[]{1,1});
                data.Values[1,1]=raw;
            }
            data.Headers=new string[width];
            data.Formats=new string[width];
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for(int c=0;c<width;c++) {
                string name=Convert.ToString(data.Values[1,c+1]).Trim();
                if(name.Length==0 || !seen.Add(name))
                    throw new InvalidOperationException(ws.Name+" 的表头 "+region.Cells[1,c+1].Address[false,false]+" 为空或重复，请核对表头行。");
                data.Headers[c]=name;
                data.Formats[c]=height<2 ? "General" : region.Cells[2,c+1].Resize[height-1,1].NumberFormat as string;
                if(data.Formats[c]==null) {
                    var formats=new string[height+1];
                    ReadFormats(region,c,2,height-1,formats);
                    data.mixed.Add(c,formats);
                }
            }
            for(int r=2;r<=height;r++) {
                for(int c=1;c<=width;c++) if(data.Values[r,c]!=null && !Object.Equals(data.Values[r,c],"")) {
                    data.Rows.Add(r); break;
                }
            }
            return data;
        }

        public static Excel.Range ForMerge(Excel.Worksheet ws,int header,bool allowEmpty=false) {
            Excel.Range area=ws.Range[ws.Cells[header,1],ws.Cells[ws.Rows.Count,ws.Columns.Count]];
            Func<Excel.XlSearchOrder,Excel.XlSearchDirection,Excel.Range> find=(order,direction)=>
                area.Find("*",direction==Excel.XlSearchDirection.xlNext?area.Cells[area.Rows.Count,area.Columns.Count]:area.Cells[1,1],
                    Excel.XlFindLookIn.xlFormulas,Excel.XlLookAt.xlPart,order,direction,false,false,false);
            var last=find(Excel.XlSearchOrder.xlByRows,Excel.XlSearchDirection.xlPrevious);
            if(last==null && allowEmpty)return null;
            if(last==null)throw new InvalidOperationException(ws.Name+" 在所选表头行及以下没有数据。");
            int left=find(Excel.XlSearchOrder.xlByColumns,Excel.XlSearchDirection.xlNext).Column;
            int right=find(Excel.XlSearchOrder.xlByColumns,Excel.XlSearchDirection.xlPrevious).Column;
            return ws.Range[ws.Cells[header,left],ws.Cells[last.Row,right]];
        }
    }

    public sealed class Group {
        public string Label,Name;
        public readonly List<int> Rows = new List<int>();
    }

    public static partial class Operations {
        public static List<Group> Groups(Records data,int field,bool files) {
            var lookup=new Dictionary<string,Group>(StringComparer.Ordinal);
            var ordered=new List<Group>();
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase) {"History","历史记录"};
            foreach(int row in data.Rows) {
                object value=data.Values[row,field+1];
                bool empty=value==null || String.IsNullOrWhiteSpace(value as string) && value is string;
                string label=empty?"未填写":Convert.ToString(value,System.Globalization.CultureInfo.CurrentCulture);
                string key=empty?"blank":value.GetType().FullName+"|"+Convert.ToString(value,System.Globalization.CultureInfo.InvariantCulture);
                Group group;
                if(!lookup.TryGetValue(key,out group)) {
                    group=new Group {Label=empty?"（空白）":label, Name=UniqueName(label,names,files)};
                    lookup.Add(key,group);ordered.Add(group);
                }
                group.Rows.Add(row);
            }
            if(ordered.Count==0) throw new InvalidOperationException("表头下面没有可拆分的记录。");
            return ordered;
        }

        static string UniqueName(string source,HashSet<string> used,bool files) {
            const string bad="\\/:*?[]\"<>|";
            string baseName=new string(source.Select(c=>Char.IsControl(c)||bad.Contains(c)?'_':c).ToArray()).Trim().Trim('.','\'').Trim();
            if(baseName.Length==0)baseName="分组";
            if(files && System.Text.RegularExpressions.Regex.IsMatch(baseName,@"^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)",System.Text.RegularExpressions.RegexOptions.IgnoreCase))baseName="_"+baseName;
            int max=files?70:31;
            for(int i=1;;i++) {
                string suffix=i==1?"":" ("+i+")";
                int len=Math.Min(baseName.Length,max-suffix.Length);
                if(len>0 && Char.IsHighSurrogate(baseName[len-1]))len--;
                string candidate=baseName.Substring(0,len).TrimEnd(' ','.','\'')+suffix;
                if(used.Add(candidate))return candidate;
            }
        }

        static Excel.Workbook NewBook(Excel.Application app,bool date1904) {
            Excel.Workbook book=app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
            book.Date1904=date1904;
            return book;
        }
        static Excel.Worksheet Page(Excel.Workbook book,int index,string name) {
            var sheet=index==0?(Excel.Worksheet)book.Worksheets[1]:
                (Excel.Worksheet)book.Worksheets.Add(After:book.Worksheets[book.Worksheets.Count]);
            sheet.Name=name;return sheet;
        }
        static object Literal(object value) {
            string s=value as string;
            if(s!=null)return s.Length==0?null:"'"+s;
            // Excel returns VT_ERROR as a signed 32-bit HRESULT; regular numbers are doubles.
            if(value is int && (int)value < 0)return new ErrorWrapper((int)value);
            return value;
        }
        static void Header(Excel.Worksheet ws,string[] names) {
            var values=new object[1,names.Length];
            for(int i=0;i<names.Length;i++)values[0,i]=Literal(names[i]);
            Excel.Range r=ws.Cells[1,1].Resize[1,names.Length];
            r.Value2=values; r.Interior.Color=ColorTranslator.ToOle(Color.FromArgb(25,106,75));
            r.Font.Color=ColorTranslator.ToOle(Color.White);r.Font.Bold=true;r.RowHeight=24;
        }
        static void Fit(Excel.Worksheet ws) {
            var used=ws.UsedRange;
            used.Columns.AutoFit();
            for(int i=1;i<=used.Columns.Count;i++){var column=used.Columns[i]; if((double)column.ColumnWidth>62)column.ColumnWidth=62;}
        }
        static void Write(Excel.Worksheet ws,int start,Records src,List<int> rows,int[] map,bool source,int firstColumn=1) {
            if(rows.Count==0)return;
            int width=map.Length+(source?1:0);
            int chunk=Math.Max(1,Math.Min(4096,65536/width));
            for(int offset=0;offset<rows.Count;offset+=chunk) {
                int count=Math.Min(chunk,rows.Count-offset);
                var values=new object[count,width];
                for(int r=0;r<count;r++) {
                    for(int c=0;c<map.Length;c++)if(map[c]>=0)values[r,c]=Literal(src.Values[rows[offset+r],map[c]+1]);
                    if(source)values[r,width-1]=Literal(src.Sheet);
                }
                ws.Cells[start+offset,firstColumn].Resize[count,width].Value2=values;
            }
            for(int c=0;c<map.Length;c++) {
                if(map[c]<0)continue;
                for(int i=0;i<rows.Count;) {
                    string format=src.Format(rows[i],map[c]); int j=i+1;
                    if(src.Formats[map[c]]!=null)j=rows.Count;
                    else while(j<rows.Count && src.Format(rows[j],map[c])==format)j++;
                    if(format!="General")ws.Cells[start+i,c+firstColumn].Resize[j-i,1].NumberFormat=format;
                    i=j;
                }
            }
        }

        public static Excel.Workbook Merge(Excel.Application app, Records[] sources) {
            var first=sources.First();
            var names=first.Headers;
            if(names.Length>=16384)throw new InvalidOperationException("没有空余列写入来源工作表。");
            long total=sources.Sum(d=>(long)d.Rows.Count);
            if(total>1048575)throw new InvalidOperationException("汇总记录超出单张工作表容量。");
            var comparer=StringComparer.OrdinalIgnoreCase;
            var maps=new List<int[]>();
            foreach(var item in sources) {
                var missing=names.Except(item.Headers,comparer).ToArray();
                var extra=item.Headers.Except(names,comparer).ToArray();
                if(missing.Length+extra.Length>0)throw new InvalidOperationException(item.Sheet+" 的字段与 "+first.Sheet+" 不一致。\n缺少："+String.Join("、",missing)+"\n多出："+String.Join("、",extra));
                var positions=item.Headers.Select((h,i)=>new {h,i}).ToDictionary(p=>p.h,p=>p.i,comparer);
                maps.Add(names.Select(h=>positions[h]).ToArray());
            }
            string sourceTitle="来源工作表";
            for(int i=2;names.Contains(sourceTitle,comparer);i++)sourceTitle="来源工作表 ("+i+")";
            var book=NewBook(app,first.Date1904);
            try {
                var outSheet=Page(book,0,"汇总明细");
                Header(outSheet,names.Concat(new[]{sourceTitle}).ToArray());
                var check=Page(book,1,"行数核对");Header(check,new[]{"来源工作表","有效记录数"});
                int start=2;
                for(int i=0;i<sources.Length;i++) {
                    var src=sources[i];Write(outSheet,start,src,src.Rows,maps[i],true);start+=src.Rows.Count;
                    check.Cells[i+2,1].Value2=Literal(src.Sheet);check.Cells[i+2,2].Value2=src.Rows.Count;
                }
                check.Cells[sources.Length+2,1].Value2="合计";check.Cells[sources.Length+2,2].Value2=(double)total;
                Fit(outSheet);Fit(check);outSheet.Activate();return book;
            } catch { book.Close(false);throw; }
        }

        static void WriteGroup(Excel.Worksheet sheet, Records source, Group group) {
            Header(sheet,source.Headers);
            Write(sheet,2,source,group.Rows,Enumerable.Range(0,source.Headers.Length).ToArray(),false);
            Fit(sheet);
        }
        public static Excel.Workbook SplitSheets(Excel.Application app,Records source,List<Group> groups) {
            var book=NewBook(app,source.Date1904);
            try {
                for(int i=0;i<groups.Count;i++)WriteGroup(Page(book,i,groups[i].Name),source,groups[i]);
                ((Excel.Worksheet)book.Worksheets[1]).Activate();return book;
            }catch{book.Close(false);throw;}
        }
        public static string SplitFiles(Excel.Application app,Records source,List<Group> groups,string parent) {
            string folder=Path.Combine(parent,"拆分结果_"+DateTime.Now.ToString("yyyyMMdd_HHmmss")+"_"+Guid.NewGuid().ToString("N").Substring(0,8));
            Directory.CreateDirectory(folder);
            var errors=new List<string>();
            using(var log=new StreamWriter(Path.Combine(folder,"处理清单.txt"),false,new UTF8Encoding(true))) {
                log.WriteLine("分组\t文件名\t记录数\t结果");log.AutoFlush=true;
                foreach(var group in groups) {
                    string file=group.Name+".xlsx";Excel.Workbook book=null;
                    string stage=Path.Combine(Path.GetTempPath(),"Chage-"+Guid.NewGuid().ToString("N")+".xlsx");
                    string status="成功";
                    try {
                        book=NewBook(app,source.Date1904);
                        WriteGroup(Page(book,0,"明细"),source,group);
                        book.SaveAs(stage,Excel.XlFileFormat.xlOpenXMLWorkbook);
                        book.Close(false);book=null;
                        File.Copy(stage,Path.Combine(folder,file),false);
                    }catch(Exception e){status="失败："+e.Message;errors.Add(group.Label+"："+e.Message);}
                    finally { if(book!=null)book.Close(false); if(File.Exists(stage))File.Delete(stage); }
                    log.WriteLine(group.Label.Replace("\t"," ").Replace("\n"," ").Replace("\r"," ")+"\t"+file+"\t"+group.Rows.Count+"\t"+status);
                }
            }
            if(errors.Count>0)throw new IOException("成功 "+(groups.Count-errors.Count)+" 份，失败 "+errors.Count+" 份。\n"+folder+"\n"+errors[0]);
            return folder;
        }
    }
}
