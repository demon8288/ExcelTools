using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    public static partial class Operations {
        internal delegate void SheetReleaseAction(Excel.Workbook workbook, Excel.Worksheet worksheet);

        // 匹配 <sheetProtection .../> 或 <sheetProtection ...>...</sheetProtection>
        static readonly Regex SheetProtectionRegex = new Regex(
            @"<sheetProtection\b[^>]*?(?:/>|>.*?</sheetProtection\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

        static Excel.Workbook releaseWorkbook;
        static string releaseOutput;

        // 仅供自动化验收使用：跳过授权确认和完成提示。
        internal static bool ReleaseTestMode;

        internal static void CustomSheetRelease(Excel.Workbook workbook, Excel.Worksheet worksheet) {
            EnsureReleaseCopy(workbook);
            if (!worksheet.ProtectContents)
                throw new SkipSheet("工作表未受保护。");
            if (releaseOutput == null)
                throw new SkipSheet("未检测到受保护的工作表，无需处理。");
            // 已在 EnsureReleaseCopy 中生成并打开解除副本，本表记为已执行。
        }

        static void EnsureReleaseCopy(Excel.Workbook workbook) {
            if (ReferenceEquals(releaseWorkbook, workbook)) return;
            releaseWorkbook = workbook;
            releaseOutput = null;

            if (string.IsNullOrEmpty(workbook.Path))
                throw new SkipSheet("请先保存当前工作簿，再运行解除。");

            if (!ReleaseTestMode) {
                var confirm = MessageBox.Show(
                    "请确认：你本人是该工作簿的所有者，或已获得文件所有者的明确授权。\n\n" +
                    "工具将生成一个已解除工作表保护的副本并打开，不会覆盖原文件。\n\n是否继续？",
                    "解除工作表保护",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);
                if (confirm != DialogResult.Yes)
                    throw new SkipSheet("已取消。");
            }

            string fullName = workbook.FullName;
            string ext = Path.GetExtension(fullName);
            if (!ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !ext.Equals(".xlsm", StringComparison.OrdinalIgnoreCase) &&
                !ext.Equals(".xltx", StringComparison.OrdinalIgnoreCase) &&
                !ext.Equals(".xltm", StringComparison.OrdinalIgnoreCase))
                throw new SkipSheet("仅支持 .xlsx / .xlsm / .xltx / .xltm。请先将旧格式另存为 .xlsx。");

            string temp = Path.Combine(
                Path.GetTempPath(),
                "Chage-release-" + Guid.NewGuid().ToString("N") + ext);
            workbook.SaveCopyAs(temp);

            int removed = StripSheetProtection(temp);
            if (removed == 0) return;

            string directory = Path.GetDirectoryName(fullName);
            string baseName = Path.GetFileNameWithoutExtension(fullName);
            string target = Path.Combine(directory, baseName + "_已解除保护" + ext);
            if (File.Exists(target))
                target = Path.Combine(directory, baseName + "_已解除保护_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ext);
            File.Move(temp, target);

            Excel.Workbook opened = workbook.Application.Workbooks.Open(target);
            opened.Activate();
            releaseOutput = target;

            if (!ReleaseTestMode)
                MessageBox.Show(
                    "已解除 " + removed + " 张工作表的保护，并打开副本：\n" + target +
                    "\n\n原文件未被修改。",
                    "解除完成",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
        }

        static int StripSheetProtection(string packagePath) {
            int removed = 0;
            using (var zip = ZipFile.Open(packagePath, ZipArchiveMode.Update)) {
                var sheets = zip.Entries
                    .Where(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase)
                             && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    .ToList();

                foreach (var entry in sheets) {
                    string xml;
                    using (var read = entry.Open())
                    using (var reader = new StreamReader(read, Encoding.UTF8, true)) {
                        xml = reader.ReadToEnd();
                    }
                    string updated = SheetProtectionRegex.Replace(xml, string.Empty);
                    if (updated == xml) continue;

                    removed++;
                    using (var write = entry.Open()) {
                        write.SetLength(0);
                        using (var writer = new StreamWriter(write, new UTF8Encoding(false))) {
                            writer.Write(updated);
                            writer.Flush();
                        }
                    }
                }
            }
            return removed;
        }

        private sealed class SkipSheet : Exception {
            public SkipSheet(string reason) : base(reason) { }
        }

        internal static void RunSheetRelease(Excel.Workbook workbook,
                SheetReleaseAction execute) {
            var sheets = NormalSheets(workbook);
            if (sheets.Length == 0)
                throw new InvalidOperationException("当前工作簿中没有普通工作表。");

            int executed = 0, skipped = 0;
            var failures = new List<string>();
            foreach (var sheet in sheets) {
                try {
                    execute(workbook, sheet);
                    executed++;
                } catch (SkipSheet) {
                    skipped++;
                } catch (Exception error) {
                    failures.Add(sheet.Name + "：" + error.Message);
                }
            }

            if (failures.Count > 0)
                throw new InvalidOperationException("部分工作表处理失败：\n" + String.Join("\n", failures));

            if (executed == 0 && !ReleaseTestMode) {
                string message = skipped == sheets.Length && releaseOutput == null
                    ? "未检测到受保护的工作表，或已取消操作。"
                    : "没有工作表需要处理。";
                MessageBox.Show(message, "解除工作表保护", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
    }
}
