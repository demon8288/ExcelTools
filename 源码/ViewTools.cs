using System;
using System.Linq;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chage {
    public static partial class Operations {
        public static int RevealSheets(Excel.Workbook book) {
            var hidden = NormalSheets(book).Where(s => s.Visible != Excel.XlSheetVisibility.xlSheetVisible).ToArray();
            if (hidden.Length == 0) return 0;
            if (book.ProtectStructure)
                throw new InvalidOperationException("工作簿结构已受保护，请先解除结构保护，再取消隐藏。");
            var visibility = hidden.Select(s => s.Visible).ToArray();
            var app = book.Application;
            bool events = app.EnableEvents, screen = app.ScreenUpdating;
            int done = 0;
            try {
                app.EnableEvents = false;
                app.ScreenUpdating = false;
                for (; done < hidden.Length; done++) hidden[done].Visible = Excel.XlSheetVisibility.xlSheetVisible;
                return done;
            } catch {
                for (int i = done-1; i >= 0; i--) hidden[i].Visible = visibility[i];
                throw;
            } finally { app.EnableEvents = events; app.ScreenUpdating = screen; }
        }

        public static bool SheetIsProtected(Excel.Worksheet sheet) {
            return sheet.ProtectContents || sheet.ProtectDrawingObjects || sheet.ProtectScenarios;
        }

        public static bool UnprotectSheet(Excel.Worksheet sheet, string password) {
            if (!SheetIsProtected(sheet)) return true;
            try { sheet.Unprotect(password); }
            catch (COMException ex) {
                if (ex.ErrorCode != unchecked((int)0x800A03EC) || !SheetIsProtected(sheet)) throw;
                return false;
            }
            return !SheetIsProtected(sheet);
        }
    }
}
