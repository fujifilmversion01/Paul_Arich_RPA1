using logMessage.Enums;
using logMessage.ExcelMethods;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.IO;

namespace logMessage.cs
{
    public class ProgramMain
    {
       

        private static void LogMessage(LogLevel loglevel, FileType filetype, string strfilepath, DateTime ExecuteTime, string strmessage)
        {
            string strErrorMessage = string.Empty;
            bool iserror = false;

            switch ((int)filetype)
            {
                case 2:
                    iserror = DoLogMessageToExcel(loglevel.ToString(), strfilepath, ExecuteTime, strmessage, out strErrorMessage);
                    break;

            }
        }

        private static bool DoLogMessageToExcel(string loglevel, string strFileFullPath, DateTime ExecuteTime, string strMessage, out string strErrorMessage)
        {
            int iUsedRows;
            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            Sheets sheets = null;
            strErrorMessage = string.Empty;

            try
            {
                if (!File.Exists(strFileFullPath))
                {
                    wb = app.Workbooks.Add(System.Reflection.Missing.Value);

                    wb.SaveAs(strFileFullPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                              Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wb.Close(false, Missing.Value, Missing.Value);
                }
                wb = app.Workbooks.Open(strFileFullPath, Missing.Value, Missing.Value, Missing.Value
                              , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                             , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                            , Missing.Value, Missing.Value, Missing.Value);

                bool isNewSheet = true;
                foreach (Worksheet s in wb.Sheets)
                {
                    if (s.Name.Contains("紀錄"))
                    {
                        isNewSheet = false;
                        break;
                    }
                }
                if (isNewSheet)
                {
                    ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                    ws.Name = "紀錄";
                    ws.Cells[1, 1] = "紀錄類型";
                    ws.Cells[1, 2] = "內容";
                    ws.Cells[1, 3] = "時間";

                    iUsedRows = ws.UsedRange.Rows.Count;
                    ws.Cells[1 + iUsedRows, 1] = loglevel;
                    ws.Cells[1 + iUsedRows, 2] = strMessage;
                    ws.Cells[1 + iUsedRows, 3] = ExecuteTime;

                }
                else
                {
                    ws = (Worksheet)wb.Sheets["紀錄"];

                    iUsedRows = ws.UsedRange.Rows.Count;
                    ws.Cells[1 + iUsedRows, 1] = loglevel;
                    ws.Cells[1 + iUsedRows, 2] = strMessage;
                    ws.Cells[1 + iUsedRows, 3] = ExecuteTime;
                }

                ws.Columns.AutoFit();
                wb.Save();
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            finally
            {
                //cleanup            
                GC.Collect();
                GC.WaitForPendingFinalizers();

                if (ws != null)
                {
                    Marshal.ReleaseComObject(ws);
                }
                if (wb != null)
                {
                    wb.Close(false, Missing.Value, Missing.Value);
                    Marshal.ReleaseComObject(wb);
                }
                if (app != null)
                {
                    app.Quit();
                    Marshal.ReleaseComObject(app);
                }
            }
            return false;
        }
    }   
}
