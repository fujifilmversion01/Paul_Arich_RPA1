using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using ArichHelper.Model;
using System.Data;
using System.Linq;
using ArichHelper.Comm;
using ArichHelper.Enums;
using System.ComponentModel;
using System.ServiceModel.Activation;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Controls.Primitives;
using TesseractOCR.Font;

namespace ArichHelper.ExcelMethods
{
    public class ExcelMethods
    {
        //創建一個全新的excel
        public bool WriteReciptToExcel(string strPath, string filename, List<PdfSplitObject> listPdfSplitObject, DateTime Executetime, bool isClearAll, out string strMessage)
        {
            strMessage = string.Empty;
            int iUsedRows;
            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            try
            {
                if (!Directory.Exists(strPath))
                    Directory.CreateDirectory(strPath);
                strPath = strPath + @"\" + filename;
                if (!File.Exists(strPath))
                {
                    wb = app.Workbooks.Add(System.Reflection.Missing.Value);
                    ws = (Worksheet)wb.Sheets[1];

                    wb.SaveAs(strPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                              Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wb.Close(false, Missing.Value, Missing.Value);
                }
                wb = app.Workbooks.Open(strPath, Missing.Value, Missing.Value, Missing.Value
                              , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                             , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                            , Missing.Value, Missing.Value, Missing.Value);


                bool isNewSheet = true;
                foreach (Worksheet s in wb.Sheets)
                {
                    if (s.Name.Contains(Executetime.ToString("yyyyMMdd")))
                    {
                        isNewSheet = false;
                        break;
                    }
                }
                if (isNewSheet)
                {
                    ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                    ws.Name = Executetime.ToString("yyyyMMdd");
                    ws.Cells[1, 1] = "發票號碼";
                    ws.Cells[1, 2] = "對照號碼(SO)";
                    foreach (var obj in listPdfSplitObject)
                    {
                        iUsedRows = ws.UsedRange.Rows.Count;
                        ws.Cells[1 + iUsedRows, 1] = obj.strReciptNumber;
                        ws.Cells[1 + iUsedRows, 2] = obj.strOrderNumber;
                    }
                }
                else
                {
                    ws = (Worksheet)wb.Sheets[Executetime.ToString("yyyyMMdd")];

                    if (isClearAll)
                        ws.Cells.ClearContents();

                    ws.Cells[1, 1] = "發票號碼";
                    ws.Cells[1, 2] = "對照號碼(SO)";
                    foreach (var obj in listPdfSplitObject)
                    {
                        iUsedRows = ws.UsedRange.Rows.Count;
                        ws.Cells[1 + iUsedRows, 1] = obj.strReciptNumber;
                        ws.Cells[1 + iUsedRows, 2] = obj.strOrderNumber;
                    }
                }

                ws.Columns.AutoFit();
                app.DisplayAlerts = false;
                wb.SaveAs(strPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            }
            catch (Exception ex)
            {
                strMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            finally
            {
                //cleanup            
                GC.Collect();
                GC.WaitForPendingFinalizers();

                if (wb != null)
                    wb.Close(false, Missing.Value, Missing.Value);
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
        public bool DoReport(out string strErrorMessage, System.Data.DataTable dtTotalReport, System.Data.DataTable dtDetailReport, string path, DateTime Executetime)
        {
            strErrorMessage = string.Empty;
            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            bool isNewSheet = true;
            try
            {
                if (!File.Exists(path))
                {
                    wb = app.Workbooks.Add(System.Reflection.Missing.Value);

                    wb.SaveAs(path, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                              Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wb.Close(false, Missing.Value, Missing.Value);
                }
                wb = app.Workbooks.Open(path, Missing.Value, Missing.Value, Missing.Value
                              , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                             , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                            , Missing.Value, Missing.Value, Missing.Value);

                //建立一個新的分頁
                ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                ws.Name = Executetime.ToString("HHmm");

                //寫總表
                //寫column name
                int sheetRowsCount = 0;
                for (int i = 0; i < dtTotalReport.Columns.Count; i++)
                {
                    ws.Cells[1, i + 1] = dtTotalReport.Columns[i].ColumnName;
                    sheetRowsCount = 1;
                }

                for (int i = 1; i <= dtTotalReport.Rows.Count; i++)
                {
                    for (int j = 1; j <= dtTotalReport.Columns.Count; j++)
                    {
                        //數字改成字串寫入總表
                        if (j == 1)
                        {
                            ws.Cells[i + sheetRowsCount, j].NumberFormat = "@";
                        }
                        ws.Cells[i + sheetRowsCount, j] = dtTotalReport.Rows[i - 1][j - 1];
                    }
                }

                //寫明細表
                sheetRowsCount = 0;
                for (int i = 0; i < dtDetailReport.Columns.Count; i++)
                {
                    ws.Cells[1, i + 4 + 1] = dtDetailReport.Columns[i].ColumnName;
                    sheetRowsCount = 1;
                }

                for (int i = 1; i <= dtDetailReport.Rows.Count; i++)
                {
                    for (int j = 1; j <= dtDetailReport.Columns.Count; j++)
                    {
                        //數字改成字串寫入總表
                        switch (j)
                        {
                            case 1:
                            case 11:
                            case 12:
                            case 14:
                                ws.Cells[i + sheetRowsCount, j + 4].NumberFormat = "@";
                                break;

                        }
                        ws.Cells[i + sheetRowsCount, j + 4] = dtDetailReport.Rows[i - 1][j - 1];
                    }
                }

                ws.Columns.AutoFit();
                app.DisplayAlerts = false;
                wb.SaveAs(path, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                          Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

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
        public bool DoReport2(out string strErrorMessage, System.Data.DataTable dtDetailReport, string path, DateTime Executetime)
        {
            strErrorMessage = string.Empty;
            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            try
            {
                if (!File.Exists(path))
                {
                    wb = app.Workbooks.Add(System.Reflection.Missing.Value);

                    wb.SaveAs(path, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                              Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wb.Close(false, Missing.Value, Missing.Value);
                }
                wb = app.Workbooks.Open(path, Missing.Value, Missing.Value, Missing.Value
                              , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                             , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                            , Missing.Value, Missing.Value, Missing.Value);

                bool isNewSheet = true;
                foreach (Worksheet s in wb.Sheets)
                {
                    if (s.Name.Contains(Executetime.ToString("yyyyMMdd當日全部")))
                    {
                        ws = s;
                        isNewSheet = false;
                        break;
                    }
                }
                if (isNewSheet)
                {
                    ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                    ws.Name = Executetime.ToString("yyyyMMdd當日全部");
                }
                //已存在的話把內容刪掉重新寫入
                else
                {
                    ws.Cells.ClearContents();
                }


                //寫明細表
                int sheetRowsCount = 0;
                for (int i = 0; i < dtDetailReport.Columns.Count; i++)
                {
                    ws.Cells[1, i + 1] = dtDetailReport.Columns[i].ColumnName;
                    sheetRowsCount = 1;
                }

                for (int i = 1; i <= dtDetailReport.Rows.Count; i++)
                {
                    for (int j = 1; j <= dtDetailReport.Columns.Count; j++)
                    {
                        //數字改成字串寫入總表
                        switch (j)
                        {
                            case 1:
                            case 11:
                            case 12:
                            case 14:
                                ws.Cells[i + sheetRowsCount, j].NumberFormat = "@";
                                break;

                        }
                        ws.Cells[i + sheetRowsCount, j] = dtDetailReport.Rows[i - 1][j - 1];
                    }
                }

                ws.Columns.AutoFit();
                app.DisplayAlerts = false;
                wb.SaveAs(path, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                          Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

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

        public bool GetSOSettings(string path,out List<string> listSettings, out string strErrorMessage)
        {
            strErrorMessage = string.Empty;
            listSettings = new List<string>();

            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;

            try
            {

                wb = app.Workbooks.Open(path, Missing.Value, Missing.Value, Missing.Value
                                            , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                                            , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                                            , Missing.Value, Missing.Value, Missing.Value);

                ws = (Worksheet)wb.Worksheets[1];
                ws.Name = "Sheet1";

                int iUsedRangeRow = ws.UsedRange.Rows.Count;
                for (int i = 1; i <= iUsedRangeRow; i++)
                {
                    listSettings.Add((string)(ws.Cells[i, 1] as Range).Value);
                }
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            finally
            {
    
                FileAttributes fa = File.GetAttributes(path);
                File.SetAttributes(path, FileAttributes.Hidden);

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

        public bool GetTotalTable(string path, DateTime ExecuteTime,out  System.Data.DataTable dt,out string strMessage, EnumPdfType pdftype)
        {
            var enumType = typeof(EnumPdfType);
            var memberInfos =
            enumType.GetMember(pdftype.ToString());
            var enumValueMemberInfo = memberInfos.FirstOrDefault(m => m.DeclaringType == enumType);
            var valueAttributes = enumValueMemberInfo.GetCustomAttributes(typeof(DescriptionAttribute), false);
            var description = ((DescriptionAttribute)valueAttributes[0]).Description;

            strMessage = string.Empty;
            string strPath = System.IO.Path.Combine(path, description + ".xlsx");
            dt = new System.Data.DataTable();

            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            Range range = null;
            bool isNewSheet = true;
            try
            {
                if (!File.Exists(strPath))
                {
                    wb = app.Workbooks.Add(System.Reflection.Missing.Value);

                    wb.SaveAs(strPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                              Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wb.Close(false, Missing.Value, Missing.Value);
                }
                wb = app.Workbooks.Open(strPath, Missing.Value, Missing.Value, Missing.Value
                              , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                             , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                            , Missing.Value, Missing.Value, Missing.Value);


                ws = null;
                foreach (Worksheet s in wb.Sheets)
                {
                    if (s.Name.Contains(ExecuteTime.ToString("yyyyMMdd當日全部")))
                    {
                        ws = s;
                        isNewSheet = false;
                        break;
                    }
                }
                if (isNewSheet)
                {
                    ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                    ws.Name = ExecuteTime.ToString("yyyyMMdd當日全部");
                }

                //找使用過的range
                range = ws.UsedRange;


                object[,] values = (object[,])range.Value2;

                // View the values
                if( values != null)
                {
                    for (int i = 1; i <= values.GetLength(0); i++)
                    {
                        if (i > 1)
                        {
                            DataRow dr = dt.NewRow();
                            dt.Rows.Add(dr);
                        }

                        for (int j = 1; j <= values.GetLength(1); j++)
                        {

                            if (i <= 1)
                            {
                                DataColumn dc = new DataColumn();
                                dc.ColumnName = values[i, j].ToString();
                                dt.Columns.Add(dc);
                            }
                            else
                            {
                                dt.Rows[i - 2][j - 1] = values[i, j];
                            }
                        }
                    }
                }        
                strMessage = string.Empty;
            }
            catch (Exception ex)
            {
                strMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            finally
            {
                //cleanup            
                GC.Collect();
                GC.WaitForPendingFinalizers();
 
                if (range != null)
                {
                    Marshal.ReleaseComObject(range);
                }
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

        public bool WriteToExcel( string strErrorMessage, System.Data.DataTable dt, System.Data.DataTable dtall, string strPath, DateTime ExecuteTime, int pdftype)
        {
            strErrorMessage = string.Empty;
            string name = string.Empty;
            switch (pdftype)
            {
                case 1:
                    name = "撿貨";
                    break;
                case 2:
                    name = "出貨";
                    break;
                case 3:
                    name = "發票";
                    break;
                case 4:
                    name = "折讓";
                    break;
                case 5:
                    name = "管藥";
                    break;
                case 6:
                    name = "撿貨商品";
                    break;
                case 7:
                    name = "明細表";
                    break;
                case 8:
                    name = "撿貨SO對照";
                    break;
                case 9:
                    name = "總表";
                    break;
            }

            string strFileFullPath = System.IO.Path.Combine(strPath, name + ".xlsx");
            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            bool isNewSheet = true;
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

                //建立一個新的分頁
                ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                ws.Name = ExecuteTime.ToString("HHmm");

                //寫column name
                int sheetRowsCount = 0;
                for (int i = 0; i < dt.Columns.Count; i++)
                {
                    ws.Cells[1, i + 1] = dt.Columns[i].ColumnName;
                    sheetRowsCount = 1;
                }
                //字串格式 Style.NumberFormat = "@"
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    for (int j = 1; j <= dt.Columns.Count; j++)
                    {
                        switch (pdftype)
                        {
                            case 1:
                                if (j == 10)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 2:
                                if (j == 1)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 6:
                                if(j == 1 || j == 2 || j == 3)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 7:
                                if (j == 1 || j == 11 || j == 12 || j == 14)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 8:
                                if (j == 1)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 9:
                                if (j == 1)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            default: break;
                        }
                  
                        ws.Cells[i + sheetRowsCount, j] = dt.Rows[i - 1][j - 1];
                        
                    }
                }
                ws.Columns.AutoFit();

                //檢查是否有總頁 沒有則新增
                if (ws != null)
                    Marshal.ReleaseComObject(ws);

                foreach (Worksheet s in wb.Sheets)
                {
                    if (s.Name.Contains(ExecuteTime.ToString("yyyyMMdd當日全部")))
                    {
                        ws = s;
                        isNewSheet = false;
                        break;
                    }
                }
                if (isNewSheet)
                {
                    ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                    ws.Name = ExecuteTime.ToString("yyyyMMdd當日全部");
                }
                //已存在的話把內容刪掉重新寫入
                else
                {
                    ws.Cells.ClearContents();
                }


                //寫入總頁
                sheetRowsCount = 0;
                for (int i = 0; i < dtall.Columns.Count; i++)
                {
                    ws.Cells[1, i + 1] = dtall.Columns[i].ColumnName;
                    sheetRowsCount = 1;
                }

                for (int i = 1; i <= dtall.Rows.Count; i++)
                {
                    for (int j = 1; j <= dtall.Columns.Count; j++)
                    {
                        switch (pdftype)
                        {
                            case 1:
                                if (j == 10)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 2:
                                if (j == 1)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 6:
                                if (j == 1 || j == 2 || j == 3)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 7:
                                if (j == 1 || j == 11 || j == 12 || j == 14)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 8:
                                if (j == 1)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            case 9:
                                if (j == 1)
                                    ws.Cells[i + sheetRowsCount, j].Style.NumberFormat = "@";
                                break;
                            default: break;
                        }
                        ws.Cells[i + sheetRowsCount, j] = dtall.Rows[i - 1][j - 1];
                    }
                }
                ws.Columns.AutoFit();
                app.DisplayAlerts = false;
                wb.SaveAs(strFileFullPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                          Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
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

        public bool DoWriteUnpairTable(out string strErrorMessage, System.Data.DataTable dt, string strPath, DateTime ExecuteTime)
        {
            strErrorMessage = string.Empty;

            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            try
            {
                if (!File.Exists(strPath))
                {
                    wb = app.Workbooks.Add(System.Reflection.Missing.Value);

                    wb.SaveAs(strPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                              Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wb.Close(false, Missing.Value, Missing.Value);
                }
                wb = app.Workbooks.Open(strPath, Missing.Value, Missing.Value, Missing.Value
                              , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                             , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                            , Missing.Value, Missing.Value, Missing.Value);

                //建立一個新的分頁
                ws = (Worksheet)wb.Sheets.Add(wb.Sheets[1], Type.Missing, Type.Missing, Type.Missing);
                ws.Name = ExecuteTime.ToString("HHmm");

                //寫column name
                int sheetRowsCount = 0;
                for (int i = 0; i < dt.Columns.Count; i++)
                {
                    ws.Cells[1, i + 1] = dt.Columns[i].ColumnName;
                    sheetRowsCount = 1;
                }

                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    for (int j = 1; j <= dt.Columns.Count; j++)
                    {
                        if (j == 1)
                        {
                            ws.Cells[i + sheetRowsCount, j].NumberFormat = "@";
                        }
                        ws.Cells[i + sheetRowsCount, j] = dt.Rows[i - 1][j - 1];
                    }
                }
                ws.Columns.AutoFit();
                app.DisplayAlerts = false;
                wb.SaveAs(strPath, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange,
                          Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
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

        public bool GetCOASettings(string path, out System.Data.DataTable dtCOA, out string strErrorMessage)
        {
            strErrorMessage = string.Empty;
            dtCOA = new System.Data.DataTable();

            Application app = new Application();
            app.Visible = false;
            Workbook wb = null;
            Worksheet ws = null;
            Range range = null;
            try
            {
                wb = app.Workbooks.Open(path, Missing.Value, Missing.Value, Missing.Value
                                            , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                                            , Missing.Value, Missing.Value, Missing.Value, Missing.Value
                                            , Missing.Value, Missing.Value, Missing.Value);
                ws = (Worksheet)wb.Worksheets[1];
                ws.Name = "COA設定";

                //找使用過的range
                range = ws.UsedRange;

                object[,] values = (object[,])range.Value2;

                // View the values
                for (int i = 1; i <= values.GetLength(0); i++)
                {
                    if (i > 1)
                    {
                        DataRow dr = dtCOA.NewRow();
                        dtCOA.Rows.Add(dr);
                    }

                    for (int j = 1; j <= values.GetLength(1); j++)
                    {

                        if (i <= 1)
                        {
                            DataColumn dc = new DataColumn();
                            dc.ColumnName = values[i, j].ToString();
                            dtCOA.Columns.Add(dc);
                        }
                        else
                        {
                            dtCOA.Rows[i - 2][j - 1] = values[i, j];
                        }
                    }
                }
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

                if (range != null)
                {
                    Marshal.ReleaseComObject(range);
                }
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
