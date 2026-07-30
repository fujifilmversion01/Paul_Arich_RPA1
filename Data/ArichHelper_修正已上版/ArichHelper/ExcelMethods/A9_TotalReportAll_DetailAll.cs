using ArichHelper.Comm;
using ArichHelper.Enums;
using ArichHelper.Model;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using logMessage.CommUiltility;
using logMessage.Enums;
using Org.BouncyCastle.Asn1.Cms;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ArichHelper.ExcelMethods
{
    public class A9_TotalReportAll_DetailAll
    {
        public A9_TotalReportAll_DetailAll(CommModel comModel, ExcelMethods excelmethod,  LogMessageMethods logMessage, AllTables allTables)
        {
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入總表開始");

            string strUnpairPath = System.IO.Path.Combine(comModel.strFileToPath, "未辨識出", comModel.time.ToString("yyyyMMdd"));
         
            if (!Directory.Exists(strUnpairPath))
                Directory.CreateDirectory(strUnpairPath);
            strUnpairPath = System.IO.Path.Combine(strUnpairPath, "未辨識.xlsx");
            comModel.isError = excelmethod.DoWriteUnpairTable(out comModel.strErrorMessage, allTables.dtUnrecognize, strUnpairPath, comModel.time);
            if (comModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //明細表位置
             comModel.DetailReportPath = System.IO.Path.Combine(comModel.strFileToPath, "明細表", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.DetailReportPath))
                Directory.CreateDirectory(comModel.DetailReportPath);

            //20230406寫入當日全部明細表
            System.Data.DataTable dtTempDetailReport = CommUtility.CreateTotalDetailTable();
            allTables.dtDetailReportAll = CommUtility.CreateTotalDetailTable();
            comModel.isError = excelmethod.GetTotalTable(comModel.DetailReportPath, comModel.time, out dtTempDetailReport, out comModel.strErrorMessage, EnumPdfType.DetailReport);
            allTables.dtTempDetailReport = dtTempDetailReport;

            if (allTables.dtTempDetailReport.Rows.Count > 0)
            {
                if (allTables.dtTempDetailReport.AsEnumerable().Where(r => r["明細對應是否有完整"].ToString().ToLower() == "是").FirstOrDefault() != null)
                {
                    DataTable dtDetailReportWithTrue = (from dr in allTables.dtTempDetailReport.AsEnumerable()
                                                        where dr["明細對應是否有完整"].ToString().ToLower() == "是"
                                                        select dr).CopyToDataTable();

                    allTables.dtDetailReportAll = allTables.dtDetailReport.ToListDictionary().Union(dtDetailReportWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtDetailReportAll = allTables.dtDetailReport.Copy();
                }
            }
            else
            {
                allTables.dtDetailReportAll = allTables.dtDetailReport.Copy();
            }

            // 處理明細表重複問題 2024/09/09
            // 本次執行 Table
            // 先抓上一次全部
            DataTable dtDetailReportAllPrevious = new DataTable();
            bool isFirstSheet = false;
            var excelApp = new Excel.Application();
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;

            try
            {
                workbook = excelApp.Workbooks.Open(comModel.DetailReportPath + @"\明細表.xlsx");
                worksheet = workbook.Sheets[comModel.time.ToString("yyyyMMdd") + "當日全部"] as Excel.Worksheet;

                if (worksheet == null)
                {
                    dtDetailReportAllPrevious = allTables.dtDetailReportAll.Copy();
                    isFirstSheet = true;
                }
                else
                {
                    Excel.Range range = worksheet.UsedRange;
                    int rowCount = range.Rows.Count;
                    int colCount = range.Columns.Count;

                    // Add columns to DataTable
                    for (int col = 1; col <= colCount; col++)
                    {
                        dtDetailReportAllPrevious.Columns.Add(range.Cells[1, col].Value2.ToString());
                    }

                    // Add rows to DataTable
                    for (int row = 2; row <= rowCount; row++)
                    {
                        DataRow dataRow = dtDetailReportAllPrevious.NewRow();
                        for (int col = 1; col <= colCount; col++)
                        {
                            dataRow[col - 1] = range.Cells[row, col].Value2?.ToString() ?? string.Empty;
                        }
                        dtDetailReportAllPrevious.Rows.Add(dataRow);
                    }
                }
            }
            catch (System.Runtime.InteropServices.COMException) 
            {   
                Console.WriteLine("First Sheet Exception. Continue.");
                dtDetailReportAllPrevious = allTables.dtDetailReportAll.Copy();
                isFirstSheet = true;
            }
            finally
            {
                // Clean up
                if (workbook != null)
                {
                    workbook.Close(false);
                    Marshal.ReleaseComObject(workbook);
                }
                if (worksheet != null)
                {
                    Marshal.ReleaseComObject(worksheet);
                }
                excelApp.Quit();
                Marshal.ReleaseComObject(excelApp);
            }


            // 檢查上一次全部和本次是否一樣
            bool TwoDataTableAreSame = true;
            if (!isFirstSheet)
            {
                if (allTables.dtDetailReport.Rows.Count != dtDetailReportAllPrevious.Rows.Count || allTables.dtDetailReport.Columns.Count != dtDetailReportAllPrevious.Columns.Count)
                {
                    TwoDataTableAreSame = false;
                }
                else
                {
                    for (int i = 0; i < allTables.dtDetailReport.Rows.Count; i++)
                    {
                        for (int c = 0; c < allTables.dtDetailReport.Columns.Count; c++)
                        {
                            if (!Equals(allTables.dtDetailReport.Rows[i][c], dtDetailReportAllPrevious.Rows[i][c]))
                            {
                                TwoDataTableAreSame = false;
                            }
                        }
                    }
                }

                // 2024/09/09：兩張表不一樣，只取差異的部分
                // 2024/12/09：不完整的部分不刪除
                // 2024/12/10：不刪除但要 Distinct
                if (!TwoDataTableAreSame)
                {
                    for (int i = allTables.dtDetailReport.Rows.Count - 1; i >= 0; i--)
                    {
                        foreach (DataRow dr2 in dtDetailReportAllPrevious.Rows)
                        {
                            if (dr2["明細對應是否有完整"].ToString() == "是")
                                if (allTables.dtDetailReport.Rows[i]["撿貨單號"].ToString() == dr2["撿貨單號"].ToString() && allTables.dtDetailReport.Rows[i]["SOnumber"].ToString() == dr2["SOnumber"].ToString() && allTables.dtDetailReport.Rows[i]["明細對應是否有完整"].ToString() == "是")
                                {
                                    allTables.dtDetailReport.Rows[i].Delete();
                                    break;
                                }
                        }
                    }
                    allTables.dtTempDetailReport.AcceptChanges();
                }
                else
                {
                    // 兩張表一樣，就寫個空DataTable
                    allTables.dtTempDetailReport.Rows.Clear();
                }
            }
 
            // 去重複
            if (allTables.dtDetailReportAll.Rows.Count > 0)
                allTables.dtDetailReportAll = allTables.dtDetailReportAll.AsEnumerable().Distinct(DataRowComparer.Default).CopyToDataTable();

            if (allTables.dtDetailReport.Rows.Count > 0)
                allTables.dtDetailReport = allTables.dtDetailReport.AsEnumerable().Distinct(DataRowComparer.Default).CopyToDataTable();

            // End 2024/09/09

            //明細表
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtDetailReport, allTables.dtDetailReportAll, comModel.DetailReportPath, comModel.time, (int)EnumPdfType.DetailReport);
            if (comModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //20240108寫入當日全部總表
            //總表位置
            comModel.TotalReportPath = System.IO.Path.Combine(comModel.strFileToPath, "總表", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.TotalReportPath))
                Directory.CreateDirectory(comModel.TotalReportPath);

            System.Data.DataTable dtTempTotalReport = CommUtility.CreateTotalResultTable();
            allTables.dtTotalReportAll = CommUtility.CreateTotalResultTable();
            comModel.isError = excelmethod.GetTotalTable(comModel.TotalReportPath, comModel.time, out dtTempTotalReport, out comModel.strErrorMessage, EnumPdfType.TotalReport);
            allTables.dtTempTotalReport = dtTempTotalReport;

            if (allTables.dtTempTotalReport.Rows.Count > 0)
            {
                if (allTables.dtTempTotalReport.AsEnumerable().Where(r => r["是否有完整"].ToString().ToLower() == "是").FirstOrDefault() != null)
                {
                    DataTable dtTotalReportWithTrue = (from dr in dtTempDetailReport.AsEnumerable()
                                                       where dr["是否有完整"].ToString().ToLower() == "是"
                                                       select dr).CopyToDataTable();

                    allTables.dtTotalReportAll = allTables.dtTotalReport.ToListDictionary().Union(dtTotalReportWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtTotalReportAll = allTables.dtTotalReport.Copy();
                }

            }
            else
            {
                allTables.dtTotalReportAll = allTables.dtTotalReport.Copy();
            }
            //總表
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtTotalReport, allTables.dtTotalReportAll, comModel.TotalReportPath, comModel.time, (int)EnumPdfType.TotalReport);
            if (comModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入總表結束");
        }

    }
}
