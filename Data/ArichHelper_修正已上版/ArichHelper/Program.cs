using ArichHelper.Activity;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data;
using ArichHelper.Enums;
using ArichHelper.ExcelMethods;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using logMessage.Enums;
using System.IO;
using ArichHelper.Comm;
using ArichHelper.PDF;
using System.Runtime.Remoting.Contexts;
using IniParser.Model;
using ArichHelper.Model;
using logMessage.CommUiltility;
using Microsoft.Office.Interop.Excel;
using System.Activities;
using PdfiumViewer;
using static iTextSharp.text.pdf.AcroFields;
using Newtonsoft.Json;
using iTextSharp.xmp.impl.xpath;
using Org.BouncyCastle.Ocsp;
using static Org.BouncyCastle.Math.Primes;
using System.Activities.Expressions;
using System.Runtime;
using TesseractOCR.Pix;
using Newtonsoft.Json.Linq;
using Org.BouncyCastle.Utilities;
using Accord.Imaging.Filters;
using System.Diagnostics;
using System.Windows;

namespace ArichHelper
{
    public class Program
    {
        static void Main(string[] args)
        {

            #region 引用
            GetPickupNProducts getPickupNProducts = new GetPickupNProducts();
            PDFParserShip pDFParserShip = new PDFParserShip();
            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();
            PDFMethods pdfMethods = new PDFMethods();
            AllTables allTables = new AllTables();
            #endregion

            #region 設定參數 & 路徑
            CommModel comModel = new CommModel();
            comModel.strErrorMessage = string.Empty;
            comModel.time = DateTime.Now;
            comModel.isError = false;
            comModel.ini_Data = new IniData();
            LogMessageMethods logMessage = new LogMessageMethods();

            //是否最後一次，預設no
            if (args.Length != 0)
                comModel.isLast = args[0];
            else
                comModel.isLast = "no";

            //user 路徑
            comModel.strFolderPath = @"D:\RPA指定存放資料夾";
            comModel.strFileToPath = @"D:\檔案輸出";
            comModel.strShareFolderPath = @"D:\RPA指定存放資料夾";
            comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"] = @"D:\RPA指定存放資料夾";
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"] = @"D:\檔案輸出";
            comModel.strFileFromPool = comModel.ini_Data["Settings"]["LocalFolderPath"];
            comModel.strSOSettingsPath = comModel.ini_Data["Settings"]["SOSettings"] = @"D:\RPA指定存放資料夾\設定\出貨單號類型設定檔.xlsx";
            comModel.strLogMessagePath = @"D:\Log";
            comModel.CCFolderPath = @"D:\出貨通知(限PDF檔)";
            comModel.COASettings = @"D:\RPA指定存放資料夾\設定\COA設定檔.xlsx";
            comModel.COArootPath = @"D:\COA";
            comModel.EmailSettings = @"D:\RPA指定存放資料夾\設定\email\Email.xml";
            comModel.FileToPP = @"D:\PPC\ARH\PPSVR\Spool\Recive\RPA";
            comModel.FileToEmail = @"D:\PPC\ARH\PPSVR\Spool\Recive\EMAIL";

            //以下我的電腦測試路徑
            //comModel.strFolderPath = @"C:\Users\Public\Documents\RPA指定存放資料夾";
            //comModel.strFileToPath = @"C:\Users\Public\Documents\檔案輸出";
            //comModel.strShareFolderPath = @"C:\Users\Public\Documents\RPA指定存放資料夾";
            //comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"] = @"C:\Users\Public\Documents\RPA指定存放資料夾";
            //comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"] = @"C:\Users\Public\Documents\檔案輸出";
            //comModel.strFileFromPool = comModel.ini_Data["Settings"]["LocalFolderPath"];
            //comModel.strSOSettingsPath = comModel.ini_Data["Settings"]["SOSettings"] = @"C:\Users\Public\Documents\RPA指定存放資料夾\設定\出貨單號類型設定檔.xlsx";
            //comModel.strLogMessagePath = @"C:\Users\Public\Documents\Log";
            //comModel.CCFolderPath = @"C:\Users\Public\Documents\出貨通知(限PDF檔)";
            //comModel.COASettings = @"C:\Users\Public\Documents\RPA指定存放資料夾\設定\COA設定檔.xlsx";
            //comModel.COArootPath = @"C:\Users\Public\Documents\COA";
            //comModel.EmailSettings = @"C:\Users\Public\Documents\RPA指定存放資料夾\設定\email\Email.xml";
            //comModel.FileToPP = @"C:\Users\Public\Documents\PPC\ARH\PPSVR\Spool\Recive\RPA";
            //comModel.FileToEmail = @"C:\Users\Public\Documents\PPC\ARH\PPSVR\Spool\Recive\EMAIL";

            allTables.dtUnrecognize = CommUtility.CreateUnRecognizeTable(); //出貨 發票使用
            #endregion

            #region 建立五大天王 & Log 資料夾，移動檔案到已處理資料夾
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "建立檔案資料夾開始");

            if (!Directory.Exists(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(comModel.strFolderPath, "已處理", " 發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd")));
            // Debug Folder 20250305
            if (!Directory.Exists(System.IO.Path.Combine(comModel.strFolderPath, "Debug", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(comModel.strFolderPath, "Debug", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));

            // Copy Files For Debug Run 20250305
            var dir = Directory.GetFiles(comModel.strShareFolderPath);
            foreach (var item in dir)
            {
                if (Path.GetExtension(item.ToString()) == ".xml" || Path.GetExtension(item.ToString()) == ".pdf") { 
                    File.Copy(item.ToString(), Path.Combine(comModel.strFolderPath, "Debug", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), Path.GetFileName(item.ToString())));
                }
            }

            foreach (var item in dir)
            {
                var par = Directory.GetParent(item.ToString());
                if (item.ToString().Contains("撿貨") && Path.GetExtension(item.ToString()) == ".pdf")
                {
                    File.Copy(item.ToString(), Path.Combine(par.FullName, Path.GetFileName(item.ToString()).Split('_')[2]) + ".pdf", true);
                    File.Delete(item.ToString());
                }
                else if (item.ToString().Contains("撿貨"))
                {
                    File.Copy(item.ToString(), Path.Combine(par.FullName, Path.GetFileName(item.ToString()).Split('_')[2].Replace("-撿貨", "") + ".xml"), true);
                    File.Delete(item.ToString());
                }
            }
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "建立檔案資料夾完成");

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "移動檔案開始");
            comModel.isError = PDFMethods.DoClassification(comModel.strShareFolderPath, comModel.strFolderPath, out comModel.strErrorMessage, comModel.time);
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "移動檔案完成");
            #endregion

            #region 撿貨
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理撿貨單開始");

            allTables.InitalDt_Pic();
            comModel.PickFromPath = Path.Combine(comModel.strFileFromPool, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));

            #region  回寫撿貨報表
            comModel.PickupTablePath = Path.Combine(comModel.strFileToPath, "撿貨table", comModel.time.ToString("yyyyMMdd"));
            comModel.PickupProductPath = Path.Combine(comModel.strFileToPath, "撿貨單商品table", comModel.time.ToString("yyyyMMdd"));
            comModel.PickupSoPath = Path.Combine(comModel.strFileToPath, "撿貨SO對照table", comModel.time.ToString("yyyyMMdd"));

            A1_PickupGood a1_PickupGood = new A1_PickupGood(comModel, excelmethod, comp, logMessage, comModel.strLogMessagePath, allTables);
            A1_PickupGood_All pickupAll = new A1_PickupGood_All(comModel, allTables, excelmethod);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理撿貨單完成");
            #endregion

            #endregion

            #region 出貨
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理出貨單開始");

            comModel.ShipFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.isError = excelmethod.GetSOSettings(comModel.strSOSettingsPath, out List<string> strarraySOSettings, out comModel.strErrorMessage);
            allTables.strarraySOSettings = strarraySOSettings;
            if (comModel.isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                throw new Exception(comModel.strErrorMessage);
            }

            allTables.InitalDt_Ship();
            DirectoryInfo d = new DirectoryInfo(comModel.ShipFromPath);
            FileInfo[] files = d.GetFiles("*.pdf");
            foreach (var file in files)
            {
                allTables.listShip = (PDFMethods.ReadTextFromPDF(file.FullName));
                allTables.dictShipFiles.Add(file.FullName, allTables.listShip);
            }
            A2_ShipGood a2_ShipGood = new A2_ShipGood(comModel, excelmethod, comp, logMessage, allTables);
            A2_ShipGood_All ShipGoodAll = new A2_ShipGood_All(comModel, allTables, excelmethod);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理出貨單完成");
            #endregion

            #region 發票
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理發票開始");

            allTables.InitalDt_Invoice();
            comModel.ReciptFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            A3_Invoice a3_Invoice = new A3_Invoice(comModel, excelmethod, comp, logMessage, allTables);
            A3_Invoice_All InvoiceAll = new A3_Invoice_All(comModel, allTables, excelmethod);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理發票完成");
            #endregion

            #region 折讓
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理折讓單開始");

            allTables.InitalDt_Distcount();
            comModel.DiscountFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            d = new DirectoryInfo(comModel.DiscountFromPath);
            files = d.GetFiles("*.pdf");
            foreach (var file in files)
            {
                allTables.listDiscount = (PDFMethods.ReadTextFromPDF(file.FullName));
                allTables.dictDiscountFiles.Add(file.FullName, allTables.listDiscount);
            }
            A4_Discount a4Discount = new A4_Discount(comModel, excelmethod, comp, logMessage, allTables);
            A4_Discount_All DiscountAll = new A4_Discount_All(comModel, allTables, excelmethod);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理折讓單完成");
            #endregion

            #region 管藥
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理管藥單開始");

            allTables.InitalDt_CD();
            comModel.CDFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            d = new DirectoryInfo(comModel.CDFromPath);
            files = d.GetFiles("*.pdf");

            foreach (var file in files)
            {
                allTables.listCD = (PDFMethods.ReadTextFromPDF(file.FullName));
                allTables.dictCDFiles.Add(file.FullName, allTables.listCD);
            }
            A5_CD a5_CD = new A5_CD(comModel, excelmethod, comp, logMessage, allTables);
            A5_CD_All a5CD = new A5_CD_All(comModel, allTables, excelmethod);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "處理管藥單完成");
            #endregion

            #region 分割檔案
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "分割檔案開始");

            comModel.isError = pdfMethods.DoSplit2(allTables, comModel);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "分割檔案完成");
            #endregion

            #region 配對
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "配對檔案開始");


            //產生完整
            comModel.CompletedPath = System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            if (!Directory.Exists(comModel.CompletedPath))
                Directory.CreateDirectory(comModel.CompletedPath);

            //產生不完整
            comModel.inCompletedPath = System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            if (!Directory.Exists(comModel.inCompletedPath))
                Directory.CreateDirectory(comModel.inCompletedPath);

            allTables.InitalDt_Total();
            comModel.isError = Check4Items.DoCheck5items(allTables, comModel);
            if (comModel.isError )
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
            comModel.isError = Check4Items.DoCopyFileToCompleted(allTables, comModel);
            if (comModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
            comModel.isError = Check4Items.DoCopyFileToNotCompleted(allTables, comModel);
            if (comModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
            comModel.isError = CommUtility.DoWriteResultTable(comModel.strErrorMessage, allTables);
            if (comModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "配對檔案完成");
            #endregion

            #region 寫入各類總表  => 分要先寫入SplitFilePath
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtPickupTest, allTables.dtPickupAll, comModel.PickupTablePath, comModel.time, (int)EnumPdfType.Pickup);
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtPickupSOTest, allTables.dtPickupSOAll, comModel.PickupSoPath, comModel.time, (int)EnumPdfType.PickupSO);
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtPickupProductsTest, allTables.dtPickupProductsAll, comModel.PickupProductPath, comModel.time, (int)EnumPdfType.Products);

            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtShipTest, allTables.dtShipAll, comModel.ShipTablePath, comModel.time, (int)EnumPdfType.Ship);
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtReciptTest, allTables.dtReciptAll, comModel.ReciptTablePath, comModel.time, (int)EnumPdfType.Recipt);
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtDiscountTest, allTables.dtDiscountAll, comModel.DiscountTablePath, comModel.time, (int)EnumPdfType.Discount);
            comModel.isError = excelmethod.WriteToExcel(comModel.strErrorMessage, allTables.dtCDTest, allTables.dtCDAll, comModel.CDTablePath, comModel.time, (int)EnumPdfType.CD);

            #endregion

            #region 寫總表
            //產生明細表
            comModel.DetailReportPath = System.IO.Path.Combine(comModel.strFileToPath, "明細表", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.DetailReportPath))
                Directory.CreateDirectory(comModel.DetailReportPath);

            //產生總表
            comModel.TotalReportPath = System.IO.Path.Combine(comModel.strFileToPath, "總表", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.TotalReportPath))
                Directory.CreateDirectory(comModel.TotalReportPath);

            A9_TotalReportAll_DetailAll totalandDetaiAll = new A9_TotalReportAll_DetailAll(comModel, excelmethod, logMessage, allTables);


            #endregion

            #region 夾帶檔案
            ApproachFiles approachFiles = new ApproachFiles();
            approachFiles.ApproachFilesMethod(comModel, logMessage, allTables);
            #endregion

            #region MoveToPP
            MoveToPP moveToPP = new MoveToPP();
            moveToPP.MoveToPPMethod(comModel, allTables);
            #endregion

            using (StreamWriter sw = new StreamWriter(Path.Combine(comModel.strFileToPath, DateTime.Now.ToString("yyyyMMdd") + ".txt")))
            {
                sw.WriteLine("end");
            }
            Console.WriteLine("end");
            //MessageBox.Show("流程結束", "RPA");
        }
    }
}
