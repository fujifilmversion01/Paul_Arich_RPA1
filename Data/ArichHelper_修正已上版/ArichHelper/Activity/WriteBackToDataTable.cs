using ArichHelper.Model;
using IniParser.Model;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Data;
using System.IO;
using logMessage.CommUiltility;
using logMessage.Enums;
using ArichHelper.Enums;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.Comm;
using ArichHelper.ExcelMethods;
using System.Runtime.InteropServices;
using System.Windows;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-回寫table")]
    public sealed class WriteBackToDataTable : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 撿貨表(當次,含未完成)")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtPickupTest { get; set; }

        [Category("Input")]
        [DisplayName("02. 出貨表(當次,含未完成)")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtShipTest { get; set; }

        [Category("Input")]
        [DisplayName("03. 發票表(當次,含未完成)")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtReciptTest { get; set; }

        [Category("Input")]
        [DisplayName("04. 折讓表(當次,含未完成)")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtDiscountTest { get; set; }

        [Category("Input")]
        [DisplayName("05. 管藥表(當次,含未完成)")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtCDTest { get; set; }

        [Category("Input")]
        [DisplayName("06. 商品列表(全部)")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtPickupProducts { get; set; }

        [Category("Input")]
        [DisplayName("07. 撿貨SO對照表")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtPickupSO { get; set; }

        [Category("Input")]
        [DisplayName("08. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("09. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

        [Category("Output")]
        [DisplayName("10. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("11. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }


        protected override void Execute(CodeActivityContext context)
        {
            CommModel commModel = new CommModel();
            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();
            //ExcelMethods.ProductComparer comp = new ExcelMethods.ProductComparer();
            commModel.ini_Data = context.GetValue(InArg_iniData);
            commModel.time = context.GetValue(InArg_ExecuteTime);
            commModel.strFileToPath = commModel.ini_Data["Settings"]["FileToPath"];
            string strLogMessagePath = commModel.ini_Data["Settings"]["LogMessagePath"];
            commModel.isError = false;
            commModel.strErrorMessage = string.Empty;

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入各table開始");
            AllTables allTables = new AllTables();
            allTables.dtPickupTest = context.GetValue(InArg_dtPickupTest);
            allTables.dtPickupAll = CommUtility.CreatePickupTable();

            allTables.dtShipTest = context.GetValue(InArg_dtShipTest);
            allTables.dtShipAll = CommUtility.CreateShipTable();

            allTables.dtReciptTest = context.GetValue(InArg_dtReciptTest);
            allTables.dtReciptAll = CommUtility.CreateReciptTable();

            allTables.dtDiscountTest = context.GetValue(InArg_dtDiscountTest);
            allTables.dtDiscountAll = CommUtility.CreateDiscountTable();

            allTables.dtCDTest = context.GetValue(InArg_dtCDTest);
            allTables.dtCDAll = CommUtility.CreateCDTable();

            allTables.dtPickupProductsTest = context.GetValue(InArg_dtPickupProducts);
            allTables.dtPickupProductsAll = CommUtility.CreatePickupProductsTable();

            allTables.dtPickupSOTest = context.GetValue(InArg_dtPickupSO);
            allTables.dtPickupSOAll = CommUtility.CreatePickupSONumberTable();



            #region 確認位置是否存在
            commModel.PickupTablePath = Path.Combine(commModel.strFileToPath, "撿貨table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.PickupTablePath))
                Directory.CreateDirectory(commModel.PickupTablePath);
            commModel.ShipTablePath = System.IO.Path.Combine(commModel.strFileToPath, "出貨table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.ShipTablePath))
                Directory.CreateDirectory(commModel.ShipTablePath);
            commModel.ReciptTablePath = Path.Combine(commModel.strFileToPath, "發票table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.ReciptTablePath))
                Directory.CreateDirectory(commModel.ReciptTablePath);

            commModel.DiscountTablePath = System.IO.Path.Combine(commModel.strFileToPath, "折讓table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.DiscountTablePath))
                Directory.CreateDirectory(commModel.DiscountTablePath);

            commModel.CDTablePath = Path.Combine(commModel.strFileToPath, "管藥table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.CDTablePath))
                Directory.CreateDirectory(commModel.CDTablePath);

            commModel.PickupProductPath = Path.Combine(commModel.strFileToPath, "撿貨單商品table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.PickupProductPath))
                Directory.CreateDirectory(commModel.PickupProductPath);

            commModel.PickupSoPath = Path.Combine(commModel.strFileToPath, "撿貨SO對照table", commModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(commModel.PickupSoPath))
                Directory.CreateDirectory(commModel.PickupSoPath);
            #endregion
            /*
             1. 撿貨、出貨、折讓、管藥出貨都是當天累加式
             2. 發票每次都要合併上次未完成的
            */

            try
            {
                //撿貨
                A1_PickupGood_All pickupAll = new A1_PickupGood_All(commModel, allTables, excelmethod);

                //出貨
                A2_ShipGood_All ShipGoodAll = new A2_ShipGood_All(commModel, allTables, excelmethod);

                //發票
                A3_Invoice_All InvoiceAll=new A3_Invoice_All(commModel, allTables, excelmethod);

                //折讓
                A4_Discount_All DiscountAll = new A4_Discount_All(commModel, allTables, excelmethod);

                //管藥出貨
                A5_CD_All a5CD = new A5_CD_All(commModel, allTables, excelmethod);
            }
            catch (Exception ex)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);
                context.SetValue(OutArg_IsError, commModel.isError);
                context.SetValue(OutArg_strMessage, commModel.strErrorMessage);
            }

            //寫入各類總表

            #region 撿貨表、撿貨SO表、撿貨商品表
            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtPickupTest, allTables.dtPickupAll, commModel.PickupTablePath, commModel.time, (int)EnumPdfType.Pickup);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);

            //dtPickupSO 傳出去
            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtPickupSOTest, allTables.dtPickupSOAll, commModel.PickupSoPath, commModel.time, (int)EnumPdfType.PickupSO);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);


            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtPickupProductsTest, allTables.dtPickupProductsAll, commModel.PickupProductPath, commModel.time, (int)EnumPdfType.Products);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);
            #endregion


            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtShipTest, allTables.dtShipAll, commModel.ShipTablePath, commModel.time, (int)EnumPdfType.Ship);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);

            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtReciptTest, allTables.dtReciptAll, commModel.ReciptTablePath, commModel.time, (int)EnumPdfType.Recipt);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);

            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtDiscountTest, allTables.dtDiscountAll, commModel.DiscountTablePath, commModel.time, (int)EnumPdfType.Discount);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);

            commModel.isError = excelmethod.WriteToExcel(commModel.strErrorMessage, allTables.dtCDTest, allTables.dtCDAll, commModel.CDTablePath, commModel.time, (int)EnumPdfType.CD);
            if (commModel.isError)
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, commModel.strErrorMessage);

            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, commModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入各table結束");

        }
    }
}
