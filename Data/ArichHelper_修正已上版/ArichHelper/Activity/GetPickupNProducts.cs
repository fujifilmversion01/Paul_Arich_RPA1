using ArichHelper.Comm;
using IniParser.Model;
using logMessage.CommUiltility;
using logMessage.Enums;
using Excel = Microsoft.Office.Interop.Excel;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Linq;
using System.Security;
using System.Text;
using System.Threading.Tasks;
using System.IO;
using System.Xml.Linq;
using ArichHelper.PDF;
using iTextSharp.text.pdf;
using Org.BouncyCastle.Asn1.X509;
using System.Globalization;
using ArichHelper.Enums;
using ArichHelper.ExcelMethods;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using Accord.Math;
using ArichHelper.Model;
using System.Windows;
using System.Data.SqlTypes;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-撿貨(新式表單)")]
    public class GetPickupNProducts : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("02. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExcuteTime { get; set; }

        [Category("Output")]
        [DisplayName("03. 撿貨Table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtPickup { get; set; } 

        [Category("Output")]
        [DisplayName("04. 商品Table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtPickupProducts { get; set; }

        [Category("Output")]
        [DisplayName("05. 撿貨SO對照表")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtPickupSO { get; set; }

        [Category("Output")]
        [DisplayName("06. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("07. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }


        protected override void Execute(CodeActivityContext context)
        {
            CommModel comModel = new CommModel();
            AllTables allTables = new AllTables();

            LogMessageMethods logMessage = new LogMessageMethods();
            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();
            comModel.ini_Data = context.GetValue(InArg_iniData);


            #region 各項設定
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            #endregion

            #region 時間
            comModel.time = context.GetValue(InArg_ExcuteTime);
            #endregion

       
            allTables.InitalDt_Pic();

            # region 大水槽的位置
            comModel.LocalFolderPath=comModel.strFileFromPool = comModel.ini_Data["Settings"]["LocalFolderPath"];

            #endregion

            #region log檔位置
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];
            #endregion

            # region 紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "撿貨單辨識開始");
            #endregion
          
            try
            {
                A1_PickupGood A1PickupGood = new A1_PickupGood(comModel, excelmethod, comp, logMessage, comModel.strLogMessagePath, allTables);
                A1_PickupGood_All a1_PickUpAll =new A1_PickupGood_All(comModel, allTables, excelmethod);

                context.SetValue(OutArg_dtPickup, allTables.dtPickupTest);  //與本次輸入有關
                context.SetValue(OutArg_dtPickupProducts, allTables.dtPickupProductsAll);  //商品表全部
                context.SetValue(OutArg_dtPickupSO, allTables.dtPickupSOTest); //與本次商品SO有關表
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "撿貨單辨識完成");
            }
            catch (Exception ex)
            {
                context.SetValue(OutArg_IsError, comModel.isError);
                comModel.strErrorMessage = ex.Message;
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
        }



    }
}
