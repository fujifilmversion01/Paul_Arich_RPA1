using ArichHelper.ExcelMethods;
using ArichHelper.Model;
using ArichHelper.PDF;
using IniParser.Model;
using logMessage.CommUiltility;
using logMessage.Enums;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Automation.Peers;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析- 分割來源pdf")]
    public class SplitPDFActivity : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("In/Output")]
        [DisplayName("02. 撿貨table")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtPickup { get; set; }

        [Category("In/Output")]
        [DisplayName("03. 出貨table")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtShip { get; set; }

        [Category("In/Output")]
        [DisplayName("04. 發票table")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtRecipt { get; set; }

        [Category("In/Output")]
        [DisplayName("05. 折讓table")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtDiscount { get; set; }

        [Category("In/Output")]
        [DisplayName("06. 管藥table")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtCD { get; set; }

        [Category("Input")]
        [DisplayName("07. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

        [Category("Output")]
        [DisplayName("08. 是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_isError { get; set; }

        [Category("Output")]
        [DisplayName("09. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strErrorMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {
            
            PDFMethods pdfMethods = new PDFMethods();
            LogMessageMethods logMessageMethods = new LogMessageMethods();
            AllTables allTables= new AllTables();
            CommModel comModel = new CommModel();

            comModel.ini_Data = context.GetValue(InArg_iniData);
            allTables.dtPickupTest = context.GetValue(InOutArg_dtPickup);
            allTables.dtShipTest = context.GetValue(InOutArg_dtShip);
            allTables.dtReciptTest = context.GetValue(InOutArg_dtRecipt);
            allTables.dtDiscountTest = context.GetValue(InOutArg_dtDiscount);
            allTables.dtCDTest = context.GetValue(InOutArg_dtCD);
            comModel.time = context.GetValue(InArg_ExecuteTime);

            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];

            comModel.strErrorMessage = string.Empty;
            //紀錄
            logMessageMethods.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "分割各類表單開始");

            comModel.isError = pdfMethods.DoSplit2(allTables, comModel);
            if (comModel.isError)
            {
                //紀錄
                logMessageMethods.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_isError, comModel.isError);
                context.SetValue(OutArg_strErrorMessage, comModel.strErrorMessage);
                //紀錄
                logMessageMethods.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "分割各類表單結束");
            }
            else
            {
                context.SetValue(InOutArg_dtPickup, allTables.dtPickupTest);
                context.SetValue(InOutArg_dtShip, allTables.dtShipTest);
                context.SetValue(InOutArg_dtRecipt, allTables.dtReciptTest);
                context.SetValue(InOutArg_dtDiscount, allTables.dtDiscountTest);
                context.SetValue(InOutArg_dtCD, allTables.dtCDTest);
                context.SetValue(OutArg_isError, comModel.isError);
                context.SetValue(OutArg_strErrorMessage, comModel.strErrorMessage);
                //紀錄
                logMessageMethods.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "分割各類表單結束");
            }
            
        }
    }
}
