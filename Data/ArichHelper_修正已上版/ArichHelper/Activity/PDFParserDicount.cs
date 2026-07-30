using ArichHelper.Comm;
using ArichHelper.PDF;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Text.RegularExpressions;
using ArichHelper.Model;
using System.Globalization;
using ArichHelper.Enums;
using IniParser.Model;
using System.IO;
using System.ServiceModel.Activities;
using logMessage.CommUiltility;
using logMessage.Enums;
using System.Linq;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.ExcelMethods;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-折讓")]
    public class PDFParserDicount : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        //2022-12-12正式開發調整為執行時間，不看各個PDF檔案內的時間
        [Category("Input")]
        [DisplayName("02. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExcuteTime { get; set; }

        [Category("Output")]
        [DisplayName("03. 折讓Table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtDiscountTest { get; set; }

        [Category("In/Output")]
        [DisplayName("04. 未辨識出的Table")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtUnrecognize { get; set; }

        [Category("Output")]
        [DisplayName("05. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("06. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {
            AllTables allTables = new AllTables();
            CommModel comModel = new CommModel();


            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExcuteTime);
            allTables.InitalDt_Distcount();

            allTables.dtUnrecognize = context.GetValue(InOutArg_dtUnrecognize);
            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();

            comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"]; ;
            comModel.DiscountFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            comModel.strSOSettingsPath = comModel.ini_Data["Settings"]["SOSettings"];

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "折讓單辨識開始");

            comModel.isError = excelmethod.GetSOSettings(comModel.strSOSettingsPath, out List<string> strarraySOSettings, out comModel.strErrorMessage);
            allTables.strarraySOSettings = strarraySOSettings;

            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }


            //折讓檔的文字list            
            DirectoryInfo d = new DirectoryInfo(comModel.DiscountFromPath);
            FileInfo[] files = d.GetFiles("*.pdf");
            foreach (var file in files)
            {
                allTables.listDiscount = (PDFMethods.ReadTextFromPDF(file.FullName));
                allTables.dictDiscountFiles.Add(file.FullName, allTables.listDiscount);
            }

            try
            {
                A4_Discount a4Discount = new A4_Discount(comModel, excelmethod, comp, logMessage, allTables);
                A4_Discount_All DiscountAll = new A4_Discount_All(comModel, allTables, excelmethod);

                context.SetValue(OutArg_dtDiscountTest, allTables.dtDiscountTest);
                context.SetValue(InOutArg_dtUnrecognize, allTables.dtUnrecognize);
            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
            finally
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "折讓單辨識完成");
            }
        }
    }
}
