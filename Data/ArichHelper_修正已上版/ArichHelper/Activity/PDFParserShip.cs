using ArichHelper.Comm;
using ArichHelper.PDF;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Text.RegularExpressions;
using ArichHelper.Model;
using ArichHelper.Enums;
using IniParser.Model;
using System.IO;
using logMessage.CommUiltility;
using logMessage.Enums;
using System.Linq;
using System.Diagnostics;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.ExcelMethods;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-出貨")]
    public class PDFParserShip : CodeActivity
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
        [DisplayName("03. 出貨Table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtShipTest { get; set; }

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
            CommModel comModel = new CommModel();
            AllTables allTables = new AllTables();
            allTables.InitalDt_Ship(); //初始化

            IniData ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExcuteTime);
            allTables.dtUnrecognize = context.GetValue(InOutArg_dtUnrecognize);
            

            #region 各項設定
            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.strLogMessagePath = ini_Data["Settings"]["LogMessagePath"];
            comModel.LocalFolderPath = ini_Data["Settings"]["LocalFolderPath"];
            comModel.ShipFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.strFileToPath = ini_Data["Settings"]["FileToPath"];
            comModel.strSOSettingsPath = ini_Data["Settings"]["SOSettings"];

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            #endregion

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "出貨單辨識開始");

            comModel.isError = excelmethod.GetSOSettings(comModel.strSOSettingsPath, out List<string> strarraySOSettings, out comModel.strErrorMessage);
            allTables.strarraySOSettings = strarraySOSettings;
         

            //出貨檔的文字list

            DirectoryInfo d = new DirectoryInfo(comModel.ShipFromPath);
            FileInfo[] files = d.GetFiles("*.pdf");
            foreach (var file in files)
            {
                allTables.listShip = (PDFMethods.ReadTextFromPDF(file.FullName));
                allTables.dictShipFiles.Add(file.FullName, allTables.listShip);
            }
                       
            try
            {
                A2_ShipGood a2_ShipGood = new A2_ShipGood(comModel, excelmethod, comp, logMessage, allTables) ;
                A2_ShipGood_All ShipGoodAll = new A2_ShipGood_All(comModel, allTables, excelmethod);

                context.SetValue(OutArg_dtShipTest, allTables.dtShipTest);
                context.SetValue(InOutArg_dtUnrecognize, comModel.dtUnrecognize);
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
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "出貨單辨識完成");
            }
        }
    }
}
