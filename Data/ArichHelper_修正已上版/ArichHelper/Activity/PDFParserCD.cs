using IniParser.Model;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Text.RegularExpressions;
using ArichHelper.Enums;
using ArichHelper.Comm;
using System.IO;
using ArichHelper.PDF;
using ArichHelper.ExcelMethods;
using System.Linq;
using logMessage.CommUiltility;
using logMessage.Enums;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.Model;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-管藥")]
    public class PDFParserCD : CodeActivity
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
        [DisplayName("03. 管藥Table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtCDTest { get; set; }

        [Category("In/Output")]
        [DisplayName("04. 未辨識出Table")]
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
            allTables.InitalDt_CD(); //初始化


            //參數
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            DataTable dtUnrecognize = context.GetValue(InOutArg_dtUnrecognize);
            if (dtUnrecognize.Rows.Count == 0 || dtUnrecognize == null)
                dtUnrecognize = CommUtility.CreateUnRecognizeTable();

            DateTime ExecuteTime = context.GetValue(InArg_ExcuteTime);

            allTables.dtCDTest = CommUtility.CreateCDTable();
            allTables.dtCDAll = CommUtility.CreateCDTable();
            allTables.dtCD = CommUtility.CreateCDTable();

            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();

            //來源資料夾位置
            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"];
            comModel.CDFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "管藥", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"));
            comModel.strSOSettingsPath = comModel.ini_Data["Settings"]["SOSettings"];
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "出貨單辨識開始");

            comModel.isError = excelmethod.GetSOSettings(comModel.strSOSettingsPath, out List<string> listSettings, out string strErrorMessage);
            allTables.strarraySOSettings = listSettings;
            comModel.strErrorMessage= strErrorMessage;

            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
            DirectoryInfo d = new DirectoryInfo(comModel.CDFromPath);
            FileInfo[] files = d.GetFiles("*.pdf");
            foreach (var file in files)
            {
                allTables.listCD = (PDFMethods.ReadTextFromPDF(file.FullName));
                allTables.dictCDFiles.Add(file.FullName, allTables.listCD);
            }
            //執行管藥
      

            try
            {

                A5_CD a5_CD = new A5_CD(comModel, excelmethod, comp, logMessage, allTables);
                A5_CD_All a5CD = new A5_CD_All(comModel, allTables, excelmethod);

                context.SetValue(OutArg_dtCDTest, allTables.dtCDTest);
                context.SetValue(InOutArg_dtUnrecognize, dtUnrecognize);
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, strErrorMessage);
            }
            finally
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "管藥單辨識完成");
            }

        }
    }
}
