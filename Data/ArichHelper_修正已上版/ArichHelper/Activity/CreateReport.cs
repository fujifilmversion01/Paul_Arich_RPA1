using ArichHelper.Comm;
using ArichHelper.Enums;
using ArichHelper.ExcelMethods;
using IniParser.Model;
using logMessage.CommUiltility;
using logMessage.Enums;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.Model;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-寫總表和未辨識表")]
    public sealed class CreateReport : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 未辨識出table")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtUnrecognize { get; set; }

        [Category("Input")]
        [DisplayName("02. 總表table")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtTotalReport { get; set; }

        [Category("Input")]
        [DisplayName("03. 明細表table")]
        [RequiredArgument]
        public InArgument<System.Data.DataTable> InArg_dtDetailReport { get; set; }

        [Category("Input")]
        [DisplayName("04. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("05. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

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
            AllTables allTables = new AllTables();
            CommModel comModel = new CommModel();

            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExecuteTime);
            allTables.dtTotalReport = context.GetValue(InArg_dtTotalReport);
            allTables.dtDetailReport = context.GetValue(InArg_dtDetailReport);
            allTables.dtUnrecognize = context.GetValue(InArg_dtUnrecognize);
            comModel.isError = false;
            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            string strErrorMessage = string.Empty;
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];

            try
            {
                LogMessageMethods logMessage = new LogMessageMethods();
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入總表開始");
                comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];

                A9_TotalReportAll_DetailAll totalandDetaiAll = new A9_TotalReportAll_DetailAll(comModel, excelmethod, logMessage, allTables);
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                comModel.isError = true;
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, strErrorMessage);
            }

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, strErrorMessage);
        }
    }
}
