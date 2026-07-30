using IniParser.Model;
using System.Activities;
using System.ComponentModel;
using logMessage.CommUiltility;
using System.IO;
using System;
using logMessage.Enums;
using ArichHelper.PDF;
using ArichHelper.Comm;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-分類檔案")]
    public sealed class Classification : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("02. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

        [Category("Output")]
        [DisplayName("03. 是否出錯")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_isError { get; set; }

        [Category("Output")]
        [DisplayName("04. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strErrorMessage { get; set; }


        protected override void Execute(CodeActivityContext context)
        {
            string strErrorMessage = string.Empty;
            bool isError = false;
            IniData ini_Data = context.GetValue(InArg_iniData);
            DateTime ExecuteTime = context.GetValue(InArg_ExecuteTime);

            string strLogMessagePath = ini_Data["Settings"]["LogMessagePath"];
            string strLocalFolderPath = ini_Data["Settings"]["LocalFolderPath"];
            string strShareFolderPath = ini_Data["Settings"]["ShareFolderPath"];

            //先回寫錯誤訊息和是否錯誤
            context.SetValue(OutArg_isError, isError);
            context.SetValue(OutArg_strErrorMessage, strErrorMessage);

            LogMessageMethods logMessage = new LogMessageMethods();
            if (!Directory.Exists(System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"))))
                Directory.CreateDirectory(System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd")));
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "開始分類PDF");

            //建立未處理、已處理資料夾, 建立檢、出、發、折、管藥五個資料夾
            if (!Directory.Exists(System.IO.Path.Combine(strLocalFolderPath, "已處理", "撿貨", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(strLocalFolderPath, "已處理", "撿貨", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(strLocalFolderPath, "已處理", "出貨", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(strLocalFolderPath, "已處理", "出貨", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(strLocalFolderPath, "已處理", " 發票", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(strLocalFolderPath, "已處理", "發票", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(strLocalFolderPath, "已處理", "折讓", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(strLocalFolderPath, "已處理", "折讓", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));
            if (!Directory.Exists(System.IO.Path.Combine(strLocalFolderPath, "已處理", "管藥", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"))))
                Directory.CreateDirectory(System.IO.Path.Combine(strLocalFolderPath, "已處理", "管藥", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));

            //讀取來源資料的每一個檔案並分類之本機端
            isError = PDFMethods.DoClassification(strShareFolderPath, strLocalFolderPath, out strErrorMessage, ExecuteTime);
            if (isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, strErrorMessage);
                context.SetValue(OutArg_isError, isError);
                context.SetValue(OutArg_strErrorMessage, strErrorMessage);
            }
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "分類PDF完成");

        }
       
    }
}
