using ArichHelper.Comm;
using IniParser.Model;
using logMessage.CommUiltility;
using logMessage.Enums;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Data;
using System.IO;
using ArichHelper.Model;
using ArichHelper.ExcelMethods;
using System.Runtime.Remoting.Contexts;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-夾帶檔案")]
    public sealed class ApproachFiles : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("02. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

        [Category("Input")]
        [DisplayName("03. 商品內容Table")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtPickupProducts { get; set; }

        [Category("Input")]
        [DisplayName("04. 當次執行之撿貨單Table")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtPickup { get; set; }

        [Category("Input")]
        [DisplayName("05. 是否為最後一次")]
        [RequiredArgument]
        public InArgument<string> InArg_isLast { get; set; }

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
            //設定參數
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            LogMessageMethods logMessage = new LogMessageMethods();
            ExcelMethods.ExcelMethods excelMethods = new ExcelMethods.ExcelMethods();

            //讀取檔案
            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExecuteTime);
            allTables.dtPickupProductsAll = context.GetValue(InArg_dtPickupProducts);
            allTables.dtPickupTest = context.GetValue(InArg_dtPickup);
            comModel.isLast = context.GetValue(InArg_isLast);
            string strCOASettingPath = comModel.ini_Data["Settings"]["COASettings"];
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            string strCCFolderPath = comModel.ini_Data["Settings"]["CCFolderPath"];

            ApproachFilesMethod(comModel, logMessage, allTables);
            #region 改成下方method
            //try
            //{
            //    //紀錄
            //    logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "夾帶檔案開始");

            //    //確定檔案是否為pdf，如果不是則轉檔
            //    //檢查資料夾內的檔案是否都為pdf檔 如果不是則轉檔至pdf
            //    var approachfiles = Directory.GetFiles(strCCFolderPath);
            //    if (approachfiles.Count() > 0)
            //    {
            //        foreach (var file in approachfiles)
            //        {
            //            comModel.isError = CommUtility.CheckToPdf(file, out comModel.strErrorMessage);
            //            if (comModel.isError)
            //                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
            //        }

            //        //夾帶至完整的資料夾
            //        string strCompleteFolderPath = System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            //        if (Directory.Exists(strCompleteFolderPath))
            //            comModel.isError = CommUtility.CopyFileToPP(strCCFolderPath, strCompleteFolderPath, out comModel.strErrorMessage);
            //        if (comModel.isError)
            //            logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //        //夾帶至不完整的資料夾
            //        if (comModel.isLast.ToString().ToLower() == "yes")
            //        {
            //            string strUnCompleteFolderPath = System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            //            if (Directory.Exists(strUnCompleteFolderPath))
            //                comModel.isError = CommUtility.CopyFileToPP(strCCFolderPath, strUnCompleteFolderPath, out comModel.strErrorMessage);
            //            if (comModel.isError)
            //                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
            //        }

            //    }
            //    else
            //        logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "沒有夾帶檔案");


            //    //夾帶COA檔案給特定客戶
            //    //COA根目錄
            //    string strCOArootPath = comModel.ini_Data["Settings"]["COArootPath"];
            //    comModel.isError = excelMethods.GetCOASettings(strCOASettingPath, out DataTable dtCOA, out comModel.strErrorMessage);
            //    if (comModel.isError)
            //        logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //    comModel.isError = CommUtility.CopyCOAToPP(strCOArootPath, allTables.dtPickupProductsAll, allTables.dtPickupTest, dtCOA, comModel.isLast, out comModel.strErrorMessage);
            //    if (comModel.isError)
            //        logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //    //紀錄
            //    logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "夾帶檔案結束");
            //}
            //catch (Exception ex)
            //{
            //    comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
            //    comModel.isError = true;
            //    context.SetValue(OutArg_IsError, comModel.isError);
            //    context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            //}
            #endregion

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
        }


        public void ApproachFilesMethod(CommModel comModel , LogMessageMethods logMessage, AllTables allTables)
        {
            ExcelMethods.ExcelMethods excelMethods = new ExcelMethods.ExcelMethods();
            //comModel.CCFolderPath = comModel.ini_Data["Settings"]["CCFolderPath"];
            //comModel.COASettings = comModel.ini_Data["Settings"]["COASettings"];
            try
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "夾帶檔案開始");

                //確定檔案是否為pdf，如果不是則轉檔
                //檢查資料夾內的檔案是否都為pdf檔 如果不是則轉檔至pdf
                var approachfiles = Directory.GetFiles(comModel.CCFolderPath);
                if (approachfiles.Count() > 0)
                {
                    foreach (var file in approachfiles)
                    {
                        comModel.isError = CommUtility.CheckToPdf(file, out comModel.strErrorMessage);
                        if (comModel.isError)
                            logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                    }

                    //夾帶至完整的資料夾
                    string strCompleteFolderPath = System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
                    if (Directory.Exists(strCompleteFolderPath))
                        comModel.isError = CommUtility.CopyFileToPP(comModel.CCFolderPath, strCompleteFolderPath, out comModel.strErrorMessage);
                    if (comModel.isError)
                        logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

                    //夾帶至不完整的資料夾
                    if (comModel.isLast.ToString().ToLower() == "yes")
                    {
                        string strUnCompleteFolderPath = System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
                        if (Directory.Exists(strUnCompleteFolderPath))
                            comModel.isError = CommUtility.CopyFileToPP(comModel.CCFolderPath, strUnCompleteFolderPath, out comModel.strErrorMessage);
                        if (comModel.isError)
                            logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                    }

                }
                else
                    logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "沒有夾帶檔案");


                //夾帶COA檔案給特定客戶
                //COA根目錄
                //string strCOArootPath = comModel.ini_Data["Settings"]["COArootPath"];
                comModel.isError = excelMethods.GetCOASettings(comModel.COASettings, out DataTable dtCOA, out comModel.strErrorMessage);
                if (comModel.isError)
                    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

                comModel.isError = CommUtility.CopyCOAToPP(comModel.COArootPath, allTables.dtPickupProductsAll, allTables.dtPickupTest, dtCOA, comModel.isLast, out comModel.strErrorMessage);
                if (comModel.isError)
                    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "夾帶檔案結束");
            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                comModel.isError = true;
            }
        }
    }
}
