using ArichHelper.PDF;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Text.RegularExpressions;
using System.IO;
using IniParser.Model;
using ArichHelper.Enums;
using ArichHelper.Comm;
using System.Linq;
using logMessage.CommUiltility;
using logMessage.Enums;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.ExcelMethods;
using IniParser;
using Org.BouncyCastle.Asn1.Cmp;
using Accord.Math;
using ArichHelper.Model;


namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-產生發票")]
    public class PDFParserRecipt : CodeActivity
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
        [DisplayName("03. 發票Table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtReciptTest { get; set; }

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

            allTables.dtUnrecognize = context.GetValue(InOutArg_dtUnrecognize);
            allTables.InitalDt_Invoice();

            ExcelMethods.ExcelMethods excelmethod = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();

            comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"]; ;
            comModel.ReciptFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            comModel.strSOSettingsPath = comModel.ini_Data["Settings"]["SOSettings"];

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "發票單辨識開始");

            comModel.isError = excelmethod.GetSOSettings(comModel.strSOSettingsPath, out List<string> listSOSettings, out comModel.strErrorMessage);
            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
           
            try
            {
                //測試新發票20231102
                A3_Invoice a3_Invoice = new A3_Invoice(comModel, excelmethod, comp,logMessage, allTables);
                A3_Invoice_All InvoiceAll = new A3_Invoice_All(comModel, allTables, excelmethod);

                context.SetValue(OutArg_dtReciptTest, allTables.dtReciptTest);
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
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "發票單辨識完成");
            }
        }


        #region deprecated棄用
        //private static bool CheckCustomerNumber(ref string strCustomNumber, string strTextLine)
        //{
        //    if (new Regex("[客戶號]{3}").Match(strTextLine.Replace(" ", "")).Success)
        //    {
        //        string strRegex = "[0-9]{7}";
        //        Match m = new Regex(strRegex).Match(strTextLine.Replace(" ", ""));
        //        if (m.Success)
        //        {
        //            strCustomNumber = m.Value.Split(new string[] { @"\" }, StringSplitOptions.RemoveEmptyEntries).First();
        //            return true;
        //        }
        //    }
        //    return false;
        //}
        //private static bool CheckOrderNumber(ref string strOrderNumber, string strTextLine, List<string> listSettings)
        //{
        //    string strRegex = string.Empty;
        //    bool isReverse = false;

        //    foreach (string set in listSettings)
        //    {
        //        //有兩種可能 做兩次
        //        for (int i = 1; i <= 2; i++)
        //        {
        //            switch (i)
        //            {
        //                //英文字在前面
        //                case 1:
        //                    strRegex = "[0-9]{8}" + set;
        //                    isReverse = true;
        //                    break;
        //                case 2:
        //                    strRegex = set + "[0-9]{8}";
        //                    isReverse = false;
        //                    break;
        //            }

        //            Match m = new Regex(strRegex).Match(strTextLine);
        //            if (m.Success)
        //            {
        //                if (isReverse)
        //                {
        //                    string strpart1 = strOrderNumber = m.Value.Substring(0, 8);
        //                    string strpart2 = strOrderNumber = m.Value.Substring(8, 2);
        //                    strOrderNumber = strpart2 + strpart1;
        //                    return true;
        //                }
        //                else
        //                {
        //                    strOrderNumber = m.Value;
        //                    return true;
        //                }

        //            }
        //        }
        //    }
        //    return false;
        //}
        //private static bool CheckReciptNumber(ref string strReciptNumber, string strTextLine)
        //{
        //    if (iReciptType == 1)
        //    {
        //        if (new Regex("^[A-Z]{2}-[0-9]{8}").Match(strTextLine.Replace(" ", "")).Success)
        //        {
        //            string strRegex = "^[A-Z]{2}-[0-9]{8}";
        //            Match m = new Regex(strRegex).Match((strTextLine.Replace(" ", "")));
        //            if (m.Success)
        //            {
        //                strReciptNumber = m.Value.Replace("-", "");
        //                return true;
        //            }
        //            else
        //                return false;
        //        }
        //    }
        //    else if (iReciptType == 2)
        //    {
        //        if (strTextLine.Replace(" ", "").IndexOf("發票號碼") > -1)
        //        {
        //            string strRegex = "[A-Z]{2}[0-9]{8}";
        //            Match match = new Regex(strRegex).Match(strTextLine);
        //            if (match.Success)
        //            {
        //                strReciptNumber = match.Value;
        //                return true;
        //            }
        //            else
        //                return false;
        //        }
        //    }
        //    return false;
        //}
        #endregion


    }
}
