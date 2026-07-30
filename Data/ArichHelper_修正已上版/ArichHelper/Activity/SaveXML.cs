using IniParser.Model;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Data;
using logMessage.CommUiltility;
using logMessage.Enums;
using ArichHelper.Comm;
using System.IO;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-完整轉成XML")]
    public sealed class SaveXML : CodeActivity
    {

        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("02. 當次結果集Table")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtTotalReport { get; set; }

        [Category("Input")]
        [DisplayName("03. 撿貨單table")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtPickup { get; set; }

        [Category("Input")]
        [DisplayName("04. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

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
            //設定參數
            bool isError = false;
            string strErrorMessage = string.Empty;
            DateTime ExecuteTime = context.GetValue(InArg_ExecuteTime);
            List<string> listFolderName = new List<string>();
            LogMessageMethods logMessage = new LogMessageMethods();

            //讀取檔案
            IniData ini_Data = context.GetValue(InArg_iniData);
            DataTable dtTotalReport= context.GetValue(InArg_dtTotalReport);
            DataTable dtPickup = context.GetValue(InArg_dtPickup);
            string strXMLPath = ini_Data["Settings"]["XMLPath"];
            string strLogMessagePath = ini_Data["Settings"]["LogMessagePath"];

            try
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入xml開始");

                foreach(DataRow row in dtTotalReport.Rows)
                {
                    if (row.Field<bool>("isCompleted") == true)
                    {
                        DataRow drpick = dtPickup.AsEnumerable().Where(r => r.Field<string>("SOnumber") == row.Field<string>("SOnumber")).FirstOrDefault();
                        string strfoldername = drpick.Field<string>("Orinumber") + @"_" + drpick.Field<string>("PickupNumber") + @"_" + drpick.Field<string>("SOnumber");
                        listFolderName.Add(strfoldername);
                    }
                }

                //var Upload = dtTotalReport.AsEnumerable().Where(r => r.Field<bool>("isCompleted") == true).Select(c => c.Field<string>("SOnumber"));

                //DataTable dtUpload = new DataTable();
                //dtUpload.Columns.Add("SOnumber");

                //foreach (var s in Upload)
                //{
                //    DataRow dr = dtUpload.NewRow();
                //    dr[columnName: "SOnumber"] = s;

                //    dtUpload.Rows.Add(dr);
                //}

                strXMLPath = Path.Combine(strXMLPath, ExecuteTime.ToString("yyyyMMdd") + @".xml");

                isError = CommUtility.SaveXml(listFolderName, out strErrorMessage, strXMLPath, false);
                if (isError)
                    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, strErrorMessage);

                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "寫入xml結束");
            }
            catch(Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                isError = true;
                context.SetValue(OutArg_IsError, isError);
                context.SetValue(OutArg_strMessage, strErrorMessage);
            }

            context.SetValue(OutArg_IsError, isError);
            context.SetValue(OutArg_strMessage, strErrorMessage);
        }
    }
}
