using ArichHelper.ExcelMethods;
using ArichHelper.Model;
using IniParser.Model;
using logMessage.CommUiltility;
using logMessage.Enums;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-移動檔案")]
    public sealed class MoveFiles : CodeActivity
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
        [DisplayName("03. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("04. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {
            CommModel comModel = new CommModel();
          

            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExecuteTime);

            comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"];
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];

            comModel.PickFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.ShipFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.ReciptFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.DiscountFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "折讓 ", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            comModel.CDFromPath = System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));

            DirectoryInfo d;
            FileInfo[] files;
            comModel.strErrorMessage = string.Empty;
            comModel.isError = false;

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "移動檔案開始");

            try
            {
                //撿貨
                d = new DirectoryInfo(comModel.PickFromPath);
                files = d.GetFiles("*.pdf");
                if (!Directory.Exists(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                    Directory.CreateDirectory(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                foreach (var file in files)
                {
                    File.Move(file.FullName, System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"),  comModel.time.ToString("HHmm"), file.Name));
                }
                //出貨
                d = new DirectoryInfo(comModel.ShipFromPath);
                files = d.GetFiles("*.pdf");
                if (!Directory.Exists(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                    Directory.CreateDirectory(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                foreach (var file in files)
                {
                    File.Move(file.FullName, System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), file.Name));
                }
                //發票
                d = new DirectoryInfo(comModel.ReciptFromPath);
                files = d.GetFiles("*.pdf");
                if (!Directory.Exists(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                    Directory.CreateDirectory(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                foreach (var file in files)
                {
                    File.Move(file.FullName, System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), file.Name));
                }
                //折讓
                d = new DirectoryInfo(comModel.DiscountFromPath);
                files = d.GetFiles("*.pdf");
                if (!Directory.Exists(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                    Directory.CreateDirectory(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                foreach (var file in files)
                {
                    File.Move(file.FullName, System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), file.Name));
                }
                //管藥
                d = new DirectoryInfo(comModel.CDFromPath);
                files = d.GetFiles("*.pdf");
                if (!Directory.Exists(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"))))
                    Directory.CreateDirectory(System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                foreach (var file in files)
                {
                    File.Move(file.FullName, System.IO.Path.Combine(comModel.LocalFolderPath, "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), file.Name));
                }
            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                comModel.isError = true;
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);

            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "移動檔案結束");
            
        }
    }
}
