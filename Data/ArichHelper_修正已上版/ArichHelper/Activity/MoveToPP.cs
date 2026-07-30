using Accord.Statistics.Distributions;
using ArichHelper.ExcelMethods;
using ArichHelper.Model;
using IniParser.Model;
using logMessage.CommUiltility;
using logMessage.Enums;
using System;
using System.Activities;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.Remoting.Contexts;
using System.Text;

namespace ArichHelper.Activity
{
    [DisplayName("久裕-移動檔案至PP")]
    public sealed class MoveToPP : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("02. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExcuteTime { get; set; }

        [Category("Input")]
        [DisplayName("03. 是否為最後一次")]
        [RequiredArgument]
        public InArgument<string> InArg_isLast { get; set; }

        [Category("Output")]
        [DisplayName("04. 是否失敗")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_isError { get; set; }

        [Category("Output")]
        [DisplayName("05. 執行失敗原因")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strErrorMessage { get; set; }



        protected override void Execute(CodeActivityContext context)
        {
            CommModel comModel = new CommModel();
            AllTables allTables = new AllTables();

            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExcuteTime);
            string isLast = context.GetValue(InArg_isLast).ToLower();
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "搬移完整檔案至pp指定資料夾開始");

            string strFolderCompletedFrom = System.IO.Path.Combine(comModel.ini_Data["Settings"]["FileToPath"], "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            string strFolderUnCompletedFrom = System.IO.Path.Combine(comModel.ini_Data["Settings"]["FileToPath"], "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            string strPPPDF = System.IO.Path.Combine(comModel.ini_Data["Settings"]["FileToPP"], "PDF");
            string strXMLPathFrom = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"], "設定");
            string strXMLPathTo = System.IO.Path.Combine(comModel.ini_Data["Settings"]["FileToPP"], "XML");

            #region old code
            //try
            //{
            //    //先確保目標資料夾存在
            //    if (!Directory.Exists(strPPPDF))
            //        Directory.CreateDirectory(strPPPDF);
            //    if (!Directory.Exists(strXMLPathTo))
            //        Directory.CreateDirectory(strXMLPathTo);
            //    if (!Directory.Exists(strFolderCompletedFrom))
            //        Directory.CreateDirectory(strFolderCompletedFrom);
            //    if (!Directory.Exists(strFolderUnCompletedFrom))
            //        Directory.CreateDirectory (strFolderUnCompletedFrom);

            //    //複製完整資料夾內的檔案至pp底下的pdf資料夾

            //    if (Directory.Exists(strFolderCompletedFrom))
            //    {
            //        string[] folders = Directory.GetDirectories(strFolderCompletedFrom);

            //        if (folders.Count() > 0)
            //        {
            //            //2023.3.8新版本會先取到依倉庫代碼-取貨編號的子資料夾
            //            foreach (var folder in folders)
            //            {
            //                string[] subfolders = Directory.GetDirectories(folder);

            //                if (subfolders.Count() > 0)
            //                {
            //                    //先處理子資料夾 並取的SONumber
            //                    foreach (var subfolder in subfolders)
            //                    {
            //                        string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString(), subfolder.Split('\\').Last().ToString());
            //                        if (!Directory.Exists(path))
            //                            Directory.CreateDirectory(path);

            //                        FileInfo[] otherfiles = new DirectoryInfo(subfolder).GetFiles("*.pdf");
            //                        foreach (var otherfile in otherfiles)
            //                        {
            //                            System.IO.File.Copy(otherfile.FullName, System.IO.Path.Combine(path, otherfile.Name), true);
            //                        }
            //                    }
            //                }


            //                //處理撿貨單和其他檔案
            //                FileInfo[] filesMains = new DirectoryInfo(folder).GetFiles("*.pdf");
            //                if (filesMains.Count() > 0)
            //                {
            //                    foreach (var fileMain in filesMains)
            //                    {
            //                        string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString());
            //                        if (!Directory.Exists(path))
            //                            Directory.CreateDirectory(path);
            //                        System.IO.File.Copy(fileMain.FullName, Path.Combine(path, fileMain.Name), true);
            //                    }
            //                }
            //            }
            //        }
            //    }
            //    //如果是最後一次, 則把不完整的部分也丟過去pp
            //    if (isLast == "yes")
            //    {
            //        if (Directory.Exists(strFolderUnCompletedFrom))
            //        {
            //            string[] folders = Directory.GetDirectories(strFolderUnCompletedFrom);

            //            //2023.3.8新版本會先取到依倉庫代碼-取貨編號的子資料夾
            //            foreach (var folder in folders)
            //            {
            //                string[] subfolders = Directory.GetDirectories(folder);

            //                //先處理子資料夾 並取的SONumber
            //                foreach (var subfolder in subfolders)
            //                {
            //                    string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString(), subfolder.Split('\\').Last().ToString());
            //                    if (!Directory.Exists(path))
            //                        Directory.CreateDirectory(path);

            //                    FileInfo[] otherfiles = new DirectoryInfo(subfolder).GetFiles("*.pdf");
            //                    foreach (var otherfile in otherfiles)
            //                    {
            //                        System.IO.File.Copy(otherfile.FullName, System.IO.Path.Combine(path, otherfile.Name), true);
            //                    }
            //                }

            //                //處理撿貨單和其他檔案
            //                FileInfo[] filesMains = new DirectoryInfo(folder).GetFiles("*.pdf");
            //                foreach (var fileMain in filesMains)
            //                {
            //                    string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString());
            //                    if (!Directory.Exists(path))
            //                        Directory.CreateDirectory(path);
            //                    System.IO.File.Copy(fileMain.FullName, Path.Combine(path, fileMain.Name), true);
            //                }
            //            }
            //        }
            //    }

            //    //複製XML檔案至PP底下的XML資料夾
            //    FileInfo[] files = new DirectoryInfo(strXMLPathFrom).GetFiles("*.xml");
            //    if (files.Count() > 0)
            //    {
            //        foreach (var file in files)
            //        {
            //            System.IO.File.Copy(file.FullName, System.IO.Path.Combine(strXMLPathTo, file.Name));
            //        }
            //    }

            //    //紀錄
            //    logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "搬移完整檔案至pp指定資料夾結束");
            //}
            //catch (Exception ex)
            //{
            //    comModel.isError = true;
            //    comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
            //    //紀錄
            //    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);

            //    context.SetValue(OutArg_isError, comModel.isError);
            //    context.SetValue(OutArg_strErrorMessage, comModel.strErrorMessage);
            //}
            #endregion

        }
        public void MoveToPPMethod(CommModel comModel, AllTables allTables)
        {

            LogMessageMethods logMessage = new LogMessageMethods();
            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "搬移完整檔案至pp指定資料夾開始");

            string strFolderCompletedFrom = System.IO.Path.Combine(comModel.ini_Data["Settings"]["FileToPath"], "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            string strFolderUnCompletedFrom = System.IO.Path.Combine(comModel.ini_Data["Settings"]["FileToPath"], "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));
            string strPPPDF = System.IO.Path.Combine(comModel.FileToPP, "PDF");
            string strXMLPathTo = System.IO.Path.Combine(comModel.FileToPP, "XML");
            string strXMLPathFrom = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"], "設定");
            string strEmailPath = comModel.FileToEmail;

            try
            {
                if (!Directory.Exists(strFolderCompletedFrom))
                    Directory.CreateDirectory(strFolderCompletedFrom);
                if (!Directory.Exists(strFolderUnCompletedFrom))
                    Directory.CreateDirectory(strFolderUnCompletedFrom);
                if (!Directory.Exists(strPPPDF))
                    Directory.CreateDirectory(strPPPDF);
                if (!Directory.Exists(strXMLPathTo))
                    Directory.CreateDirectory(strXMLPathTo);
                if (!Directory.Exists(strEmailPath))
                    Directory.CreateDirectory(strEmailPath);

                //複製完整資料夾內的檔案至pp底下的pdf資料夾
                if (Directory.Exists(strFolderCompletedFrom))
                {
                    string[] folders = Directory.GetDirectories(strFolderCompletedFrom);

                    if (folders.Count() > 0)
                    {
                        //2023.3.8新版本會先取到依倉庫代碼-取貨編號的子資料夾
                        foreach (var folder in folders)
                        {
                            string[] subfolders = Directory.GetDirectories(folder);

                            if (subfolders.Count() > 0)
                            {
                                //先處理子資料夾 並取的SONumber
                                foreach (var subfolder in subfolders)
                                {
                                    string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString(), subfolder.Split('\\').Last().ToString());
                                    if (!Directory.Exists(path))
                                        Directory.CreateDirectory(path);

                                    FileInfo[] otherfiles = new DirectoryInfo(subfolder).GetFiles("*.pdf");
                                    foreach (var otherfile in otherfiles)
                                    {
                                        System.IO.File.Copy(otherfile.FullName, System.IO.Path.Combine(path, otherfile.Name), true);
                                    }
                                }
                            }


                            //處理撿貨單和其他檔案
                            FileInfo[] filesMains = new DirectoryInfo(folder).GetFiles("*.pdf");
                            if (filesMains.Count() > 0)
                            {
                                foreach (var fileMain in filesMains)
                                {
                                    string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString());
                                    if (!Directory.Exists(path))
                                        Directory.CreateDirectory(path);
                                    System.IO.File.Copy(fileMain.FullName, Path.Combine(path, fileMain.Name), true);
                                }
                            }
                        }
                    }
                }
                //如果是最後一次, 則把不完整的部分也丟過去pp
                if (comModel.isLast == "yes")
                {
                    if (Directory.Exists(strFolderUnCompletedFrom))
                    {
                        string[] folders = Directory.GetDirectories(strFolderUnCompletedFrom);

                        //2023.3.8新版本會先取到依倉庫代碼-取貨編號的子資料夾
                        foreach (var folder in folders)
                        {
                            string[] subfolders = Directory.GetDirectories(folder);

                            //先處理子資料夾 並取的SONumber
                            foreach (var subfolder in subfolders)
                            {
                                string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString(), subfolder.Split('\\').Last().ToString());
                                if (!Directory.Exists(path))
                                    Directory.CreateDirectory(path);

                                FileInfo[] otherfiles = new DirectoryInfo(subfolder).GetFiles("*.pdf");
                                foreach (var otherfile in otherfiles)
                                {
                                    System.IO.File.Copy(otherfile.FullName, System.IO.Path.Combine(path, otherfile.Name), true);
                                }
                            }

                            //處理撿貨單和其他檔案
                            FileInfo[] filesMains = new DirectoryInfo(folder).GetFiles("*.pdf");
                            foreach (var fileMain in filesMains)
                            {
                                string path = System.IO.Path.Combine(strPPPDF, folder.Split('\\').Last().ToString());
                                if (!Directory.Exists(path))
                                    Directory.CreateDirectory(path);
                                System.IO.File.Copy(fileMain.FullName, Path.Combine(path, fileMain.Name), true);
                            }
                        }
                    }
                }

                //複製XML檔案至PP底下的XML資料夾
                FileInfo[] files = new DirectoryInfo(strXMLPathFrom).GetFiles("*.xml");
                if (files.Count() > 0)
                {
                    foreach (var file in files)
                    {
                        if (!File.Exists(System.IO.Path.Combine(strXMLPathTo, file.Name)))
                        {
                            System.IO.File.Copy(file.FullName, System.IO.Path.Combine(strXMLPathTo, file.Name));
                        }
                       
                    }
                }

                //複製明細表至PP底下的EMAIL資料夾
                if (File.Exists(System.IO.Path.Combine(comModel.strFileToPath, "明細表", comModel.time.ToString("yyyyMMdd"), "明細表.xlsx")))
                {
                    System.IO.File.Copy(System.IO.Path.Combine(comModel.strFileToPath, "明細表", comModel.time.ToString("yyyyMMdd"), "明細表.xlsx"), System.IO.Path.Combine(strEmailPath, "總表.xlsx"), true);
                }
                // EMAIL.XML
                if (File.Exists(comModel.EmailSettings))
                {
                    string EmailSettings = File.ReadAllText(comModel.EmailSettings);
                    EmailSettings = EmailSettings.Replace("__date__", DateTime.Now.ToString("yyyyMMdd-HHmm"));
                    File.WriteAllText(System.IO.Path.Combine(comModel.FileToEmail, "Email.xml"), EmailSettings);
                }

                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "搬移完整檔案至pp指定資料夾結束");
            }
            catch (Exception ex)
            {
                comModel.isError = true;
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
          
            }
        }
    }
}
