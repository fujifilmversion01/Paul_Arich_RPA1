using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using ArichHelper.PDF;
using System.IO;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 ReadPDF")]
    public sealed class ReadPDF : CodeActivity
    {
        [DisplayName("01. 檔案來源目錄")]
        [Category("Input")]
        [RequiredArgument]
        public InArgument<string> InArg_strFolderPath { get; set; }

        [DisplayName("02. 檔案名稱")]
        [Category("Input")]
        [RequiredArgument]
        public InArgument<string> InArg_strFileName { get; set; }

        [DisplayName("03. 輸出List")]
        [Category("Output")]
        [RequiredArgument]
        public OutArgument<List<string>> OutArgu_listAllPages { get; set; }

        [DisplayName("04. 是否有出錯")]
        [Category("Output")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_isError { get; set; }

        [DisplayName("05. 錯誤訊息")]
        [Category("Output")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strErrorMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {
            string strMessage = string.Empty;
            bool isError = false;
            string strFolderPath = context.GetValue(InArg_strFolderPath);
            string strFileName = context.GetValue(InArg_strFileName);
            List<string> listResult = new List<string>();

            try
            {
                //沒有指定檔案就是資料夾內全部PDF類型檔案
                if (strFileName == string.Empty || strFileName is null)
                {
                    DirectoryInfo d = new DirectoryInfo(strFolderPath);
                    FileInfo[] Files = d.GetFiles("*.pdf");
                    foreach (var file in Files)
                    {
                        foreach (var content in PDFMethods.ReadTextFromPDF(file.FullName))
                        {
                            listResult.Add(content);
                        }
                    }
                }
                //有指定檔案就直接讀取
                else
                {
                    string strFullPath = strFolderPath + @"\" + strFileName;
                    listResult = PDFMethods.ReadTextFromPDF(strFullPath);
                }
            }
            catch (Exception ex)
            {
                strMessage = $"{ex.Message}, {ex.StackTrace}";
                isError = true;
                context.SetValue(OutArg_isError, isError);
                context.SetValue(OutArg_strErrorMessage, strMessage);
            }

            context.SetValue(OutArgu_listAllPages, listResult);
            context.SetValue(OutArg_isError, isError);
            context.SetValue(OutArg_strErrorMessage, strMessage);
        }
    }
}
