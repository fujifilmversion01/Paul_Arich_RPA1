using System;
using System.Activities;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.ComponentModel;
using IniParser.Model;
using System.Data;
using ArichHelper.Comm;
using System.IO;
using logMessage.CommUiltility;
using logMessage.Enums;
using ArichHelper.PDF;
using ArichHelper.Enums;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.ExcelMethods;
using ArichHelper.Comm;
using Newtonsoft.Json;
using System.Threading;
using Accord.Math;
using ArichHelper.Model;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析-取得撿貨單號、商品")]
    public class PDFParserGetProductNumber : CodeActivity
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
        [DisplayName("03. 這批次的撿貨單內容")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtPickup { get; set; }

        [Category("Output")]
        [DisplayName("04. 撿貨單號、貨號、批號table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtPickupProducts { get; set; }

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
  
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExecuteTime);
            string strTessdataPath = comModel.ini_Data["Settings"]["TessdataPath"];
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            comModel.LocalFolderPath = comModel.ini_Data["Settings"]["LocalFolderPath"];

            DataTable dtPickup= context.GetValue(InArg_dtPickup);

            DataTable dtPickupProducts = CommUtility.CreatePickupProductsTable();


            ExcelMethods.ExcelMethods excelMethods = new ExcelMethods.ExcelMethods();
            ProductComparer comp = new ProductComparer();

            PDFMethods pdfMethods = new PDFMethods();

            LogMessageMethods logMessage = new LogMessageMethods();
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "商品表辨識開始");


            foreach (DataRow dr in dtPickup.Rows)
            {
                comModel.isError = pdfMethods.DoOCR2(out comModel.strErrorMessage, ref dtPickupProducts, strTessdataPath, dr);
            }

            #region 下一階段切割後加快OCR版本
            //int iCnt = 1;
            //foreach(DataRow dr in dtPickup.Rows)
            //{
            //    string strDRFileName = "";
            //    File.Copy(dr["FilePathFrom"].ToString(), dr["FilePathFrom"].ToString().Replace(".pdf", $"_AAAAAA_{iCnt}.aaa"), true);
            //    File.WriteAllText(strDRFileName, JsonConvert.SerializeObject(dr.ToArray()));
            //        iCnt++;


            //    comModel.isError = pdfMethods.DoOCR2(out comModel.strErrorMessage, ref dtPickupProducts, strTessdataPath, dr);
            //}

            //while(true)
            //{
            //    if(Directory.EnumerateFiles("", "DONE*.*").Count() == dtPickup.Rows.Count)
            //    {
            //        break;
            //    }
            //    Thread.Sleep(3000);
            //}
            //var arrAA = Directory.EnumerateFiles("", "*.aaa");
            //foreach (var a in arrAA)
            //    File.Delete(a);

            //foreach (DataRow dr in dtPickup.Rows)
            //{
            //    string strDRFileName = "";
            //    List<string> drNew = JsonConvert.DeserializeObject<List<string>>(File.ReadAllText(strDRFileName));
            //}
            #endregion

            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }

            //將重複的去掉
            if (dtPickupProducts.Rows.Count > 0)
                dtPickupProducts = dtPickupProducts.ToListDictionary().Distinct(comp).ToList().ToDataTable();

            string strPickupProductTablePath = System.IO.Path.Combine(comModel.strFileToPath, "撿貨單商品table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(strPickupProductTablePath))
                Directory.CreateDirectory(strPickupProductTablePath);


            dtPickupProducts.TableName = "本次商品table";


            context.SetValue(OutArg_dtPickupProducts, dtPickupProducts);
            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "商品表辨識結束");
        }
    }
}
