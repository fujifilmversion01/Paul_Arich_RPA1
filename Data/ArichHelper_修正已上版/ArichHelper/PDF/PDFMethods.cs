using iTextSharp.text.pdf.parser;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using iTextSharp.text;
using ArichHelper.Model;
using System.Windows.Media.Animation;
using System.Diagnostics;
using System.Linq;
using System.Text.RegularExpressions;
using IniParser.Model;
using System.Data;
using PdfiumViewer;
using System.Drawing.Drawing2D;
using System.Drawing;
using System.Windows.Interop;
using TesseractOCR.Enums;
using TesseractOCR;
using Imaging = System.Drawing.Imaging;
using ArichHelper.Comm;
using System.Net.Http.Headers;
using System.Xml;
using logMessage.Enums;
using ArichHelper.ExcelMethods;

namespace ArichHelper.PDF
{
    public class PDFMethods
    {
        logMessage.CommUiltility.LogMessageMethods logMessage = new logMessage.CommUiltility.LogMessageMethods();

        //以list型態讀取PDF內容轉成文字
        public static List<string> ReadTextFromPDF(string strPdfPath)
        {
            if (false == File.Exists(strPdfPath))
                throw new FileNotFoundException(strPdfPath);

            var reader = new PdfReader(File.ReadAllBytes(strPdfPath));

            List<string> listPageOfContent = new List<string>();

            for (var pageNum = 1; pageNum <= reader.NumberOfPages; pageNum++)
            {
                ITextExtractionStrategy its = new LocationTextExtractionStrategy();
                string strText = PdfTextExtractor.GetTextFromPage(reader, pageNum, its);
                strText = Encoding.UTF8.GetString(ASCIIEncoding.Convert(Encoding.Default, Encoding.UTF8, Encoding.Default.GetBytes(strText)));
                listPageOfContent.Add(strText);
            }
            reader.Close();
            return listPageOfContent;
        }
        #region 舊code
        //public static bool DoSplit(string strPdfFullPathFrom, string strPdfOutputFullPath, PdfSplitObject PdfSplitObject, out string ErrorMessage)
        //{
        //    try
        //    {
        //        string fulloutputpath = System.IO.Path.Combine(strPdfOutputFullPath, PdfSplitObject.strFileName + ".pdf");
        //        //輸出位置
        //        if (!System.IO.Directory.Exists(strPdfOutputFullPath))
        //            Directory.CreateDirectory(strPdfOutputFullPath);

        //        using (PdfReader reader = new PdfReader(strPdfFullPathFrom))
        //        using (Document document = new Document())
        //        using (PdfCopy copy = new PdfCopy(document, new FileStream(fulloutputpath, FileMode.CreateNew)))
        //        {
        //            document.Open();
        //            for (int iPage = 1; iPage <= reader.NumberOfPages; iPage++)
        //            {
        //                if (iPage >= PdfSplitObject.iPageOfStart && iPage <= PdfSplitObject.iPageOfEnd)
        //                {
        //                    PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
        //                    copy.AddPage(pageTarget);
        //                }
        //            }
        //            document.Close();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        ErrorMessage = $"{ex.Message}, {ex.StackTrace}";
        //        return true;
        //    }

        //    ErrorMessage = string.Empty;
        //    return false;
        //}
        #endregion

        public bool DoSplit(ref DataTable dtPickup, DataTable dtShip, DataTable dtRecipt, DataTable dtDiscount, DataTable dtCD,
            List<PickupModelCompleted> listTotalReport, List<ShipModelCompleted> listDetailReport, IniData ini_Data, DateTime ExecuteTime, out string strErrorMessage)
        {
            //int index = 0;
            string strFileToPath = ini_Data["Settings"]["FileToPath"];
            string strFileFromPath = string.Empty;
            string strFileToFullPath1 = string.Empty;
            string strFileToFullPath2 = string.Empty;
            string strLogMessagePath = System.IO.Path.Combine(ini_Data["Settings"]["LogMessagePath"], ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx");
            strErrorMessage = string.Empty;
            //根據list中完整的開始分割
            try
            {
                //撿貨單結果list開始分割
                foreach (var list in listTotalReport.Where(item => item.isCompleted == true))
                {
                    //分割撿貨
                    var dtPickuprows = dtPickup.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber);
                    if (dtPickuprows.Count() != 0)
                    {
                        //Console.WriteLine(string.Format("分割撿貨"));
                        foreach (DataRow dr in dtPickuprows)
                        {
                            //strFileToFullPath1 = System.IO.Path.Combine(strFileToPath, "完整", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"),
                            //    dr.Field<string>("Orinumber") + "_" + dr.Field<string>("PickupNumber") + "_" + dr.Field<string>("SOnumber"));

                            /*20230301需求變更調整資料夾命名方式
                             * 1.撿貨單自己獨立出來一個頁面
                             * 2.最上層改為倉庫代碼_撿貨單號(資料夾)
                             * 3.撿貨單號_sonumber(資料夾) 包含 出貨單 or 管制藥品出貨單、發票、折讓
                            */
                            strFileToFullPath1 = System.IO.Path.Combine(strFileToPath, "完整", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"),
                                dr["Orinumber"].ToString() + "_" + dr["PickupNumber"].ToString());

                            if (!Directory.Exists(strFileToFullPath1))
                                Directory.CreateDirectory(strFileToFullPath1);

                            strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["PickupNumber"].ToString() + ".pdf");

                            using (PdfReader reader = new PdfReader(dr["FilePathFrom"].ToString()))
                            using (Document document = new Document())
                            using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                            {
                                document.Open();
                                for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                                {
                                    PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                                    copy.AddPage(pageTarget);
                                }
                                document.Close();
                            }
                            dtPickuprows.FirstOrDefault()[columnName: "FilePathTo"] = strFileToFullPath2;

                            //建立一個放出貨、發票、折讓的資料夾
                            strFileToFullPath1 = System.IO.Path.Combine(strFileToFullPath1, dr["PickupNumber"].ToString() + "_" + dr["SOnumber"].ToString());
                            if (!Directory.Exists(strFileToFullPath1))
                                Directory.CreateDirectory(strFileToFullPath1);

                        }
                    }
                }

                foreach (var list in listDetailReport.Where(item => item.isCompleted == true))
                {
                    var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(strFileToPath, "完整", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));
                    var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                    strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);
                    //分割出貨
                    var dtShiprows = dtShip.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber);
                    if (dtShiprows.Count() != 0)
                    {
                        foreach (DataRow dr in dtShiprows)
                        {
                            //Console.WriteLine(string.Format("分割出貨"));
                            strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("SOnumber") + "_" + "出貨.pdf");

                            using (PdfReader reader = new PdfReader(dr["FilePath"].ToString()))
                            using (Document document = new Document())
                            using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                            {
                                document.Open();
                                for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                                {
                                    PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                                    copy.AddPage(pageTarget);
                                }
                                document.Close();
                            }
                        }
                    }
                    //分割發票
                    var dtReciptAllrows = dtRecipt.AsEnumerable().Where(r => r["SOnumber"].ToString().Equals(list.strSOnumber));
                    if (dtReciptAllrows.Count() != 0)
                    {
                        foreach (DataRow dr in dtReciptAllrows)
                        {
                            //Console.WriteLine(string.Format("分割發票"));
                            strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_" + "發票.pdf");

                            string Recipttype = dr["Recipttype"].ToString();
                            //if(false == int.TryParse(Recipttype, out _))
                            //{
                            //    strErrorMessage = $"!!!!!!!!!!!!!!";
                            //    continue;
                            //}
                            using (PdfReader reader = new PdfReader(dr["FilePath"].ToString()))
                            using (Document document = new Document())
                            using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                            {
                                document.Open();
                                for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                                {
                                    PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                                    copy.AddPage(pageTarget);
                                }
                                document.Close();
                            }
                        }
                    }
                    //分割折讓
                    var dtDiscountrows = dtDiscount.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber);
                    if (dtDiscountrows.Count() != 0)
                    {
                        foreach (DataRow dr in dtDiscountrows)
                        {
                            //Console.WriteLine(string.Format("分割折讓"));
                            strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_" + "折讓.pdf");

                            using (PdfReader reader = new PdfReader(dr["FilePath"].ToString()))
                            using (Document document = new Document())
                            using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                            {
                                document.Open();
                                for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                                {
                                    PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                                    copy.AddPage(pageTarget);
                                }
                                document.Close();
                            }
                        }
                    }
                    //分割CD
                    var dtCDrows = dtCD.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber);
                    if (dtCDrows.Count() != 0)
                    {
                        int fileindex = 0;
                        foreach (DataRow dr in dtCDrows)
                        {
                            fileindex++;

                            if (fileindex >= 2)
                            {
                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_" + $"_{fileindex - 1}" + "_管藥.pdf");
                            }
                            else
                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_" + "管藥.pdf");
                            using (PdfReader reader = new PdfReader(dr["FilePath"].ToString()))
                            using (Document document = new Document())
                            using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                            {
                                document.Open();
                                for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                                {
                                    PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                                    copy.AddPage(pageTarget);
                                }
                                document.Close();
                            }
                        }
                    }

                    #region 舊code
                    //    //成功的
                    //    if (listTotalReport.Where(item => item.isCompleted == true).Any())
                    //{
                    //    foreach (var list in listTotalReport.Where(item => item.isCompleted == true))
                    //    {
                    //        //分割撿貨
                    //        var dtPickuprows = dtPickup.AsEnumerable().Where(r => r.Field<string>("PickupNumber") == list.strPickupNumber);
                    //        if (dtPickuprows.Count() != 0)
                    //        {
                    //            //Console.WriteLine(string.Format("分割撿貨"));
                    //            foreach (DataRow dr in dtPickuprows)
                    //            {
                    //                //strFileToFullPath1 = System.IO.Path.Combine(strFileToPath, "完整", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"),
                    //                //    dr.Field<string>("Orinumber") + "_" + dr.Field<string>("PickupNumber") + "_" + dr.Field<string>("SOnumber"));

                    //                /*20230301需求變更調整資料夾命名方式
                    //                 * 1.撿貨單自己獨立出來一個頁面
                    //                 * 2.最上層改為倉庫代碼_撿貨單號(資料夾)
                    //                 * 3.撿貨單號_sonumber(資料夾) 包含 出貨單 or 管制藥品出貨單、發票、折讓
                    //                */
                    //                strFileToFullPath1 = System.IO.Path.Combine(strFileToPath, "完整", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"),
                    //                    dr.Field<string>("Orinumber") + "_" + dr.Field<string>("PickupNumber"));

                    //                if (!Directory.Exists(strFileToFullPath1))
                    //                    Directory.CreateDirectory(strFileToFullPath1);

                    //                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("PickupNumber") + ".pdf");

                    //                using (PdfReader reader = new PdfReader(dr.Field<string>("FilePathFrom")))
                    //                using (Document document = new Document())
                    //                using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                    //                {
                    //                    document.Open();
                    //                    for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                    //                    {
                    //                        PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                    //                        copy.AddPage(pageTarget);
                    //                    }
                    //                    document.Close();
                    //                }
                    //                dtPickuprows.FirstOrDefault()[columnName: "FilePathTo"] = strFileToFullPath2;

                    //                //建立一個放出貨、發票、折讓的資料夾
                    //                strFileToFullPath1 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("PickupNumber") + "_" + dr.Field<string>("SOnumber"));
                    //                if (!Directory.Exists(strFileToFullPath1))
                    //                    Directory.CreateDirectory(strFileToFullPath1);
                    //            }
                    //        }
                    //    }
                    //}
                    ////失敗的更新原本的path為完整後
                    ////else if (listTotalReport.Where(item => item.isCompleted == false).Any())
                    ////{
                    ////    foreach(var list in listTotalReport.Where(item => item.isCompleted == false))
                    ////    {
                    ////        if (dtPickup.AsEnumerable().Where(r => r.Field<string>("PickupNumber") == list.strPickupNumber).Any())
                    ////        {
                    ////            foreach(DataRow dr in dtPickup.Rows)
                    ////            {
                    ////                string filename = dr.Field<string>("FilePathFrom").Split('\\').Last();
                    ////                strFileToFullPath1 = System.IO.Path.Combine(strLocalFolderPath, "已處理", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"), "撿貨", filename);
                    ////                if (!Directory.Exists(strFileToFullPath1))
                    ////                {
                    ////                    Directory.CreateDirectory(strFileToFullPath1);
                    ////                }
                    ////                if (dr["PickupNumber"].ToString() == list.strPickupNumber)
                    ////                {
                    ////                    dr["FilePathFrom"] = strFileToFullPath1;
                    ////                    break;
                    ////                }
                    ////            }
                    ////        }
                    ////    }
                    ////}

                    ////其他單子
                    //if (listDetailReport.Where(item => item.isCompleted == true).Any())
                    //{
                    //    foreach (var list in listDetailReport.Where(item => item.isCompleted == true))
                    //    {
                    //        var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(strFileToPath, "完整", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm")));
                    //        var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                    //        strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);
                    //        //分割出貨
                    //        var dtShiprows = dtShip.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber);
                    //        if (dtShiprows.Count() != 0)
                    //        {
                    //            foreach (DataRow dr in dtShiprows)
                    //            {
                    //                //Console.WriteLine(string.Format("分割出貨"));
                    //                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("SOnumber") + "_" + "出貨.pdf");

                    //                using (PdfReader reader = new PdfReader(dr.Field<string>("FilePath")))
                    //                using (Document document = new Document())
                    //                using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                    //                {
                    //                    document.Open();
                    //                    for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                    //                    {
                    //                        PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                    //                        copy.AddPage(pageTarget);
                    //                    }
                    //                    document.Close();
                    //                }
                    //            }
                    //        }
                    //        //分割發票
                    //        var dtReciptAllrows = dtRecipt.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber);
                    //        if (dtReciptAllrows.Count() != 0)
                    //        {
                    //            foreach (DataRow dr in dtReciptAllrows)
                    //            {
                    //                //Console.WriteLine(string.Format("分割發票"));
                    //                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("SOnumber") + "_" + "發票.pdf");

                    //                if (dr.Field<Int16>("Recipttype") == 2)
                    //                {
                    //                    using (PdfReader reader = new PdfReader(dr.Field<string>("FilePath")))
                    //                    using (Document document = new Document())
                    //                    using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                    //                    {
                    //                        document.Open();
                    //                        for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                    //                        {
                    //                            PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                    //                            copy.AddPage(pageTarget);
                    //                        }
                    //                        document.Close();
                    //                    }
                    //                }
                    //                else if (dr.Field<Int16>("Recipttype") == 1)
                    //                {
                    //                    string sourcepath = dr.Field<string>("FilePath").ToString().ToLower();
                    //                    string targetpath = strFileToFullPath2;
                    //                    System.IO.File.Copy(sourcepath, targetpath, true);
                    //                }
                    //            }
                    //        }
                    //        //分割折讓
                    //        var dtDiscountrows = dtDiscount.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber);
                    //        if (dtDiscountrows.Count() != 0)
                    //        {
                    //            foreach (DataRow dr in dtDiscountrows)
                    //            {
                    //                //Console.WriteLine(string.Format("分割折讓"));
                    //                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("SOnumber") + "_" + "折讓.pdf");

                    //                using (PdfReader reader = new PdfReader(dr.Field<string>("FilePath")))
                    //                using (Document document = new Document())
                    //                using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                    //                {
                    //                    document.Open();
                    //                    for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                    //                    {
                    //                        PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                    //                        copy.AddPage(pageTarget);
                    //                    }
                    //                    document.Close();
                    //                }
                    //            }
                    //        }
                    //        //分割CD
                    //        var dtCDrows = dtCD.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber);
                    //        if (dtCDrows.Count() != 0)
                    //        {
                    //            Console.WriteLine(string.Format("分割管藥"));
                    //            int fileindex = 0;
                    //            foreach (DataRow dr in dtCDrows)
                    //            {
                    //                fileindex++;

                    //                if (fileindex >= 2)
                    //                {
                    //                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("SOnumber") + "_" + "管藥" + $"_{fileindex - 1}.pdf");
                    //                }
                    //                else
                    //                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr.Field<string>("SOnumber") + "_" + "管藥.pdf");
                    //                using (PdfReader reader = new PdfReader(dr.Field<string>("FilePath")))
                    //                using (Document document = new Document())
                    //                using (PdfCopy copy = new PdfCopy(document, new FileStream(strFileToFullPath2, FileMode.CreateNew)))
                    //                {
                    //                    document.Open();
                    //                    for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                    //                    {
                    //                        PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                    //                        copy.AddPage(pageTarget);
                    //                    }
                    //                    document.Close();
                    //                }
                    //            }
                    //        }
                    //    }
                    //}
                    //else if (listDetailReport.Where(item => item.isCompleted == false).Any())
                    //{
                    //    foreach (var list in listDetailReport.Where(item => item.isCompleted == false))
                    //    {
                    //        //出貨修改來源
                    //        if (dtShip.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber).Any())
                    //        {
                    //            foreach (DataRow dr in dtShip.Rows)
                    //            {
                    //                string filename = dr.Field<string>("Filepath").Split('\\').Last();
                    //                strFileToFullPath1 = System.IO.Path.Combine(strLocalFolderPath, "已處理", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"), "出貨", filename);
                    //                if (!Directory.Exists(strFileToFullPath1))
                    //                {
                    //                    Directory.CreateDirectory(strFileToFullPath1);
                    //                }

                    //                if (dr["SOnumber"].ToString() == list.strSOnumber)
                    //                {
                    //                    dr["Filepath"] = strFileToFullPath1;
                    //                    break;
                    //                }
                    //            }
                    //        }
                    //        //發票修改來源
                    //        if (dtRecipt.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber).Any())
                    //        {
                    //            foreach (DataRow dr in dtRecipt.Rows)
                    //            {
                    //                string filename = dr.Field<string>("Filepath").Split('\\').Last();
                    //                strFileToFullPath1 = System.IO.Path.Combine(strLocalFolderPath, "已處理", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"), "發票", filename);
                    //                if (!Directory.Exists(strFileToFullPath1))
                    //                {
                    //                    Directory.CreateDirectory(strFileToFullPath1);
                    //                }
                    //                if (dr["SOnumber"].ToString() == list.strSOnumber)
                    //                {
                    //                    dr["Filepath"] = strFileToFullPath1;
                    //                    break;
                    //                }
                    //            }
                    //        }
                    //        //折讓修改來源
                    //        if(dtDiscount.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber).Any())
                    //        {
                    //            foreach (DataRow dr in dtDiscount.Rows)
                    //            {
                    //                string filename = dr.Field<string>("Filepath").Split('\\').Last();
                    //                strFileToFullPath1 = System.IO.Path.Combine(strLocalFolderPath, "已處理", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"), "折讓", filename);
                    //                if (!Directory.Exists(strFileToFullPath1))
                    //                {
                    //                    Directory.CreateDirectory(strFileToFullPath1);
                    //                }
                    //                if (dr["SOnumber"].ToString() == list.strSOnumber)
                    //                {
                    //                    dr["Filepath"] = strFileToFullPath1;
                    //                    break;
                    //                }
                    //            }
                    //        }
                    //        //CD修改來源
                    //        if (dtCD.AsEnumerable().Where(r => r.Field<string>("SOnumber") == list.strSOnumber).Any())
                    //        {
                    //            foreach (DataRow dr in dtCD.Rows)
                    //            {
                    //                string filename = dr.Field<string>("Filepath").Split('\\').Last();
                    //                strFileToFullPath1 = System.IO.Path.Combine(strLocalFolderPath, "已處理", ExecuteTime.ToString("yyyyMMdd"), ExecuteTime.ToString("HHmm"), "管藥", filename);
                    //                if (!Directory.Exists(strFileToFullPath1))
                    //                {
                    //                    Directory.CreateDirectory(strFileToFullPath1);
                    //                }
                    //                if (dr["SOnumber"].ToString() == list.strSOnumber)
                    //                {
                    //                    dr["Filepath"] = strFileToFullPath1;
                    //                    break;
                    //                }
                    //            }
                    //        }
                    //    }
                    //}
                    #endregion
                }
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }

            return false;
        }



        public bool DoSplit2(AllTables allTables, CommModel comModel)
        {
            comModel.strErrorMessage = string.Empty;
            string strSplitFilePathRoot = string.Empty;
            string strSplitFilePath = string.Empty;
            try
            {
                //處理撿貨單
                strSplitFilePathRoot = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"].ToString(), "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), "分割後");
                if (!Directory.Exists(strSplitFilePathRoot))
                    Directory.CreateDirectory(strSplitFilePathRoot);

                foreach (DataRow dr in allTables.dtPickup.Rows)
                {
                    //切割後的pdf放在已處理的分割後
                    strSplitFilePath = System.IO.Path.Combine(strSplitFilePathRoot, dr["PickupNumber"].ToString() + "_撿貨.pdf");

                    //2023-12/19改版，撿貨單不用分割，改檔名後轉至分割後資料夾即可
                    //將table裡面的splitfilepath改為這個路徑
                    dr["SplitFilePath"] = strSplitFilePath;

                    //把總表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtPickupAll.AsEnumerable().Where(x => x["PickupNumber"].ToString() == dr["PickupNumber"].ToString())
                           .Select(x => x).ToList()
                           .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    //把單表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtPickupTest.AsEnumerable().Where(x => x["PickupNumber"].ToString() == dr["PickupNumber"].ToString())
                        .Select(x => x).ToList()
                        .ForEach(x => x["SplitFilePath"] = strSplitFilePath);


                    File.Copy(dr["FilePathFrom"].ToString(), strSplitFilePath, true);
                }

                //處理出貨單
                strSplitFilePathRoot = string.Empty;
                strSplitFilePathRoot = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"].ToString(), "已處理", "出貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), "分割後");
                if (!Directory.Exists(strSplitFilePathRoot))
                    Directory.CreateDirectory(strSplitFilePathRoot);

                foreach (DataRow dr in allTables.dtShip.Rows)
                {
                    //切割後的pdf放在已處理的分割後
                    strSplitFilePath = System.IO.Path.Combine(strSplitFilePathRoot, dr["SOnumber"].ToString() + "_出貨.pdf");

                    //將table裡面的splitfilepath改為這個路徑
                    dr["SplitFilePath"] = strSplitFilePath;

                    //把總表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtShipAll.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                           .Select(x => x).ToList()
                           .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    //把單表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtShipTest.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                        .Select(x => x).ToList()
                        .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    using (PdfReader reader = new PdfReader(dr["Filepath"].ToString()))
                    using (Document document = new Document())
                    using (PdfCopy copy = new PdfCopy(document, new FileStream(strSplitFilePath, FileMode.Create)))
                    {
                        document.Open();
                        for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                        {
                            PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                            copy.AddPage(pageTarget);
                        }
                        document.Close();
                    }
                }

                //處理發票
                strSplitFilePathRoot = string.Empty;
                strSplitFilePathRoot = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"].ToString(), "已處理", "發票", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), "分割後");
                if (!Directory.Exists(strSplitFilePathRoot))
                    Directory.CreateDirectory(strSplitFilePathRoot);

                foreach (DataRow dr in allTables.dtRecipt.Rows)
                {

                    //切割後的pdf放在已處理的分割後
                    strSplitFilePath = System.IO.Path.Combine(strSplitFilePathRoot, dr["SOnumber"].ToString() + "_發票.pdf");
                    //Console.WriteLine(strSplitFilePath);
                    //將table裡面的splitfilepath改為這個路徑
                    dr["SplitFilePath"] = strSplitFilePath;

                    //把總表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtReciptAll.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                           .Select(x => x).ToList()
                           .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    //把單表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtReciptTest.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                        .Select(x => x).ToList()
                        .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    //2023-12/19改版，發票單不用分割，改檔名後轉至分割後資料夾即可

                    File.Copy(dr["Filepath"].ToString(), strSplitFilePath, true);
                }

                //處理折讓
                strSplitFilePathRoot = string.Empty;
                strSplitFilePathRoot = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"].ToString(), "已處理", "折讓", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), "分割後");
                if (!Directory.Exists(strSplitFilePathRoot))
                    Directory.CreateDirectory(strSplitFilePathRoot);

                foreach (DataRow dr in allTables.dtDiscount.Rows)
                {
                    //切割後的pdf放在已處理的分割後
                    strSplitFilePath = System.IO.Path.Combine(strSplitFilePathRoot, dr["SOnumber"].ToString() + "_折讓.pdf");

                    //將table裡面的splitfilepath改為這個路徑
                    dr["SplitFilePath"] = strSplitFilePath;

                    //把總表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtDiscountAll.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                           .Select(x => x).ToList()
                           .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    //把單表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtDiscountTest.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                        .Select(x => x).ToList()
                        .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    using (PdfReader reader = new PdfReader(dr["Filepath"].ToString()))
                    using (Document document = new Document())
                    using (PdfCopy copy = new PdfCopy(document, new FileStream(strSplitFilePath, FileMode.Create)))
                    {
                        document.Open();
                        for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                        {
                            PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                            copy.AddPage(pageTarget);
                        }
                        document.Close();
                    }
                }

                //處理管藥          
                strSplitFilePathRoot = string.Empty;
                strSplitFilePathRoot = System.IO.Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"].ToString(), "已處理", "管藥", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"), "分割後");
                if (!Directory.Exists(strSplitFilePathRoot))
                    Directory.CreateDirectory(strSplitFilePathRoot);

                foreach (DataRow dr in allTables.dtCD.Rows)
                {
                    //切割後的pdf放在已處理的分割後
                    strSplitFilePath = System.IO.Path.Combine(strSplitFilePathRoot, dr["SOnumber"].ToString() + "_管藥.pdf");
                    //將table裡面的splitfilepath改為這個路徑
                    dr["SplitFilePath"] = strSplitFilePath;

                    //把總表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtCDAll.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                           .Select(x => x).ToList()
                           .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    //把單表 路徑 SplitFilePath 加進去 20240512 巧芳
                    allTables.dtCDTest.AsEnumerable().Where(x => x["SOnumber"].ToString() == dr["SOnumber"].ToString())
                        .Select(x => x).ToList()
                        .ForEach(x => x["SplitFilePath"] = strSplitFilePath);

                    using (PdfReader reader = new PdfReader(dr["Filepath"].ToString()))
                    using (Document document = new Document())
                    using (PdfCopy copy = new PdfCopy(document, new FileStream(strSplitFilePath, FileMode.Create)))
                    {
                        document.Open();
                        for (int iPage = Convert.ToInt16(dr["Startpage"]); iPage <= Convert.ToInt16(dr["Endpage"]); iPage++)
                        {
                            PdfImportedPage pageTarget = copy.GetImportedPage(reader, iPage);
                            copy.AddPage(pageTarget);
                        }
                        document.Close();
                    }
                }

            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                return true;
            }

            return false;
        }

        public static bool DoClassification(string strShareFolderPath, string strLocalFolderPath, out string strErrorMessage, DateTime datetime)
        {
            strErrorMessage = string.Empty;
            FileInfo[] filesPDF;
            FileInfo[] filesXML;
            DirectoryInfo d;
            List<string> listFileText = new List<string>();
            bool isError = false;
            try
            {
                string[] strregexarray = GetRegexArray();
                d = new DirectoryInfo(strShareFolderPath);
                filesPDF = d.GetFiles("*.pdf");
                filesXML = d.GetFiles("*.xml");
                if (filesPDF.Count() > 0)
                {
                    //移動PDF檔案部分
                    foreach (var file in filesPDF)
                    {
                        int iPdfType = 0;
                        if (new Regex("撿貨").Match(file.Name).Success)
                        {
                            iPdfType = 1;
                        }
                        else if (new Regex("發票").Match(file.Name).Success)
                        {
                            iPdfType = 3;
                        }
                        else
                        {
                            listFileText = ReadTextFromPDF(file.FullName);
                            isError = DoRecognizePDF(listFileText, strregexarray, out iPdfType, out strErrorMessage);
                        }

                        switch (iPdfType)
                        {
                            case 1:
                                File.Move(file.FullName, System.IO.Path.Combine(strLocalFolderPath, "已處理", "撿貨", datetime.ToString("yyyyMMdd"), datetime.ToString("HHmm"), file.Name));
                                //File.Delete(file.FullName);
                                break;
                            case 2:
                                File.Move(file.FullName, System.IO.Path.Combine(strLocalFolderPath, "已處理", "出貨", datetime.ToString("yyyyMMdd"), datetime.ToString("HHmm"), file.Name));
                                break;
                            case 3:
                                File.Move(file.FullName, System.IO.Path.Combine(strLocalFolderPath, "已處理", "發票", datetime.ToString("yyyyMMdd"), datetime.ToString("HHmm"), file.Name));
                                break;
                            case 4:
                                File.Move(file.FullName, System.IO.Path.Combine(strLocalFolderPath, "已處理", "折讓", datetime.ToString("yyyyMMdd"), datetime.ToString("HHmm"), file.Name));
                                break;
                            case 5:
                                File.Move(file.FullName, System.IO.Path.Combine(strLocalFolderPath, "已處理", "管藥", datetime.ToString("yyyyMMdd"), datetime.ToString("HHmm"), file.Name));
                                break;
                        }
                    }

                    //移動XML檔案部分
                    foreach (var file in filesXML)
                    {
                        File.Move(file.FullName, System.IO.Path.Combine(strLocalFolderPath, "已處理", "撿貨", datetime.ToString("yyyyMMdd"), datetime.ToString("HHmm"), file.Name));
                    }
                }

            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            return false;
        }

        //拿到各項PDF樣式的標準表達式
        private static string[] GetRegexArray()
        {
            string strPickupRegex = "[撿貨單]{3}";
            string strShipRegex1 = "[管藥出貨單]{5}";
            string strShipRegex2 = "[出貨單]{3}";
            string strReciptRegex1 = "[發票號碼]{4}";
            string strDiscountRegex = "[銷貨折讓]{4}";
            string strCDRegex = "[管制藥品認購憑證]{8}";

            return new string[] { strShipRegex1, strShipRegex2, strPickupRegex, strReciptRegex1, strDiscountRegex, strCDRegex };
        }

        private static bool DoRecognizePDF(List<string> listFileText, string[] strarrayRegex, out int pdftype, out string strErrorMessage)
        {
            bool isSucess = false;
            strErrorMessage = string.Empty;
            pdftype = 0;
            try
            {
                foreach (var strTextLines in listFileText)
                {
                    var strTextLine = strTextLines.Split(new string[] { Environment.NewLine, "\n", "\r\n" }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string line in strTextLine)
                    {
                        foreach (var regex in strarrayRegex)
                        {
                            Match m = new Regex(regex).Match(line.Replace(" ", ""));
                            if (m.Success)
                            {
                                string strmatch = m.Value.Replace(" ", "");
                                switch (strmatch)
                                {
                                    case "撿貨單":
                                        pdftype = 1;
                                        break;
                                    case "管藥出貨單":
                                        pdftype = 2;
                                        break;
                                    case "出貨單":
                                        pdftype = 2;
                                        break;
                                    case "發票號碼":
                                        pdftype = 3;
                                        break;
                                    case "銷貨折讓":
                                        pdftype = 4;
                                        break;
                                    case "管制藥品認購憑證":
                                        pdftype = 5;
                                        break;
                                }
                                isSucess = true;
                                break;
                            }
                        }
                        if (pdftype != 0)
                            break;
                    }
                    if (isSucess)
                        break;
                }
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            return false;
        }

        public static bool DoOCR(out string strMsg, ref DataTable dt, string strTessdataPath, string strPath, List<int> listDebugPages = null, int dpi = 300, bool IsDebug = true)
        {

            strMsg = null;
            List<TargetProductNoModel> listResult = new List<TargetProductNoModel>();
            Engine ocr;
            try
            {
                string strRectPath = System.IO.Path.Combine(strTessdataPath, "temp.jpg");
                List<RectangleF> listBlocks = new List<RectangleF>()
                {
                    new RectangleF() { X = 275f     ,Y = 905f     ,Width = 180f  ,Height = 95f   },
                    new RectangleF() { X = 66f      ,Y = 1125f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1125f    ,Width = 320f  ,Height = 105f  },

                    //測試機上的版本
                    new RectangleF() { X = 66f      ,Y = 1390f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1390f    ,Width = 320f  ,Height = 105f  },
                    new RectangleF() { X = 66f      ,Y = 1665f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1665f    ,Width = 320f  ,Height = 105f  },
                    new RectangleF() { X = 66f      ,Y = 1930f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1930f    ,Width = 320f  ,Height = 105f  },
                    new RectangleF() { X = 66f      ,Y = 2195f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 2195f    ,Width = 320f  ,Height = 105f  },
                };
                using (var pdf = PdfiumViewer.PdfDocument.Load(strPath))
                using (ocr = new Engine(strTessdataPath, Language.English, EngineMode.Default))
                {
                    ocr.SetVariable("tessedit_char_whitelist", "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789");
                    for (int i = 0; i < pdf.PageCount; i++)
                    {
                        DataTable dtttt = new DataTable();
                        bool aaaaa = dtttt.AsEnumerable().Where(r => r.Field<string>("column1") == "贖回日期").FirstOrDefault() != null;
                        if (listDebugPages != null)
                            if (listDebugPages.IndexOf(i) == -1)
                                continue;
                        byte[] buff = null;
                        Bitmap bmp = null;
                        var size = new Size((int)pdf.PageSizes[i].Width * 4, (int)pdf.PageSizes[i].Height * 4);
                        using (var ms = new MemoryStream())
                        using (var image = pdf.Render(i,
                            (int)size.Width,
                            (int)size.Height,
                            dpi,
                            dpi,
                            PdfRenderFlags.Annotations))
                        {
                            System.Drawing.Rectangle desc = new System.Drawing.Rectangle() { X = 0, Y = 0, Width = (int)size.Width, Height = (int)size.Height };
                            int iRect = 1;
                            int iRectMargin = 15 * dpi / 72;

                            //是否是第一次辨識
                            string strPickNumber = string.Empty;

                            foreach (var rect in listBlocks)
                            {
                                using (bmp = new Bitmap((int)rect.Width + (iRectMargin * 2), (int)rect.Height + (iRectMargin * 2)))
                                using (Graphics g = Graphics.FromImage(bmp))
                                {
                                    g.CompositingMode = CompositingMode.SourceOver;
                                    g.CompositingQuality = CompositingQuality.HighQuality;
                                    g.InterpolationMode = InterpolationMode.HighQualityBilinear;
                                    g.SmoothingMode = SmoothingMode.HighQuality;
                                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                                    g.Clear(Color.White);
                                    Imaging.ImageAttributes ia = new Imaging.ImageAttributes();
                                    ia.SetWrapMode(WrapMode.Clamp);
                                    g.DrawImage(image,
                                        new System.Drawing.Rectangle() { X = iRectMargin, Y = iRectMargin, Width = (int)rect.Width, Height = (int)rect.Height },
                                        (float)rect.X, (float)rect.Y, (float)rect.Width, (float)rect.Height,
                                        GraphicsUnit.Pixel, ia);

                                    bmp.Save(ms, Imaging.ImageFormat.Tiff);
                                    if (listDebugPages != null)
                                    {
                                        if (!Directory.Exists(System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Test")))
                                            Directory.CreateDirectory(System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Test"));
                                        bmp.Save(System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Test", System.IO.Path.GetFileNameWithoutExtension(strPath) + $"-{i}-{iRect}.jpg"), Imaging.ImageFormat.Jpeg);
                                    }

                                    buff = ms.ToArray();
                                }
                                //load image 
                                using (var img = TesseractOCR.Pix.Image.LoadTiffFromMemory(buff))
                                {
                                    using (Page ocrPage = ocr.Process(img, PageSegMode.SingleBlock))
                                    {
                                        if (iRect == 1)
                                        {
                                            strPickNumber = ocrPage.Text;
                                            if (strPickNumber.Length != 0)
                                                listResult.Add(new TargetProductNoModel() { strCode1 = strPickNumber });
                                            iRect++;
                                            continue;
                                        }
                                        else
                                        {
                                            if (iRect <= 3)
                                            {
                                                if (ocrPage.Text.Trim().Length != 0)
                                                {
                                                    if (iRect % 2 == 0)
                                                    {
                                                        listResult[listResult.Count - 1].strCode2 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    else
                                                    {
                                                        listResult[listResult.Count - 1].strCode3 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    iRect++;
                                                    continue;
                                                }
                                                else
                                                {
                                                    iRect++;
                                                    continue;
                                                }
                                            }
                                            else
                                            {
                                                if (ocrPage.Text.Trim().Length != 0)
                                                {
                                                    if (iRect % 2 == 0)
                                                    {
                                                        listResult.Add(new TargetProductNoModel() { strCode1 = strPickNumber });
                                                        listResult[listResult.Count - 1].strCode2 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    else
                                                    {
                                                        listResult[listResult.Count - 1].strCode3 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    iRect++;
                                                    continue;
                                                }
                                                else
                                                {
                                                    iRect++;
                                                    continue;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }


                foreach (var item in listResult)
                {
                    DataRow dr = dt.NewRow();
                    dr[columnName: "PickupNumber"] = item.strCode1;
                    dr[columnName: "Productnnumber"] = item.strCode2;
                    dr[columnName: "Batchnumber"] = item.strCode3;

                    dt.Rows.Add(dr);
                }

                dt.AsEnumerable().Distinct().CopyToDataTable();

                return false;
            }
            catch (Exception ex)
            {
                strMsg = ex.Message + "," + ex.StackTrace;
                return true;
            }
        }

        public bool DoOCR2(out string strMsg, ref DataTable dt, string strTessdataPath, DataRow drPickup, List<int> listDebugPages = null, int dpi = 300, bool IsDebug = true)
        {
            strMsg = null;
            if (dt.Rows.Count == 0)
                dt = CommUtility.CreatePickupProductsTable();

            //string strPath = drPickup["SplitFilePath"].ToString(); --分割版本

            string strPath = drPickup["FilePathFrom"].ToString();
            int iStartPage = Int16.Parse(drPickup["Startpage"].ToString());
            int iEndPage = Int16.Parse(drPickup["Endpage"].ToString());

            List<TargetProductNoModel> listResult = new List<TargetProductNoModel>();
            Engine ocr;
            try
            {
                string strRectPath = System.IO.Path.Combine(strTessdataPath, "temp.jpg");
                List<RectangleF> listBlocks = new List<RectangleF>()
                {
                    new RectangleF() { X = 275f     ,Y = 905f     ,Width = 180f  ,Height = 95f   },
                    new RectangleF() { X = 66f      ,Y = 1125f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1125f    ,Width = 320f  ,Height = 105f  },

                    #region
                    //一種版本
                    //new RectangleF() { X = 66f      ,Y = 1420f    ,Width = 280f  ,Height = 140f  },
                    //new RectangleF() { X = 1662f    ,Y = 1450f    ,Width = 320f  ,Height = 105f  },
                    //new RectangleF() { X = 66f      ,Y = 1804f    ,Width = 280f  ,Height = 140f  },
                    //new RectangleF() { X = 1660f    ,Y = 1839f    ,Width = 320f  ,Height = 105f  },
                    //new RectangleF() { X = 66f      ,Y = 2188f    ,Width = 280f  ,Height = 140f  },
                    //new RectangleF() { X = 1660f    ,Y = 2223f    ,Width = 323f  ,Height = 105f  },
                    //new RectangleF() { X = 66f      ,Y = 2572f    ,Width = 280f  ,Height = 140f  },
                    //new RectangleF() { X = 1660f    ,Y = 2606f    ,Width = 320f  ,Height = 105f  },
                    #endregion

                    //測試機上的版本
                    new RectangleF() { X = 66f      ,Y = 1390f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1390f    ,Width = 320f  ,Height = 105f  },
                    new RectangleF() { X = 66f      ,Y = 1655f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1655f    ,Width = 320f  ,Height = 105f  },
                    new RectangleF() { X = 66f      ,Y = 1920f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 1920f    ,Width = 320f  ,Height = 105f  },
                    new RectangleF() { X = 66f      ,Y = 2185f    ,Width = 360f  ,Height = 140f  },
                    new RectangleF() { X = 1662f    ,Y = 2185f    ,Width = 320f  ,Height = 105f  },
                };
                using (var pdf = PdfiumViewer.PdfDocument.Load(strPath))
                using (ocr = new Engine(strTessdataPath, Language.English, EngineMode.Default))
                {
                    ocr.SetVariable("tessedit_char_whitelist", "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789");
                    for (int i = iStartPage - 1; i < iEndPage; i++)
                    {

                        byte[] buff = null;
                        Bitmap bmp = null;
                        var size = new Size((int)pdf.PageSizes[i].Width * 4, (int)pdf.PageSizes[i].Height * 4);
                        using (var ms = new MemoryStream())
                        using (var image = pdf.Render(i,
                            (int)size.Width,
                            (int)size.Height,
                            dpi,
                            dpi,
                            PdfRenderFlags.Annotations))
                        {
                            System.Drawing.Rectangle desc = new System.Drawing.Rectangle() { X = 0, Y = 0, Width = (int)size.Width, Height = (int)size.Height };
                            int iRect = 1;
                            int iRectMargin = 15 * dpi / 72;

                            //是否是第一次辨識
                            string strPickNumber = string.Empty;

                            foreach (var rect in listBlocks)
                            {
                                using (bmp = new Bitmap((int)rect.Width + (iRectMargin * 2), (int)rect.Height + (iRectMargin * 2)))
                                using (Graphics g = Graphics.FromImage(bmp))
                                {
                                    g.CompositingMode = CompositingMode.SourceOver;
                                    g.CompositingQuality = CompositingQuality.HighQuality;
                                    g.InterpolationMode = InterpolationMode.HighQualityBilinear;
                                    g.SmoothingMode = SmoothingMode.HighQuality;
                                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                                    g.Clear(Color.White);
                                    Imaging.ImageAttributes ia = new Imaging.ImageAttributes();
                                    ia.SetWrapMode(WrapMode.Clamp);
                                    g.DrawImage(image,
                                        new System.Drawing.Rectangle() { X = iRectMargin, Y = iRectMargin, Width = (int)rect.Width, Height = (int)rect.Height },
                                        (float)rect.X, (float)rect.Y, (float)rect.Width, (float)rect.Height,
                                        GraphicsUnit.Pixel, ia);

                                    bmp.Save(ms, Imaging.ImageFormat.Tiff);
                                    if (listDebugPages != null)
                                    {
                                        if (!Directory.Exists(System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Test")))
                                            Directory.CreateDirectory(System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Test"));
                                        bmp.Save(System.IO.Path.Combine(Directory.GetCurrentDirectory(), "Test", System.IO.Path.GetFileNameWithoutExtension(strPath) + $"-{i}-{iRect}.jpg"), Imaging.ImageFormat.Jpeg);
                                    }

                                    buff = ms.ToArray();
                                }
                                //load image 
                                using (var img = TesseractOCR.Pix.Image.LoadTiffFromMemory(buff))
                                {
                                    using (Page ocrPage = ocr.Process(img, PageSegMode.SingleBlock))
                                    {
                                        if (iRect == 1)
                                        {
                                            strPickNumber = ocrPage.Text.Trim();
                                            if (strPickNumber.Length != 0)
                                                listResult.Add(new TargetProductNoModel() { strCode1 = strPickNumber });
                                            iRect++;
                                            continue;
                                        }
                                        else
                                        {
                                            if (iRect <= 3)
                                            {
                                                if (ocrPage.Text.Trim().Length != 0)
                                                {
                                                    if (iRect % 2 == 0)
                                                    {
                                                        listResult[listResult.Count - 1].strCode2 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    else
                                                    {
                                                        listResult[listResult.Count - 1].strCode3 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    iRect++;
                                                    continue;
                                                }
                                                else
                                                {
                                                    iRect++;
                                                    continue;
                                                }
                                            }
                                            else
                                            {
                                                if (ocrPage.Text.Trim().Length != 0)
                                                {
                                                    if (iRect % 2 == 0)
                                                    {
                                                        listResult.Add(new TargetProductNoModel() { strCode1 = strPickNumber });
                                                        listResult[listResult.Count - 1].strCode2 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    else
                                                    {
                                                        listResult[listResult.Count - 1].strCode3 = ocrPage.Text.Trim().Replace("\n", "");
                                                    }
                                                    iRect++;
                                                    continue;
                                                }
                                                else
                                                {
                                                    iRect++;
                                                    continue;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }


                foreach (var item in listResult)
                {
                    DataRow dr = dt.NewRow();
                    dr[columnName: "PickupNumber"] = item.strCode1;
                    dr[columnName: "Productnnumber"] = item.strCode2;
                    dr[columnName: "Batchnumber"] = item.strCode3;

                    dt.Rows.Add(dr);
                }

                dt.AsEnumerable().Distinct().CopyToDataTable();
                return false;
            }
            catch (Exception ex)
            {
                strMsg = ex.Message + "," + ex.StackTrace;
                return true;
            }
        }
    }
}
