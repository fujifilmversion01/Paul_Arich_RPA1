using System;
using System.Collections.Generic;
using System.Linq;
using System.Data;
using ArichHelper.Model;
using iTextSharp.text.pdf;
using iTextSharp.text;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;
using ArichHelper.ExcelMethods;
using System.Activities.Expressions;

namespace ArichHelper.Comm
{
    public static class CommUtility
    {

        //建立一個空的DataTable
        public static DataTable CreateBasetable()
        {
            DataTable dt = new DataTable();
            dt.Columns.Add("StartPage", typeof(System.Int16));
            dt.Columns.Add("EndPage", typeof(System.Int16));
            dt.Columns.Add("PrintDate", typeof(System.String));
            dt.Columns.Add("CustomerNumber", typeof(System.String));
            dt.Columns.Add("OrderNumber", typeof(System.String));
            dt.Columns.Add("ReciptNumber", typeof(System.String));
            dt.Columns.Add("isReceiptExist", typeof(System.Boolean));
            dt.Columns.Add("isDiscountExist", typeof(System.Boolean));
            dt.Columns.Add("FilePath", typeof(System.String));
            dt.Columns.Add("ReciptType", typeof(System.UInt16));
            return dt;
        }
        //創一個有SO編號並判斷是否有發票、折讓單的table
        public static DataTable CreateRDTable()
        {
            System.Data.DataTable dt = new System.Data.DataTable();
            dt.Columns.Add("OrderNumber", typeof(System.String));
            dt.Columns.Add("IsReceiptExist", typeof(System.Boolean));
            dt.Columns.Add("IsDiscountExist", typeof(System.Boolean));

            return dt;
        }
        //建立一個未辨識的table
        public static DataTable CreateUnRecognizeTable()
        {
            DataTable dt = new DataTable();
            dt.TableName = "Unrecognize";
            dt.Columns.Add("PickNumber", typeof(System.String));
            dt.Columns.Add("Customnumber", typeof(System.String));
            dt.Columns.Add("SOnumber", typeof(System.String));
            dt.Columns.Add("ReciptNumber", typeof(System.String));
            dt.Columns.Add("PDFtype", typeof(System.String));
            dt.Columns.Add("StartPage", typeof(System.String));
            dt.Columns.Add("EndPage", typeof(System.String));
            dt.Columns.Add("FilePath", typeof(System.String));
            return dt;
        }
        //創建一個總檔table
        public static System.Data.DataTable CreateTotalResultTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "撿貨單是否對應完整表";
            dt.Columns.Add("撿貨單號", typeof(System.String));
            dt.Columns.Add("撿貨單上SO數量", typeof(System.String));
            dt.Columns.Add("出貨單數量", typeof(int));
            dt.Columns.Add("是否有完整", typeof(System.String));
            return dt;
        }
        //創建一個明細檔
        public static System.Data.DataTable CreateTotalDetailTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "出貨單對應明細表";
            dt.Columns.Add("撿貨單號", typeof(System.String));
            dt.Columns.Add("SOnumber", typeof(System.String));
            dt.Columns.Add("是否有出貨單", typeof(System.String));
            dt.Columns.Add("是否為管藥出貨單", typeof(System.String));
            dt.Columns.Add("是否有管藥憑證", typeof(System.String));
            dt.Columns.Add("顯示是否有發票", typeof(System.String));
            dt.Columns.Add("是否確實有發票", typeof(System.String));
            dt.Columns.Add("顯示是否有折讓", typeof(System.String));
            dt.Columns.Add("是否確實有折讓", typeof(System.String));
            dt.Columns.Add("明細對應是否有完整", typeof(System.String));
            dt.Columns.Add("撿貨日期", typeof(System.String));
            dt.Columns.Add("出貨日期", typeof(System.String));
            dt.Columns.Add("倉庫號碼", typeof(System.String));
            dt.Columns.Add("客戶編號", typeof(System.String));
            dt.Columns.Add("客戶名稱", typeof(System.String));
            dt.Columns.Add("客戶地址", typeof(System.String));
            return dt;
        }
        //建立撿貨table
        public static DataTable CreatePickupTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "PickupTable";
            dt.Columns.Add("Customnumber", typeof(System.String));
            dt.Columns.Add("Customname", typeof(System.String));
            dt.Columns.Add("CustomAddress", typeof(System.String));
            dt.Columns.Add("Pickupdate", typeof(System.String));
            dt.Columns.Add("Shipdate", typeof(System.String));
            dt.Columns.Add("Startpage", typeof(System.String));
            dt.Columns.Add("Endpage", typeof(System.String));
            dt.Columns.Add("Orinumber", typeof(System.String));
            dt.Columns.Add("PickupNumber", typeof(System.String));
            dt.Columns.Add("FilePathFrom", typeof(System.String));
            dt.Columns.Add("FilePathTo", typeof(System.String));
            dt.Columns.Add("SplitFilePath", typeof(System.String));
            dt.Columns.Add("isCompleted", typeof(System.String));
            dt.Columns.Add("Source", typeof(System.String));
            return dt;
        }
        //建立撿貨單的商品內容table
        public static System.Data.DataTable CreatePickupProductsTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "PickupProductTable";
            dt.Columns.Add("PickupNumber", typeof(System.String));
            dt.Columns.Add("Productnnumber", typeof(System.String));
            dt.Columns.Add("Batchnumber", typeof(System.String));

            return dt;
        }

        //建立撿貨單與出貨對照表
        public static System.Data.DataTable CreatePickupSONumberTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "PickupSONumberTable";
            dt.Columns.Add("PickupNumber", typeof(System.String));
            dt.Columns.Add("SONumber", typeof(System.String));
            dt.Columns.Add("isCompleted", typeof(System.String));
            return dt;
        }
        //建立出貨table
        public static DataTable CreateShipTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "ShipTable";

            dt.Columns.Add("PickupNumber", typeof(System.String));
            dt.Columns.Add("Customnumber", typeof(System.String));
            dt.Columns.Add("SOnumber", typeof(System.String));
            dt.Columns.Add("Shipdate", typeof(System.String));
            dt.Columns.Add("Startpage", typeof(System.String));
            dt.Columns.Add("Endpage", typeof(System.String));
            dt.Columns.Add("isReciptexist", typeof(System.String));
            dt.Columns.Add("isDiscountexist", typeof(System.String));
            dt.Columns.Add("isCDShip", typeof(System.String));
            dt.Columns.Add("Filepath", typeof(System.String));
            dt.Columns.Add("SplitFilepath", typeof(System.String));
            dt.Columns.Add("FilePathTo", typeof(System.String));
            dt.Columns.Add("isCompleted", typeof(System.String));
            dt.Columns.Add("Source", typeof(System.String));

            return dt;
        }
        //建立發票table
        public static DataTable CreateReciptTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "ReciptTable";

            dt.Columns.Add("Customnumber", typeof(System.String));
            dt.Columns.Add("SOnumber", typeof(System.String));
            dt.Columns.Add("Reciptdate", typeof(System.String));
            dt.Columns.Add("Startpage", typeof(System.String));
            dt.Columns.Add("Endpage", typeof(System.String));
            dt.Columns.Add("Recipttype", typeof(System.String));
            dt.Columns.Add("ReciptNumber", typeof(System.String));
            dt.Columns.Add("Filepath", typeof(System.String));
            dt.Columns.Add("SplitFilepath", typeof(System.String));
            dt.Columns.Add("FilePathTo", typeof(System.String));
            dt.Columns.Add("isCompleted", typeof(System.String));
            dt.Columns.Add("Source", typeof(System.String));

            return dt;
        }
        //建立折讓table
        public static DataTable CreateDiscountTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "DiscountTable";

            dt.Columns.Add("SOnumber", typeof(System.String));
            dt.Columns.Add("Customnumber", typeof(System.String));
            dt.Columns.Add("ReciptNumber", typeof(System.String));
            dt.Columns.Add("Discountdate", typeof(System.String));
            dt.Columns.Add("Startpage", typeof(System.String));
            dt.Columns.Add("Endpage", typeof(System.String));
            dt.Columns.Add("Filepath", typeof(System.String));
            dt.Columns.Add("SplitFilepath", typeof(System.String));
            dt.Columns.Add("FilePathTo", typeof(System.String));
            dt.Columns.Add("isCompleted", typeof(System.String));
            dt.Columns.Add("Source", typeof(System.String));

            return dt;
        }
        //建立管藥table
        public static DataTable CreateCDTable()
        {
            DataTable dt = new System.Data.DataTable();
            dt.TableName = "CDTable";

            dt.Columns.Add("SOnumber", typeof(System.String));
            dt.Columns.Add("Customnumber", typeof(System.String));
            dt.Columns.Add("CDdate", typeof(System.String));
            dt.Columns.Add("Startpage", typeof(System.String));
            dt.Columns.Add("Endpage", typeof(System.String));
            dt.Columns.Add("Filepath", typeof(System.String));
            dt.Columns.Add("SplitFilepath", typeof(System.String));
            dt.Columns.Add("FilePathTo", typeof(System.String));
            dt.Columns.Add("isCompleted", typeof(System.String));
            dt.Columns.Add("Source", typeof(System.String));

            return dt;
        }
        //public Dictionary<string, List<KeyValuePair<int, PdfSplitObject>>> DoCheck4Items
        //    (Dictionary<string, List<KeyValuePair<int, PdfSplitObject>>> dict, int iPdfType, List<PdfSplitObject> listpdf, out bool isError)
        //{
        //    isError = false;
        //    int iNotR = 0;

        //    string strType = string.Empty;

        //    switch (iPdfType)
        //    {
        //        case 1:
        //            strType = "撿貨";
        //            break;
        //        case 2:
        //            strType = "出貨";
        //            break;
        //        case 3:
        //            strType = "發票";
        //            break;
        //        case 4:
        //            strType = "折讓";
        //            break;
        //    }


        //    try
        //    {
        //        foreach (PdfSplitObject obj in listpdf)
        //        {
        //            string strFileName = string.Empty;

        //            if (obj.strOrderNumber == "N/A")
        //            {
        //                iNotR++;
        //                strFileName = "找不到SO Number" + "_" + $"{strType}" + "_" + $"{iNotR}";
        //                obj.strFileName = strFileName;
        //            }
        //            else
        //            {
        //                strFileName = obj.strOrderNumber + "_" + $"{strType}";
        //                obj.strFileName = strFileName;
        //            }


        //            //判斷list是否為空值
        //            if (dict.ContainsKey(obj.strOrderNumber))
        //            {
        //                if (dict[obj.strOrderNumber].Count == 0)
        //                {
        //                    //有key值沒有value 新增一筆進去
        //                    List<KeyValuePair<int, PdfSplitObject>> list_pdfname = new List<KeyValuePair<int, PdfSplitObject>>();
        //                    KeyValuePair<int, PdfSplitObject> kvp = new KeyValuePair<int, PdfSplitObject>(iPdfType, obj);
        //                    list_pdfname.Add(kvp);
        //                    dict[obj.strOrderNumber] = list_pdfname;
        //                }
        //                else
        //                {
        //                    KeyValuePair<int, PdfSplitObject> kvp = new KeyValuePair<int, PdfSplitObject>(iPdfType, obj);
        //                    dict[obj.strOrderNumber].Add(kvp);
        //                }
        //            }
        //            else
        //            {
        //                List<KeyValuePair<int, PdfSplitObject>> list_pdfname = new List<KeyValuePair<int, PdfSplitObject>>();
        //                KeyValuePair<int, PdfSplitObject> kvp = new KeyValuePair<int, PdfSplitObject>(iPdfType, obj);
        //                list_pdfname.Add(kvp);
        //                dict.Add(obj.strOrderNumber, list_pdfname);
        //            }
        //        }
        //    }
        //    catch
        //    {
        //        isError = true;
        //    }

        //    return dict;
        //}
        //建立結果總表table

        public static bool DoWriteResultTable(string strErrorMessage, AllTables allTables)
        {
            strErrorMessage = string.Empty;
            allTables.dtTotalReport = CreateTotalResultTable();
            allTables.dtDetailReport = CreateTotalDetailTable();

            try
            {

                foreach (var list in allTables.listTotalReport)
                {
                    //先將list改寫成table之後要直接寫入excel
                    DataRow dr = allTables.dtTotalReport.NewRow();
                    dr["撿貨單號"] = list.strPickupNumber;
                    dr["撿貨單上SO數量"] = list.iPickupSOCount;
                    dr["出貨單數量"] = list.iShipNumber;
                    dr["是否有完整"] = list.isCompleted;
                    allTables.dtTotalReport.Rows.Add(dr);

                    //修改檢貨table
                    if (list.isCompleted)
                    {
                        if (allTables.dtPickupTest.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber).FirstOrDefault() != null)
                            allTables.dtPickupTest.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber).FirstOrDefault()["isCompleted"] = "true";

                        //2024-01-08新增回寫dtPickSo的是否完整
                        foreach(DataRow drPickupSO in allTables.dtPickupSOTest.Rows)
                        {
                            if (drPickupSO["PickupNumber"].ToString().Equals(list.strPickupNumber))
                            {
                                drPickupSO["isCompleted"] = "true";
                            }
                        }
                    }

                }

                foreach (var list in allTables.listDetailReport)
                {
                    DataRow dr = allTables.dtDetailReport.NewRow();
                    dr["撿貨單號"] = list.strPickupNumber;
                    dr["SOnumber"] = list.strSOnumber;
                    dr["是否有出貨單"] = list.isShipExist ? "是" : "否";
                    dr["是否為管藥出貨單"] = list.isCDShip ? "是" : "否";
                    dr["是否有管藥憑證"] = list.isCDShipRealExist ? "是" : "否";
                    dr["顯示是否有發票"] = list.isReciptExist ? "是" : "否";
                    dr["是否確實有發票"] = list.isReciptRealExist ? "是" : "否";
                    dr["顯示是否有折讓"] = list.isDiscountExist ? "是" : "否";
                    dr["是否確實有折讓"] = list.isDiscountRealExist ? "是" : "否";
                    dr["明細對應是否有完整"] = list.isCompleted ? "是" : "否";
                    dr["撿貨日期"] = list.datePickup;
                    dr["出貨日期"] = list.dateShip;
                    dr["倉庫號碼"] = list.strSHnumber;
                    dr["客戶編號"] = list.strCustormerNumber;
                    dr["客戶名稱"] = list.strCustormerName;
                    dr["客戶地址"] = list.strCustormerAddress;

                    allTables.dtDetailReport.Rows.Add(dr);


                    if (list.isCompleted)
                    {
                        //修改出貨table
                        if (allTables.dtShipTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            allTables.dtShipTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault()["isCompleted"] = "true";

                        //修改發票table
                        if (allTables.dtReciptTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            allTables.dtReciptTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault()["isCompleted"] = "true";

                        //修改折讓table
                        if (allTables.dtDiscountTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            allTables.dtDiscountTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault()["isCompleted"] = "true";

                        //修改管藥出貨table
                        if (allTables.dtCDTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            allTables.dtCDTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault()["isCompleted"] = "true";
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
        //存成xml檔
        public static bool SaveXml(List<string> listPPFolderName, out string strMsg, string strFilePath, bool IsOverride = false)
        {
            strMsg = null;
            try
            {
                var XmlObject = new XElement("PrintJob");

                foreach (var l in listPPFolderName)
                {
                    XmlObject.Add(new XElement("SO", l));
                }

                if (File.Exists(strFilePath))
                {
                    if (IsOverride == false)
                    {
                        strMsg = $"{strFilePath} 指定檔案已經存在。";
                        return true;
                    }
                    File.Delete(strFilePath);
                }

                XmlObject.Save(strFilePath);
                return false;
            }
            catch (Exception ex)
            {
                strMsg = $"{ex.Message},{ex.StackTrace}";
                return true;
            }
        }

        public static bool CheckToPdf(string strFilePath, out string strErrorMessage)
        {
            strErrorMessage = null;
            Word.Application appWord = null;
            Word.Document doc = null;
            Document doc2 = null;
            try
            {
                List<string> listAllowImgExt = new List<string>() { ".jpg", ".png", ".tif", ".tiff", ".gif" };
                string strExt = Path.GetExtension(strFilePath).ToLower();
                if (strExt.Equals(".pdf"))
                    return false;

                if (listAllowImgExt.IndexOf(strExt) < -1
                    && strExt.Equals(".doc") == false
                    && strExt.Equals(".docx") == false)
                {
                    strErrorMessage = $"{strExt} 不支援的格式。";
                    return true;
                }


                string strPdfPath = strFilePath.Replace(Path.GetExtension(strFilePath), ".pdf");
                if (listAllowImgExt.IndexOf(strExt) > -1)
                {
                    using (doc2 = new Document(PageSize.A4, 10, 10, 10, 10))
                    {
                        using (PdfWriter writer = PdfWriter.GetInstance(doc2, new FileStream(strPdfPath, FileMode.Create)))
                        {
                            doc2.Open();
                            using (Bitmap img = (Bitmap)Bitmap.FromFile(strFilePath))
                            {
                                var pdfImage = iTextSharp.text.Image.GetInstance(strFilePath);
                                pdfImage.PaddingTop = 0;
                                pdfImage.Alignment = Element.ALIGN_CENTER;
                                if (img.Width > img.Height)
                                {
                                    if (pdfImage.Width > PageSize.A4.Height - 20)
                                    {
                                        pdfImage.ScalePercent((PageSize.A4.Height - 20) / pdfImage.Width * 100);
                                    }
                                    pdfImage.RotationDegrees = 90f;
                                }
                                else
                                {
                                    if (pdfImage.Height > PageSize.A4.Height - 20)
                                    {
                                        pdfImage.ScalePercent((PageSize.A4.Height - 20) / pdfImage.Height * 100);
                                    }
                                }

                                doc2.Add(pdfImage);
                            }
                            doc2.Close();
                        }
                    }
                    return false;
                }
                object oPdfPath = strPdfPath;
                object oMissing = System.Reflection.Missing.Value;
                object oPdfFormat = Word.WdExportFormat.wdExportFormatPDF;
                appWord = new Word.Application();
                doc = appWord.Documents.Open(strFilePath);
                //doc.ExportAsFixedFormat(strPdfPath, Word.WdExportFormat.wdExportFormatPDF);
                doc.SaveAs(ref oPdfPath,
                           ref oPdfFormat, ref oMissing, ref oMissing,
                           ref oMissing, ref oMissing, ref oMissing, ref oMissing,
                           ref oMissing, ref oMissing, ref oMissing, ref oMissing,
                           ref oMissing, ref oMissing, ref oMissing, ref oMissing);
                Close(ref doc, ref appWord);
                return false;
            }
            catch (Exception ex)
            {
                Close(ref doc, ref appWord);
                strErrorMessage = $"{ex.Message},{ex.StackTrace}";
                return true;
            }
        }

        private static void Close(ref Word.Document wdDoc, ref Word.Application wdApp)
        {
            //cleanup
            GC.Collect();
            GC.WaitForPendingFinalizers();
            try
            {
                //close and release
                if (wdDoc != null)
                {
                    wdDoc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    Marshal.FinalReleaseComObject(wdDoc);
                    if (wdApp != null)
                        Marshal.FinalReleaseComObject(wdApp.Documents);
                }

                //quit and release
                if (wdApp != null)
                {
                    wdApp.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                    Marshal.FinalReleaseComObject(wdApp);
                }
            }
            catch { }
        }

        public static bool CopyFileToPP(string strCCFolderPath, string strCompleteFolderPath, out string strErrorMessage)
        {
            var files = new DirectoryInfo(strCCFolderPath).GetFiles();
            string[] subfolders = Directory.GetDirectories(strCompleteFolderPath);
            strErrorMessage = string.Empty;

            try
            {
                foreach (var file in files)
                {
                    foreach (var subfolder in subfolders)
                    {
                        string filetopath = System.IO.Path.Combine(subfolder, file.Name);
                        File.Copy(file.FullName, filetopath, true);
                    }
                }
            }
            catch (Exception ex)
            {
                strErrorMessage = $"{ex.Message},{ex.StackTrace}";
                return true;
            }

            return false;
        }

        //這邊都只有根目錄 要判斷底下的檔案
        public static bool CopyCOAToPP(string strCOArootPath, DataTable dtPickupProductsAll, DataTable dtPickupTest, DataTable dtCOA, string isLast, out string strErrorMessage)
        {
            strErrorMessage = string.Empty;
            try
            {
                //先找COA根目錄下的子資料夾前
                string[] subfolders1 = Directory.GetDirectories(strCOArootPath);

                var aa = from pick in dtPickupTest.AsEnumerable()
                         where pick["isCompleted"].ToString().ToLower() == "true"
                         join coa in dtCOA.AsEnumerable() on pick["Customnumber"].ToString() equals coa["JDE客戶代碼"].ToString() into jj
                         from j in jj
                         select pick;
                if (aa.Count() > 0)
                {
                    var bbb = aa.AsEnumerable().CopyToDataTable();
                    var ccc = from b in bbb.AsEnumerable()
                              join d in dtPickupProductsAll.AsEnumerable() on b["PickupNumber"].ToString() equals d["PickupNumber"].ToString().Replace(" ", "") into kk
                              from k in kk
                              select new
                              {
                                  //SOnumber = b["SOnumber"].ToString(),
                                  FilePathTo = b["FilePathTo"].ToString(),
                                  OriNumber = b["Orinumber"].ToString(),
                                  PickupNumber = b["PickupNumber"].ToString(),
                                  ProductNumber = k["Productnnumber"].ToString(),
                                  BatchNumber = k["Batchnumber"].ToString()
                              };
                    var ddd = ccc.ToList();
                    foreach (var d in ddd)
                    {
                        foreach (var subfolder1 in subfolders1)
                        {
                            string[] subfolders2 = Directory.GetDirectories(subfolder1);
                            string[] cutpath1 = subfolder1.Split(Path.DirectorySeparatorChar);
                            string orinumber = (cutpath1[cutpath1.Length - 1]).Split('-')[0];
                            if (d.OriNumber.Trim() == orinumber)
                            {
                                foreach (var subfolder2 in subfolders2)
                                {
                                    var files = new DirectoryInfo(subfolder2).GetFiles();
                                    string[] cutpath2 = subfolder2.Split(Path.DirectorySeparatorChar);
                                    string productnumber = (cutpath2[cutpath2.Length - 1]).Split('_')[0];
                                    if (d.ProductNumber.Trim() == productnumber)
                                    {
                                        foreach (var file in files)
                                        {
                                            if (d.BatchNumber == file.Name.Replace(".pdf", "") && Directory.Exists(d.FilePathTo.Replace(d.FilePathTo.Split('\\').Last(), "")))
                                            {
                                                File.Copy(file.FullName, d.FilePathTo.Replace(d.FilePathTo.Split('\\').Last(), file.Name), true);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                if (isLast.ToString().ToLower() == "yes")
                {
                    var aaa = from pick in dtPickupTest.AsEnumerable()
                             where pick["isCompleted"].ToString().ToLower() == "false"
                             join coa in dtCOA.AsEnumerable() on pick["Customnumber"].ToString() equals coa["JDE客戶代碼"].ToString() into jj
                             from j in jj
                             select pick;

                    if (aaa.Count() > 0)
                    {
                        var bbb = aa.AsEnumerable().CopyToDataTable();
                        var ccc = from b in bbb.AsEnumerable()
                                  join d in dtPickupProductsAll.AsEnumerable() on b["PickupNumber"].ToString() equals d["PickupNumber"].ToString().Replace(" ", "") into kk
                                  from k in kk
                                  select new
                                  {
                                      //SOnumber = b["SOnumber"].ToString(),
                                      FilePathTo = b["FilePathTo"].ToString(),
                                      OriNumber = b["Orinumber"].ToString(),
                                      PickupNumber = b["PickupNumber"].ToString(),
                                      ProductNumber = k["Productnnumber"].ToString(),
                                      BatchNumber = k["Batchnumber"].ToString()
                                  };
                        var ddd = ccc.ToList();
                        foreach (var d in ddd)
                        {
                            foreach (var subfolder1 in subfolders1)
                            {
                                string[] subfolders2 = Directory.GetDirectories(subfolder1);
                                string[] cutpath1 = subfolder1.Split(Path.DirectorySeparatorChar);
                                string orinumber = (cutpath1[cutpath1.Length - 1]).Split('-')[0];
                                if (d.OriNumber.Trim() == orinumber)
                                {
                                    foreach (var subfolder2 in subfolders2)
                                    {
                                        var files = new DirectoryInfo(subfolder2).GetFiles();
                                        string[] cutpath2 = subfolder2.Split(Path.DirectorySeparatorChar);
                                        string productnumber = (cutpath2[cutpath2.Length - 1]).Split('_')[0];
                                        if (d.ProductNumber.Trim() == productnumber)
                                        {
                                            foreach (var file in files)
                                            {
                                                if (d.BatchNumber == file.Name.Replace(".pdf", "") && Directory.Exists(d.FilePathTo.Replace(d.FilePathTo.Split('\\').Last(), "")))
                                                {
                                                    File.Copy(file.FullName, d.FilePathTo.Replace(d.FilePathTo.Split('\\').Last(), file.Name), true);
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch(Exception ex)
            {
                strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            return false;
        }
    }
}
