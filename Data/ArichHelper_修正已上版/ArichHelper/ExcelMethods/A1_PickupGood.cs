using ArichHelper.Activity;
using ArichHelper.Comm;
using ArichHelper.Enums;
using ArichHelper.Model;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using iTextSharp.text.pdf;
using logMessage.CommUiltility;
using logMessage.Enums;
using Microsoft.Office.Interop.Excel;
using System;
using System.Activities;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.ServiceModel.Channels;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using DataTable = System.Data.DataTable;

namespace ArichHelper.ExcelMethods
{
    public class A1_PickupGood
    {
        public A1_PickupGood(CommModel comModel, ExcelMethods excelmethod, ProductComparer comp, LogMessageMethods logMessage, string strLogMessagePath, AllTables allTables)
        {
            comModel.isError = Do(allTables, comModel);

            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                throw new Exception(comModel.strErrorMessage);
            }


            allTables.dtPickupTest = allTables.dtPickup.Clone();
            allTables.dtPickupAll = allTables.dtPickup.Clone();

            #region 處理撿貨單重複問題
            comModel.PickupTablePath = System.IO.Path.Combine(comModel.strFileToPath, "撿貨Table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.PickupTablePath))
                Directory.CreateDirectory(comModel.PickupTablePath);

            if (!File.Exists(Path.Combine(comModel.PickupTablePath, "撿貨.xlsx")))
            {
                allTables.dtPickupTest = allTables.dtPickup.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.PickupTablePath, comModel.time, out DataTable tempdtPickupAll, out string strErrorMessage, EnumPdfType.Pickup);
                allTables.tempdtPickupAll = tempdtPickupAll;
                comModel.strErrorMessage = strErrorMessage;
                //紀錄
                if (comModel.isError)
                {
                    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                    throw new Exception(comModel.strErrorMessage);
                }


                //當日如果是空白的，則為當次，
                if (allTables.tempdtPickupAll.Rows.Count == 0)
                {
                    allTables.dtPickupTest = allTables.dtPickup.Copy();
                }
                else
                {
                    //根據當次匯入有沒有來判別
                    if (allTables.dtPickup.Rows.Count == 0)
                    {
                        if (allTables.tempdtPickupAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            allTables.dtPickupTest = (from dr in allTables.tempdtPickupAll.AsEnumerable()
                                                      where dr["isCompleted"].ToString().ToLower() == "false"
                                                      select dr).CopyToDataTable();
                        }
                        else
                        {
                            allTables.dtPickupTest = allTables.dtPickup.Copy();
                        }
                    }
                    else
                    {
                        //先將當次與當日全部的並在一起
                        allTables.dtPickupAll = allTables.tempdtPickupAll.ToListDictionary().Union(allTables.dtPickup.ToListDictionary()).ToList().ToDataTable();

                        //先找看看當日是否還有沒完成的, 跟當次的比對是否在這一次也有進來, 有的話刪除新的, 沒有的話用舊的
                        if (allTables.tempdtPickupAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            var dtwithfail = (from dr in allTables.tempdtPickupAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "false"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithfail.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtPickupAll.Rows)
                                {
                                    if (dr["PickupNumber"].ToString() == dr2["PickupNumber"].ToString() && dr2["Source"].ToString().ToLower() == "new")
                                    {
                                        allTables.dtPickupAll.Rows.Remove(dr2);
                                        break;
                                    }
                                }
                            }

                            if (allTables.tempdtPickupAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                            {
                                var dtwithtrue = (from dr in allTables.tempdtPickupAll.AsEnumerable()
                                                  where dr["isCompleted"].ToString().ToLower() == "true"
                                                  select dr).CopyToDataTable();

                                foreach (DataRow dr in dtwithtrue.Rows)
                                {
                                    foreach (DataRow dr2 in allTables.dtPickupAll.Rows)
                                    {
                                        if (dr["PickupNumber"].ToString() == dr2["PickupNumber"].ToString())
                                        {
                                            if (dr2["isCompleted"].ToString().ToLower() == "true")
                                            {
                                                continue;
                                            }
                                            else
                                            {
                                                allTables.dtPickupAll.Rows.Remove(dr2);
                                                break;
                                            }
                                        }
                                    }
                                }
                            }

                            allTables.dtPickupTest = (from dr in allTables.dtPickupAll.AsEnumerable()
                                                      where dr["isCompleted"].ToString().ToLower() == "false"
                                                      select dr).CopyToDataTable();
                        }
                        //當日全部都已經完成了
                        else
                        {
                            var dtwithtrue = (from dr in allTables.tempdtPickupAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithtrue.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtPickupAll.Rows)
                                {
                                    if (dr["PickupNumber"].ToString() == dr2["PickupNumber"].ToString())
                                    {
                                        if (dr2["isCompleted"].ToString().ToLower() == "true")
                                        {
                                            continue;
                                        }
                                        else
                                        {
                                            allTables.dtPickupAll.Rows.Remove(dr2);
                                            break;
                                        }
                                    }
                                }
                            }

                            //如果當日全部都已完成, 這批進來的又跟原本的一模一樣, 則給一個空的
                            if (allTables.dtPickupAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                            {
                                allTables.dtPickupTest = (from dr in allTables.dtPickupAll.AsEnumerable()
                                                          where dr["isCompleted"].ToString().ToLower() == "false"
                                                          select dr).CopyToDataTable();
                            }
                        }
                    }
                }
            }
            //傳出前做一次distinct, 確保不會重複
            if (allTables.dtPickupTest.Rows.Count > 0)
                allTables.dtPickupTest = allTables.dtPickupTest.ToListDictionary().Distinct(comp).ToList().ToDataTable();

            allTables.dtPickupTest.TableName = "本次出貨table(含當日未完成處理的)";
            #endregion

            #region 處理dtPickupSO

            allTables.dtPickupSOAll = allTables.dtPickupSO.Clone();
            allTables.dtPickupSOTest = allTables.dtPickupSO.Clone();

            comModel.PickupSoPath = System.IO.Path.Combine(comModel.strFileToPath, "撿貨SO對照Table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.PickupSoPath))
                Directory.CreateDirectory(comModel.PickupSoPath);

            if (!File.Exists(Path.Combine(comModel.PickupSoPath, "撿貨SO對照.xlsx")))
            {
                allTables.dtPickupSOTest = allTables.dtPickupSO.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.PickupSoPath, comModel.time, out DataTable tempdtPickupSOAll, out string strErrorMessage, EnumPdfType.PickupSO);
                allTables.tempdtPickupSOAll = tempdtPickupSOAll;
                comModel.strErrorMessage = strErrorMessage;
                //當日如果是空白的，則為當次，
                if (allTables.tempdtPickupSOAll.Rows.Count == 0)
                {
                    allTables.dtPickupSOTest = allTables.dtPickupSO.Copy();
                }
                else
                {
                    //根據當次匯入有沒有來判別
                    if (allTables.dtPickupSO.Rows.Count == 0)
                    {
                        if (allTables.tempdtPickupSOAll.AsEnumerable().Any(r => r["isCompleted"].ToString().ToLower() == "false"))
                        {
                            allTables.dtPickupSOTest = (from dr in allTables.tempdtPickupSOAll.AsEnumerable()
                                                        where dr["isCompleted"].ToString().ToLower() == "false"
                                                        select dr).CopyToDataTable();
                        }
                        else
                        {
                            allTables.dtPickupSOTest = allTables.dtPickupSO.Copy();
                        }
                    }
                    else
                    {
                        //先找看看當日是否還有沒完成的, 跟當次的比對是否在這一次也有進來, 有的話刪除新的, 沒有的話用舊的
                        if (allTables.tempdtPickupSOAll.AsEnumerable().Any(r => r["isCompleted"].ToString().ToLower() == "false"))
                        {
                            var dtwithfail = (from dr in allTables.tempdtPickupSOAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "false"
                                              select dr).CopyToDataTable();

                            allTables.dtPickupSOTest = allTables.dtPickupSO.ToListDictionary().Union(dtwithfail.ToListDictionary()).ToList().ToDataTable();
                        }

                    }
                }
            }
            #endregion

            #region 處理商品table
            allTables.dtPickupProductsAll = allTables.dtPickupProductsTest.Clone();
            comModel.PickupProductPath = System.IO.Path.Combine(comModel.strFileToPath, "撿貨單商品table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.PickupProductPath))
                Directory.CreateDirectory(comModel.PickupProductPath);

            if (!File.Exists(Path.Combine(comModel.PickupProductPath, "撿貨單商品.xlsx")))
            {
                allTables.dtPickupProductsAll = allTables.dtPickupProductsTest.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.PickupProductPath, comModel.time, out DataTable tempdtPickupProductAll, out string strErrorMessage, EnumPdfType.Products);
                allTables.tempdtPickupProductAll = tempdtPickupProductAll;
                comModel.strErrorMessage = strErrorMessage;
                //紀錄
                if (comModel.isError)
                {
                    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                    throw new Exception(comModel.strErrorMessage);
                }

                if (allTables.tempdtPickupProductAll.Rows.Count == 0)
                {
                    allTables.dtPickupProductsAll = allTables.dtPickupProductsTest.Copy();
                }
                else
                {
                    //當次加上當日全部的 去重複
                    allTables.dtPickupProductsAll = allTables.tempdtPickupProductAll.ToListDictionary().Union(allTables.dtPickupProductsTest.ToListDictionary()).ToList().ToDataTable();
                    if (allTables.dtPickupProductsAll.Rows.Count > 0)
                        allTables.dtPickupProductsAll = allTables.dtPickupProductsAll.ToListDictionary().Distinct(comp).ToList().ToDataTable();
                }
            }
            #endregion


            A1_PickupGood_All pickupAll = new A1_PickupGood_All(comModel, allTables, excelmethod);
        }

        public bool Do(AllTables allTables, CommModel comModel)
        {
            A1_PickupGood_Model pickupGoodModel = new A1_PickupGood_Model();
            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;

            try
            {
                if (string.IsNullOrEmpty(comModel.PickFromPath))
                {
                    comModel.PickFromPath = Path.Combine(comModel.ini_Data["Settings"]["LocalFolderPath"], "已處理", "撿貨", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"));

                }
                DirectoryInfo d = new DirectoryInfo(comModel.PickFromPath);
                //找xaml檔案
                FileInfo[] arrayfilesXML = d.GetFiles("*.xml");
                FileInfo[] arrayfilesPDF = d.GetFiles("*.pdf");


                foreach (FileInfo file in arrayfilesXML)
                {

                    //讀取xml檔案
                    DataSet ds = new DataSet();
                    ds.ReadXml(file.FullName);
                    pickupGoodModel.Init();
                    //寫入pickuptable

                    //撿貨單號
                    var a1 = ds.Tables[0];
                    pickupGoodModel.strPickupNumber = a1.Rows[0].Field<string>("PPS_NO").ToString();
                    //客戶代碼、名稱、地址
                    pickupGoodModel.strCustomCode = a1.Rows[0].Field<string>("CUST_CODE").ToString();
                    pickupGoodModel.strCustomname = a1.Rows[0].Field<string>("SHIP_NAME").ToString();
                    pickupGoodModel.strCustomAddress = a1.Rows[0].Field<string>("SHIP_ADD1").ToString();
                    //撿貨日、出貨日
                    pickupGoodModel.strPickupdate = a1.Rows[0].Field<string>("TASK_START_DATE").ToString();
                    pickupGoodModel.strShipdate = a1.Rows[0].Field<string>("DELIVERY_DATE").ToString();
                    //倉庫代碼
                    pickupGoodModel.strOriNumber = a1.Rows[0].Field<string>("FROM_WHS_CODE").ToString();


                    ///寫log xml 沒有與pdf一對 20240508

                    //開始頁 結束頁 根據pdf檔案來 開始頁為1 結束頁為最後一頁
                    using (PdfReader reader = new PdfReader(arrayfilesPDF.AsEnumerable().Where(x => x.Name.Split(new string[] { "_" }, StringSplitOptions.RemoveEmptyEntries)[0].Replace("-撿貨", "").Replace(".pdf", "").Equals(file.Name.Replace(".xml", ""))).FirstOrDefault().FullName))
                    {
                        string strStartPage = "1";
                        string strEndPage = reader.NumberOfPages.ToString();
                        string strFilePathFrom = arrayfilesPDF.AsEnumerable().Where(x => x.Name.Split(new string[] { "_" }, StringSplitOptions.RemoveEmptyEntries)[0].Replace("-撿貨", "").Replace(".pdf", "").Equals(file.Name.Replace(".xml", ""))).FirstOrDefault().FullName;

                        DataRow drNew = allTables.dtPickup.NewRow();
                        drNew["Customnumber"] = pickupGoodModel.strCustomCode;
                        drNew["Customname"] = pickupGoodModel.strCustomname;
                        drNew["CustomAddress"] = pickupGoodModel.strCustomAddress;
                        drNew["Pickupdate"] = pickupGoodModel.strPickupdate;
                        drNew["Shipdate"] = pickupGoodModel.strShipdate;
                        drNew["Startpage"] = strStartPage;
                        drNew["Endpage"] = strEndPage;
                        drNew["Orinumber"] = pickupGoodModel.strOriNumber;
                        drNew["PickupNumber"] = pickupGoodModel.strPickupNumber;
                        drNew["FilePathFrom"] = strFilePathFrom;
                        drNew["FilePathTo"] = string.Empty;
                        drNew["SplitFilePath"] = string.Empty;
                        drNew["isCompleted"] = "false";
                        drNew["Source"] = "new";

                        allTables.dtPickup.Rows.Add(drNew);

                        //看是否是多個sonumber 如果是的話要寫入多個table

                        if (ds.Tables.Count > 2)       //如果表大於2個
                        {
                            var a2 = ds.Tables[2];
                            //string[] arraySoNumber = a2.Rows[0].Field<string>("INFO1").ToString().Split(new string[] { " " }, StringSplitOptions.RemoveEmptyEntries);
                            string[] arraySoNumber = a2.AsEnumerable()
                                .SelectMany(row => (row.Field<string>("INFO1") ?? "")
                                    .Split(new string[] { " " }, StringSplitOptions.RemoveEmptyEntries))
                                .ToArray();

                            //撿貨SO對應表
                            for (int i = 0; i < arraySoNumber.Length; i++)
                            {

                                DataRow drNew2 = allTables.dtPickupSO.NewRow();
                                drNew2["PickupNumber"] = pickupGoodModel.strPickupNumber;
                                drNew2["SONumber"] = arraySoNumber[i].ToString();
                                drNew2["isCompleted"] = "false";


                                allTables.dtPickupSO.Rows.Add(drNew2);
                            }
                            reader.Close();


                            //商品表
                            foreach (DataRow dr in ds.Tables[1].Rows)
                            {
                                DataRow drNew3 = allTables.dtPickupProductsTest.NewRow();
                                drNew3["PickupNumber"] = pickupGoodModel.strPickupNumber;
                                //寫入pickupproducts table  2024/04/17調整

                                if (ds.Tables[1].Columns.Contains("PRODUCT"))
                                {
                                    drNew3["Productnnumber"] = dr["PRODUCT"].ToString();
                                }
                                else
                                {
                                    drNew3["Productnnumber"] = "";
                                }

                                if (ds.Tables[1].Columns.Contains("LOT_NO"))
                                {

                                    drNew3["Batchnumber"] = dr["LOT_NO"].ToString();
                                }
                                else
                                {
                                    drNew3["Batchnumber"] = "";
                                }


                                allTables.dtPickupProductsTest.Rows.Add(drNew3);
                            }
                        }

                        //Console.WriteLine(file.Name);
                    }

                }

                return comModel.isError;
            }
            catch (Exception ex)
            {
                comModel.isError = true;
                comModel.strErrorMessage = ex.StackTrace + ex.Message;
                Console.WriteLine(comModel.strErrorMessage);
                return comModel.isError;
            }
        }




    }
}
