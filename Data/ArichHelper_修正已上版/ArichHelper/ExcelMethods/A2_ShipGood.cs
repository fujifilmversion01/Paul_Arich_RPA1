using ArichHelper.Activity;
using ArichHelper.Comm;
using ArichHelper.Enums;
using ArichHelper.Model;
using ArichHelper.PDF;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using logMessage.CommUiltility;
using logMessage.Enums;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Runtime.Remoting.Contexts;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;


namespace ArichHelper.ExcelMethods
{
    public class A2_ShipGood
    {
        public A2_ShipGood(CommModel comModel, ExcelMethods excelmethod, ProductComparer comp,  LogMessageMethods logMessage, AllTables allTables)
        {

            //執行出貨
            Do(comModel, allTables);

            //紀錄
            if (comModel.isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
               //throw new Exception(comModel.strErrorMessage);
            }

            //取的當天的累加執行表table只取沒有完成的
            comModel.ShipTablePath = System.IO.Path.Combine(comModel.strFileToPath, "出貨Table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.ShipTablePath))
                Directory.CreateDirectory(comModel.ShipTablePath);

            if (!File.Exists(Path.Combine(comModel.ShipTablePath, "出貨.xlsx")))
            {
                allTables.dtShipTest = allTables.dtShip.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.ShipTablePath, comModel.time, out System.Data.DataTable dtTempShipAll, out string strErrorMessage, EnumPdfType.Ship);
                allTables.dtTempShipAll =dtTempShipAll;
                comModel.strErrorMessage=strErrorMessage;
                //當日如果是空白的，則為當次，
                if (allTables.dtTempShipAll.Rows.Count == 0)
                {
                    allTables.dtShipTest = allTables.dtShip.Copy();
                }
                else
                {
                    //根據當次匯入有沒有來判別
                    if (allTables.dtShip.Rows.Count == 0)
                    {
                        if (allTables.dtTempShipAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            allTables.dtShipTest = (from dr in allTables.dtTempShipAll.AsEnumerable()
                                                    where dr["isCompleted"].ToString().ToLower() == "false"
                                                    select dr).CopyToDataTable();
                        }
                        else
                        {
                            allTables.dtShipTest = allTables.dtShip.Copy();
                        }
                    }
                    else
                    {
                        //先將當次與當日全部的並在一起
                        allTables.dtShipAll = allTables.dtTempShipAll.ToListDictionary().Union(allTables.dtShip.ToListDictionary()).ToList().ToDataTable();

                        //先找看看當日是否還有沒完成的, 跟當次的比對是否在這一次也有進來, 有的話刪除新的, 沒有的話用舊的
                        if (allTables.dtTempShipAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            var dtwithfail = (from dr in allTables.dtTempShipAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "false"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithfail.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtShipAll.Rows)
                                {
                                    if (dr["PickupNumber"].ToString() == dr2["PickupNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString() &&
                                        dr2["Source"].ToString().ToLower() == "new")
                                    {
                                        allTables.dtShipAll.Rows.Remove(dr2);
                                        break;
                                    }
                                }
                            }

                            if (allTables.dtTempShipAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                            {
                                var dtwithtrue = (from dr in allTables.dtTempShipAll.AsEnumerable()
                                                  where dr["isCompleted"].ToString().ToLower() == "true"
                                                  select dr).CopyToDataTable();

                                foreach (DataRow dr in dtwithtrue.Rows)
                                {
                                    foreach (DataRow dr2 in allTables.dtShipAll.Rows)
                                    {
                                        if (dr["PickupNumber"].ToString() == dr2["PickupNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                        {
                                            if (dr2["isCompleted"].ToString().ToLower() == "true")
                                            {
                                                continue;
                                            }
                                            else
                                            {
                                                allTables.dtShipAll.Rows.Remove(dr2);
                                                break;
                                            }
                                        }
                                    }
                                }
                            }

                            allTables.dtShipTest = (from dr in allTables.dtShipAll.AsEnumerable()
                                                    where dr["isCompleted"].ToString().ToLower() == "false"
                                                    select dr).CopyToDataTable();
                        }
                        //當日全部都已經完成了
                        else
                        {
                            var dtwithtrue = (from dr in allTables.dtTempShipAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithtrue.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtShipAll.Rows)
                                {
                                    if (dr["PickupNumber"].ToString() == dr2["PickupNumber"].ToString())
                                    {
                                        if (dr2["isCompleted"].ToString().ToLower() == "true")
                                        {
                                            continue;
                                        }
                                        else
                                        {
                                            allTables.dtShipAll.Rows.Remove(dr2);
                                            break;
                                        }
                                    }
                                }
                            }

                            //如果當日全部都已完成, 這批進來的又跟原本的一模一樣, 則給一個空的
                            if (allTables.dtShipAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                            {
                                allTables.dtShipTest = (from dr in allTables.dtShipAll.AsEnumerable()
                                                        where dr["isCompleted"].ToString().ToLower() == "false"
                                                        select dr).CopyToDataTable();
                            }
                        }
                    }
                }
            }

            //傳出前做一次distinct, 確保不會重複
            if (allTables.dtShipTest.Rows.Count > 0)
                allTables.dtShipTest = allTables.dtShipTest.ToListDictionary().Distinct(comp).ToList().ToDataTable();

            allTables.dtShipTest.TableName = "本次出貨table(含當日未完成處理的)";      
        }

        public bool Do(CommModel comModel, AllTables allTables)
        {
            A2_ShipGood_Model shipModel = new A2_ShipGood_Model();

            comModel.strErrorMessage = null;

            //初始化結果集
            allTables.dtShip = CommUtility.CreateShipTable();


            try
            {
                foreach (var d in allTables.dictShipFiles)
                {
                    shipModel.iPageindex = 0;
                    shipModel.iTotalPage = 0;
                    shipModel.iStartPage = 1;
                    shipModel.iEndPage = 1;
                    shipModel.strSOold = string.Empty;

                    for (int i = 0; i <= d.Value.Count - 1; i++)
                    {
                        //初始化參數
                        shipModel.Init();

                        shipModel.isCheckedPrintDate = true;

                        shipModel.iPageindex++;
                        string[] listPerpage = d.Value[i].ToString().Split(new string[] { Environment.NewLine, "\n", "\r\n" }, StringSplitOptions.RemoveEmptyEntries);
                        foreach (string strTextLine in listPerpage)
                        {
                            if (new Regex("[出貨單]{3}").Match(strTextLine.Replace(" ", "")).Success)
                            {
                                //開始頁和結束頁的調整
                                shipModel.iStartPage = shipModel.iPageindex;

                                if (new Regex("[管藥出貨單]{5}").Match(strTextLine.Replace(" ", "")).Success)
                                    shipModel.IsCDShip = true;

                                shipModel.IsHeaderBlock = true;
                                shipModel.IsOtherBlock = false;
                            }
                            if (strTextLine.Replace(" ", "").IndexOf("倉管簽收") > -1)
                            {
                                shipModel.IsHeaderBlock = false;
                                shipModel.IsOtherBlock = false;
                            }

                            //沒有找到才要進去找 找到就跳過
                            if (shipModel.IsHeaderBlock)
                            {
                                //找客戶號碼
                                if (!shipModel.isCheckedCustomerNumber)
                                    shipModel.isCheckedCustomerNumber = CheckCustomerNumber(ref shipModel.strCustomerNo, strTextLine);

                                ////找列印日期
                                //if (!isCheckedPrintDate)
                                //    isCheckedPrintDate = CheckPrintDate(ref strPrintDate, strTextLine);

                                //找客戶訂單編號
                                if (!shipModel.isCheckedOrderNumber)
                                    shipModel.isCheckedOrderNumber = CheckOrderNumber(ref shipModel.strSO, strTextLine, allTables.strarraySOSettings);

                                //確定是否有發票跟折讓單
                                if (!shipModel.isCheckRD)
                                    shipModel.isCheckRD = CheckReciptDiscountExist(ref shipModel.IsReceiptExist, ref shipModel.IsDiscountExist, strTextLine);

                                //找撿貨單號
                                if (!shipModel.isCheckPickupNumber)
                                    shipModel.isCheckPickupNumber = CheckPickupNumber(ref shipModel.strPickupNumber, strTextLine);
                            }

                            if (strTextLine.Replace(" ", "").IndexOf("貨號") > -1)
                            {
                                if (shipModel.strSO != "N/A")
                                {
                                    if (shipModel.strSOold != shipModel.strSO)
                                    {
                                        shipModel.iEndPage = shipModel.iPageindex;
                                        DataRow dr = allTables.dtShip.NewRow();
                                        dr[columnName: "PickupNumber"] = shipModel.strPickupNumber;
                                        dr[columnName: "Customnumber"] = shipModel.strCustomerNo;
                                        dr[columnName: "SOnumber"] = shipModel.strSO;
                                        dr[columnName: "Shipdate"] = comModel.time.ToString("yyyyMMdd");
                                        dr[columnName: "StartPage"] = shipModel.iStartPage.ToString();
                                        dr[columnName: "EndPage"] = shipModel.iEndPage.ToString();
                                        dr[columnName: "isReciptexist"] = shipModel.IsReceiptExist.ToString();
                                        dr[columnName: "isDiscountexist"] = shipModel.IsDiscountExist.ToString();
                                        dr[columnName: "isCDShip"] = shipModel.IsCDShip.ToString();
                                        dr[columnName: "Filepath"] = d.Key;
                                        dr[columnName: "SplitFilepath"] = string.Empty;
                                        dr[columnName: "FilePathTo"] = string.Empty;
                                        dr[columnName: "isCompleted"] = "false";
                                        dr[columnName: "Source"] = "new";
                                        allTables.dtShip.Rows.Add(dr);
                                        shipModel.strSOold = shipModel.strSO;
                                        break;
                                    }
                                    else
                                    {
                                        shipModel.iEndPage = shipModel.iPageindex;
                                        foreach (DataRow drow in allTables.dtShip.AsEnumerable().Where(r => r["SOnumber"].ToString() == shipModel.strSOold && r["Filepath"].ToString() == d.Key))
                                        {
                                            drow[columnName: "Endpage"] = shipModel.iEndPage.ToString();
                                        }
                                    }
                                }
                                //不正常的寫入辨識不出的table dtUnrecognize
                                else
                                {
                                    int itype = (int)EnumPdfType.Ship;
                                    shipModel.iEndPage = shipModel.iPageindex;
                                    DataRow dr = allTables.dtUnrecognize.NewRow();
                                    dr[columnName: "Customnumber"] = shipModel.strCustomerNo;
                                    dr[columnName: "SOnumber"] = shipModel.strSO;
                                    dr[columnName: "ReciptNumber"] = string.Empty;
                                    dr[columnName: "Startpage"] = shipModel.iStartPage.ToString();
                                    dr[columnName: "PDFtype"] = itype.ToString();
                                    dr[columnName: "Endpage"] = shipModel.iEndPage.ToString();
                                    dr[columnName: "FilePath"] = d.Key;
                                    allTables.dtUnrecognize.Rows.Add(dr);
                                    break;
                                }

                            }
                        }
                        shipModel.iTotalPage++;
                    }
                }

            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            return false;

        }
        private bool CheckCustomerNumber(ref string strCustomNumber, string strTextLine)
        {
            string strRegex = string.Empty;
            for (int i = 1; i <= 2; i++)
            {
                if (i == 1)
                {
                    strRegex = "^[0-9]{7}";
                }
                else if (i == 2)
                {
                    strRegex = "^[0-9]{8}";
                }
            }

            Match m = new Regex(strRegex).Match(strTextLine);
            if (m.Success)
            {
                strCustomNumber = m.Value;
                return true;
            }
            return false;
        }
        private bool CheckOrderNumber(ref string strOrderNumber, string strTextLine, List<string> listSettings)
        {
            string strRegex = string.Empty;
            bool isReverse = false;
            foreach (string set in listSettings)
            {
                //有兩種可能 做兩次
                for (int i = 1; i <= 2; i++)
                {
                    switch (i)
                    {
                        //英文字在前面
                        case 1:
                            strRegex = "[0-9]{8}" + set + @"(?=\s[0-9A-Z]{10}$)";
                            isReverse = true;
                            break;
                        case 2:
                            strRegex = set + @"[0-9]{8}(?=\s[0-9A-Z]{10}$)";
                            isReverse = false;
                            break;
                    }

                    Match m = new Regex(strRegex).Match(strTextLine);
                    if (m.Success)
                    {
                        if (isReverse)
                        {
                            string strpart1 = strOrderNumber = m.Value.Substring(0, 8);
                            string strpart2 = strOrderNumber = m.Value.Substring(8, 2);
                            strOrderNumber = strpart2 + strpart1;
                            return true;
                        }
                        else
                        {
                            strOrderNumber = m.Value;
                            return true;
                        }

                    }
                }
            }
            return false;
        }
        private bool CheckReciptDiscountExist(ref bool isReceiptExist, ref bool isDiscountExist, string strTextLine)
        {

            for (int i = 1; i <= 4; i++)
            {
                string strRegex = string.Empty;
                switch (i)
                {
                    case 1:
                        strRegex = @"(?<=\W)YY";
                        Match m1 = new Regex(strRegex).Match(strTextLine);
                        if (m1.Success)
                        {
                            isReceiptExist = true;
                            isDiscountExist = true;
                            return true;
                        }
                        break;
                    case 2:
                        strRegex = @"(?<=\W)YN";
                        Match m2 = new Regex(strRegex).Match(strTextLine);
                        if (m2.Success)
                        {
                            isReceiptExist = true;
                            isDiscountExist = false;
                            return true;
                        }
                        break;
                    case 3:
                        strRegex = @"(?<=\W)NY";
                        Match m3 = new Regex(strRegex).Match(strTextLine);
                        if (m3.Success)
                        {
                            isReceiptExist = false;
                            isDiscountExist = true;
                            return true;
                        }
                        break;
                    case 4:
                        strRegex = @"(?<=\W)NN";
                        Match m4 = new Regex(strRegex).Match(strTextLine);
                        if (m4.Success)
                        {
                            isReceiptExist = false;
                            isDiscountExist = false;
                            return true;
                        }
                        break;
                }
            }
            return false;
        }
        private bool CheckPickupNumber(ref string strPickupNumber, string strTextLine)
        {
            string strRegex = "[撿貨單號]{4}[0-9]{8}";

            Match m = new Regex(strRegex).Match(strTextLine.Replace(" ", ""));
            if (m.Success)
            {
                strPickupNumber = m.Value.Replace("撿貨單號", "");
                return true;
            }

            return false;
        }   

    }
}
