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
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace ArichHelper.ExcelMethods
{
    public class A4_Discount
    {
        public A4_Discount(CommModel comModel, ExcelMethods excelmethod, ProductComparer comp, LogMessageMethods logMessage, AllTables allTables)
        {
            //A4_Discount_Model a4_Model = new A4_Discount_Model();
            //a4_Model.Init();

            Do(comModel, allTables);
            //紀錄
            if (comModel.isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                //throw new Exception(comModel.strErrorMessage);
            }


            //取的當天的累加執行表table只取沒有完成的
            comModel.DiscountTablePath = System.IO.Path.Combine(comModel.strFileToPath, "折讓Table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.DiscountTablePath))
                Directory.CreateDirectory(comModel.DiscountTablePath);

            if (!File.Exists(Path.Combine(comModel.DiscountTablePath, "折讓.xlsx")))
            {
                allTables.dtDiscountTest = allTables.dtDiscount.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.DiscountTablePath, comModel.time, out System.Data.DataTable dtTempDiscountAll, out string strErrorMessage, EnumPdfType.Discount);
                allTables.dtTempDiscountAll= dtTempDiscountAll;
                comModel.strErrorMessage = strErrorMessage;
                //當日如果是空白的，則為當次，
                if (allTables.dtTempDiscountAll.Rows.Count == 0)
                {
                    allTables.dtDiscountTest = allTables.dtDiscount.Copy();
                }
                else
                {
                    //根據當次匯入有沒有來判別
                    if (allTables.dtDiscount.Rows.Count == 0)
                    {
                        if (allTables.dtTempDiscountAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            allTables.dtDiscountTest = (from dr in allTables.dtTempDiscountAll.AsEnumerable()
                                                        where dr["isCompleted"].ToString().ToLower() == "false"
                                                        select dr).CopyToDataTable();
                        }
                        else
                        {
                            allTables.dtDiscountAll = allTables.dtDiscount.Copy();
                        }
                    }
                    else
                    {
                        //先將當次與當日全部的並在一起
                        allTables.dtDiscountAll = allTables.dtTempDiscountAll.ToListDictionary().Union(allTables.dtDiscount.ToListDictionary()).ToList().ToDataTable();

                        //先找看看當日是否還有沒完成的, 跟當次的比對是否在這一次也有進來, 有的話刪除新的, 沒有的話用舊的
                        if (allTables.dtTempDiscountAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            var dtwithfail = (from dr in allTables.dtTempDiscountAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "false"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithfail.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtDiscountAll.Rows)
                                {
                                    if (dr["ReciptNumber"].ToString() == dr2["ReciptNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString() &&
                                        dr2["Source"].ToString().ToLower() == "new")
                                    {
                                        allTables.dtDiscountAll.Rows.Remove(dr2);
                                        break;
                                    }
                                }
                            }

                            if (allTables.dtTempDiscountAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                            {
                                var dtwithtrue = (from dr in allTables.dtTempDiscountAll.AsEnumerable()
                                                  where dr["isCompleted"].ToString().ToLower() == "true"
                                                  select dr).CopyToDataTable();

                                foreach (DataRow dr in dtwithtrue.Rows)
                                {
                                    foreach (DataRow dr2 in allTables.dtDiscountAll.Rows)
                                    {
                                        if (dr["ReciptNumber"].ToString() == dr2["ReciptNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                        {
                                            if (dr2["isCompleted"].ToString().ToLower() == "true")
                                            {
                                                continue;
                                            }
                                            else
                                            {
                                                allTables.dtDiscountAll.Rows.Remove(dr2);
                                                break;
                                            }
                                        }
                                    }
                                }
                            }

                            allTables.dtDiscountTest = (from dr in allTables.dtDiscountAll.AsEnumerable()
                                                        where dr["isCompleted"].ToString().ToLower() == "false"
                                                        select dr).CopyToDataTable();
                        }
                        //當日全部都已經完成了
                        else
                        {
                            var dtwithtrue = (from dr in allTables.dtTempDiscountAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithtrue.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtDiscountAll.Rows)
                                {
                                    if (dr["ReciptNumber"].ToString() == dr2["ReciptNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                    {
                                        if (dr2["isCompleted"].ToString().ToLower() == "true")
                                        {
                                            continue;
                                        }
                                        else
                                        {
                                            allTables.dtDiscountAll.Rows.Remove(dr2);
                                            break;
                                        }
                                    }
                                }
                            }

                            //如果當日全部都已完成, 這批進來的又跟原本的一模一樣, 則給一個空的
                            if (allTables.dtDiscountAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                            {
                                allTables.dtDiscountTest = (from dr in allTables.dtDiscountAll.AsEnumerable()
                                                            where dr["isCompleted"].ToString().ToLower() == "false"
                                                            select dr).CopyToDataTable();
                            }
                        }
                    }
                }
            }

            //傳出前做一次distinct, 確保不會重複
            if (allTables.dtDiscountTest.Rows.Count > 0)
                allTables.dtDiscountTest = allTables.dtDiscountTest.ToListDictionary().Distinct(comp).ToList().ToDataTable();

            allTables.dtDiscountTest.TableName = "本次折讓table(含當日未完成處理的)";
        }

        public static bool Do(CommModel comModel, AllTables allTables)
        {
            A4_Discount_Model Discount_Model = new A4_Discount_Model();
            comModel.strErrorMessage = null;

            try
            {
                foreach (var d in allTables.dictDiscountFiles)
                {
                    Discount_Model.iPageindex = 0;
                    Discount_Model.iTotalPage = 0;
                    Discount_Model.iStartPage = 1;
                    Discount_Model.iEndPage = 1;

                    for (int i = 0; i <= d.Value.Count - 1; i++)
                    {
                        //初始化參數
                        Discount_Model.Init();

                        Discount_Model.isCheckedPrintDate = true;
                        Discount_Model.IsEndBlock = false;

                        Discount_Model.iPageindex++;
                        //Console.WriteLine(d.Value[i].ToString());
                        string[] listPerpage = d.Value[i].ToString().Split(new string[] { Environment.NewLine, "\n", "\r\n" }, StringSplitOptions.RemoveEmptyEntries);
                        foreach (string strTextLine in listPerpage)
                        {

                            //搜尋開頭
                            if (new Regex("^\\S+[有限公司]{4}").Match(strTextLine.Replace(" ", "")).Success)
                            {
                                //開始頁和結束頁的調整
                                Discount_Model.iStartPage = Discount_Model.iPageindex;

                                Discount_Model.IsHeaderBlock = true;
                                Discount_Model.IsOtherBlock = false;
                            }
                            //搜尋下半部
                            if (new Regex("^[0-9]{5,8}[/]{1}[0-9]{5,8}").Match(strTextLine.Replace(" ", "/")).Success)
                            {
                                Discount_Model.IsHeaderBlock = false;
                                Discount_Model.IsOtherBlock = true;
                            }
                            if (new Regex("[銷貨折讓]{4}").Match(strTextLine).Success)
                            {
                                Discount_Model.IsEndBlock = true;
                            }


                            if (Discount_Model.IsHeaderBlock)
                            {
                                //if (!Discount_Model.isCheckedPrintDate)
                                //    //找列印日期
                                //    Discount_Model.isCheckedPrintDate = CheckPrintDate(ref strPrintDate, strTextLine);
                                if (!Discount_Model.isCheckedReciptNumber)
                                    //找發票號碼
                                    Discount_Model.isCheckedReciptNumber = CheckReciptNumber(ref Discount_Model.strReciptNumber, strTextLine);

                            }
                            if (Discount_Model.IsOtherBlock)
                            {
                                //找客戶號碼
                                if (!Discount_Model.isCheckedCustomerNumber)
                                    Discount_Model.isCheckedCustomerNumber = CheckCustomerNumber(ref Discount_Model.strCustomerNo, strTextLine);
                                //找訂單編號
                                if (!Discount_Model.isCheckedOrderNumber)
                                    Discount_Model.isCheckedOrderNumber = CheckOrderNumber(ref Discount_Model.strSO, strTextLine, allTables.strarraySOSettings);
                            }
                            if (Discount_Model.isCheckedReciptNumber && Discount_Model.IsEndBlock)
                            //if (Discount_Model.isCheckedCustomerNumber && Discount_Model.isCheckedReciptNumber && Discount_Model.isCheckedPrintDate)
                            {
                                if (Discount_Model.strSO != "N/A")
                                {
                                    if (Discount_Model.strSOold != Discount_Model.strSO)
                                    {
                                        Discount_Model.iEndPage = Discount_Model.iPageindex;
                                        DataRow dr = allTables.dtDiscount.NewRow();
                                        dr[columnName: "SOnumber"] = Discount_Model.strSO;
                                        dr[columnName: "Customnumber"] = Discount_Model.strCustomerNo;
                                        dr[columnName: "ReciptNumber"] = Discount_Model.strReciptNumber;
                                        dr[columnName: "Discountdate"] = comModel.time.ToString("yyyyMMdd");
                                        dr[columnName: "StartPage"] = Discount_Model.iStartPage.ToString();
                                        dr[columnName: "EndPage"] = Discount_Model.iEndPage.ToString();
                                        dr[columnName: "FilePath"] = d.Key;
                                        dr[columnName: "SplitFilepath"] = string.Empty;
                                        dr[columnName: "FilePathTo"] = string.Empty;
                                        dr[columnName: "isCompleted"] = "false";
                                        dr[columnName: "Source"] = "new";
                                        allTables.dtDiscount.Rows.Add(dr);
                                        Discount_Model.strSOold = Discount_Model.strSO;
                                        break;
                                    }
                                    else
                                    {
                                        Discount_Model.iEndPage = Discount_Model.iPageindex;
                                        foreach (DataRow drow in allTables.dtDiscount.AsEnumerable().Where(r => r["SOnumber"].ToString() == Discount_Model.strSOold && r["FilePath"].ToString() == d.Key))
                                        {
                                            drow[columnName: "Endpage"] = Discount_Model.iEndPage;
                                        }
                                    }
                                }
                                else
                                {
                                    Discount_Model.iEndPage = Discount_Model.iPageindex;
                                    int itype = (int)EnumPdfType.Discount;
                                    DataRow dr = allTables.dtUnrecognize.NewRow();
                                    dr[columnName: "Customnumber"] = Discount_Model.strCustomerNo;
                                    dr[columnName: "SOnumber"] = Discount_Model.strSO;
                                    dr[columnName: "ReciptNumber"] = Discount_Model.strReciptNumber;
                                    dr[columnName: "Startpage"] = Discount_Model.iStartPage.ToString();
                                    dr[columnName: "PDFtype"] = itype.ToString();
                                    dr[columnName: "Endpage"] = Discount_Model.iEndPage.ToString();
                                    dr[columnName: "FilePath"] = d.Key;
                                    allTables.dtUnrecognize.Rows.Add(dr);
                                    break;
                                }

                            }
                        }
                        Discount_Model.iTotalPage++;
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
     
        private static bool CheckCustomerNumber(ref string strCustomNumber, string strTextLine)
        {
            string strRegex = "^[0-9]{7,8}";
            Match m = new Regex(strRegex).Match(strTextLine);
            if (m.Success)
            {
                strCustomNumber = m.Value;
                return true;
            }
            return false;
        }
        private static bool CheckOrderNumber(ref string strOrderNumber, string strTextLine, List<string> listSettings)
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
                            strRegex = "[0-9]{8}" + set;
                            isReverse = true;
                            break;
                        case 2:
                            strRegex = set + "[0-9]{8}";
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
        private static bool CheckReciptNumber(ref string strReciptNumber, string strTextLine)
        {
            string strRegex = "[A-Z]{2}/[0-9]{8}";
            Match m = new Regex(strRegex).Match(strTextLine.Replace(" ", "/"));
            if (m.Success)
            {
                strReciptNumber = m.Value.Replace("/", "");
                return true;
            }
            return false;
        }

    }
}
