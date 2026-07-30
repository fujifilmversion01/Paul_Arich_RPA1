using ArichHelper.Comm;
using ArichHelper.Enums;
using ArichHelper.Model;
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
    public class A5_CD
    {
        public A5_CD(CommModel comModel, ExcelMethods excelmethod, ProductComparer comp, LogMessageMethods logMessage, AllTables allTables)
        {

            Do(comModel, allTables);
            //紀錄
            if (comModel.isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                //throw new Exception(comModel.strErrorMessage);
            }


            //取的當天的累加執行表table只取沒有完成的
            comModel.CDTablePath = System.IO.Path.Combine(comModel.strFileToPath, "管藥Table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.CDTablePath))
                Directory.CreateDirectory(comModel.CDTablePath);
            if (!File.Exists(Path.Combine(comModel.CDTablePath, "管藥.xlsx")))
            {
               allTables.dtCDTest = allTables.dtCD.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.CDTablePath, comModel.time, out System.Data.DataTable tempdtCDAll, out string strErrorMessage, EnumPdfType.CD);
                allTables.dtTempCDAll = tempdtCDAll;
                comModel.strErrorMessage = strErrorMessage;
                //當日如果是空白的，則為當次，
                if (allTables.dtTempCDAll.Rows.Count == 0)
                {
                    allTables.dtCDTest = allTables.dtCD.Copy();
                }
                else
                {
                    //根據當次匯入有沒有來判別
                    if (allTables.dtCD.Rows.Count == 0)
                    {
                        if (allTables.dtTempCDAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            allTables.dtCDTest = (from dr in tempdtCDAll.AsEnumerable()
                                        where dr["isCompleted"].ToString().ToLower() == "false"
                                        select dr).CopyToDataTable();
                        }
                        else
                        {
                            allTables.dtCDAll = allTables.dtCD.Copy();
                        }
                    }
                    else
                    {
                        //先將當次與當日全部的並在一起
                        allTables.dtCDAll = tempdtCDAll.ToListDictionary().Union(allTables.dtCD.ToListDictionary()).ToList().ToDataTable();

                        //先找看看當日是否還有沒完成的, 跟當次的比對是否在這一次也有進來, 有的話刪除新的, 沒有的話用舊的
                        if (tempdtCDAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            var dtwithfail = (from dr in tempdtCDAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "false"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithfail.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtCDAll.Rows)
                                {
                                    if (dr["SOnumber"].ToString() == dr2["SOnumber"].ToString() && dr2["Source"].ToString().ToLower() == "new")
                                    {
                                        allTables.dtCDAll.Rows.Remove(dr2);
                                        break;
                                    }
                                }
                            }

                            if (tempdtCDAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                            {
                                var dtwithtrue = (from dr in tempdtCDAll.AsEnumerable()
                                                  where dr["isCompleted"].ToString().ToLower() == "true"
                                                  select dr).CopyToDataTable();

                                foreach (DataRow dr in dtwithtrue.Rows)
                                {
                                    foreach (DataRow dr2 in allTables.dtCDAll.Rows)
                                    {
                                        if (dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                        {
                                            if (dr2["isCompleted"].ToString().ToLower() == "true")
                                            {
                                                continue;
                                            }
                                            else
                                            {
                                                allTables.dtCDAll.Rows.Remove(dr2);
                                                break;
                                            }
                                        }
                                    }
                                }
                            }

                            allTables.dtCDTest = (from dr in allTables.dtCDAll.AsEnumerable()
                                        where dr["isCompleted"].ToString().ToLower() == "false"
                                        select dr).CopyToDataTable();
                        }
                        //當日全部都已經完成了
                        else
                        {
                            var dtwithtrue = (from dr in tempdtCDAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithtrue.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtCDAll.Rows)
                                {
                                    if (dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                    {
                                        if (dr2["isCompleted"].ToString().ToLower() == "true")
                                        {
                                            continue;
                                        }
                                        else
                                        {
                                            allTables.dtCDAll.Rows.Remove(dr2);
                                            break;
                                        }
                                    }
                                }
                            }

                            //如果當日全部都已完成, 這批進來的又跟原本的一模一樣, 則給一個空的
                            if (allTables.dtCDAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                            {
                                allTables.dtCDTest = (from dr in allTables.dtCDAll.AsEnumerable()
                                            where dr["isCompleted"].ToString().ToLower() == "false"
                                            select dr).CopyToDataTable();
                            }
                        }
                    }
                }
            }

            //傳出前做一次distinct, 確保不會重複
            if (allTables.dtCDTest.Rows.Count > 0)
                allTables.dtCDTest = allTables.dtCDTest.ToListDictionary().Distinct(comp).ToList().ToDataTable();

            allTables.dtCDTest.TableName = "本次管藥table(含當日未完成處理的)";

        }

        public static bool Do(CommModel comModel, AllTables allTables)
        {
            A5_CD_Model CD_Model = new A5_CD_Model();

            comModel.strErrorMessage = null;

            try
            {
                foreach (var d in allTables.dictCDFiles)
                {
                    CD_Model.iPageindex = 0;
                    CD_Model.iTotalPage = 0;
                    CD_Model.iStartPage = 1;
                    CD_Model.iEndPage = 1;

                    for (int i = 0; i <= d.Value.Count - 1; i++)
                    {
                        //初始化參數
                        CD_Model.Init();

                        CD_Model.isCheckedPrintDate = true;

                        CD_Model.iPageindex++;
                        string[] listPerpage = d.Value[i].ToString().Split(new string[] { Environment.NewLine, "\n", "\r\n" }, StringSplitOptions.RemoveEmptyEntries);
                        foreach (string strTextLine in listPerpage)
                        {
                            if (new Regex("[管制藥品認購憑證]{8}").Match(strTextLine.Replace(" ", "")).Success)
                            {
                                //開始頁和結束頁的調整
                                CD_Model.iStartPage = CD_Model.iPageindex;

                                CD_Model.IsHeaderBlock = true;
                                CD_Model.IsOtherBlock = false;
                            }
                            //沒有找到才要進去找 找到就跳過
                            if (CD_Model.IsHeaderBlock)
                            {
                                //找客戶號碼
                                if (!CD_Model.isCheckedCustomerNumber)
                                    CD_Model.isCheckedCustomerNumber = CheckCustomerNumber(ref CD_Model.strCustomerNo, strTextLine);

                                //找列印日期
                                //if (!CD_Model.isCheckedPrintDate)
                                //    CD_Model.isCheckedPrintDate = CheckPrintDate(ref strPrintDate, strTextLine);

                                //找客戶訂單編號
                                if (!CD_Model.isCheckedOrderNumber)
                                    CD_Model.isCheckedOrderNumber = CheckOrderNumber(ref CD_Model.strSO, strTextLine, allTables.strarraySOSettings);
                            }

                            if (strTextLine.Replace(" ", "").IndexOf("藥品許可證字號") > -1)
                            {
                                //將正常的寫入table dtResult
                                if (CD_Model.strSO != "N/A")
                                {
                                    if (CD_Model.strSOold != CD_Model.strSO)
                                    {
                                        CD_Model.iEndPage = CD_Model.iPageindex;
                                        DataRow dr = allTables.dtCD.NewRow();
                                        dr[columnName: "Customnumber"] = CD_Model.strCustomerNo;
                                        dr[columnName: "SOnumber"] = CD_Model.strSO;
                                        dr[columnName: "CDdate"] = comModel.time.ToString("yyyyMMdd");
                                        dr[columnName: "Startpage"] = CD_Model.iStartPage;
                                        dr[columnName: "Endpage"] = CD_Model.iEndPage;
                                        dr[columnName: "FilePath"] = d.Key;
                                        dr[columnName: "SplitFilepath"] = string.Empty;
                                        dr[columnName: "FilePathTo"] = string.Empty;
                                        dr[columnName: "isCompleted"] = "false";
                                        dr[columnName: "Source"] = "new";
                                        allTables.dtCD.Rows.Add(dr);
                                        CD_Model.strSOold = CD_Model.strSO;
                                        break;
                                    }
                                    else
                                    {
                                        CD_Model.iEndPage = CD_Model.iPageindex;
                                        foreach (DataRow drow in allTables.dtCD.AsEnumerable().Where(r => r["SOnumber"].ToString() == CD_Model.strSOold && r["FilePath"].ToString() == d.Key))
                                        {
                                            drow[columnName: "Endpage"] = CD_Model.iEndPage;
                                        }
                                    }
                                    break;
                                }
                                //不正常的寫入辨識不出的table dtUnrecognize
                                else
                                {
                                    CD_Model.iEndPage = CD_Model.iPageindex;
                                    int itype = (int)EnumPdfType.CD;
                                    DataRow dr = allTables.dtUnrecognize.NewRow();
                                    dr[columnName: "Customnumber"] = CD_Model.strCustomerNo;
                                    dr[columnName: "SOnumber"] = CD_Model.strSO;
                                    dr[columnName: "ReciptNumber"] = string.Empty;
                                    dr[columnName: "Startpage"] = CD_Model.iStartPage.ToString();
                                    dr[columnName: "PDFtype"] = itype.ToString();
                                    dr[columnName: "Endpage"] = CD_Model.iEndPage.ToString();
                                    dr[columnName: "FilePath"] = d.Key;
                                    allTables.dtUnrecognize.Rows.Add(dr);
                                    break;
                                }
                            }
                        }
                        CD_Model.iTotalPage++;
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
            if (new Regex("[客戶代號]{4}").Match(strTextLine.Replace(" ", "")).Success)
            {
                string strRegex = "客戶代號：[0-9]{7}";
                Match m = new Regex(strRegex).Match(strTextLine.Replace(" ", ""));
                if (m.Success)
                {
                    strCustomNumber = m.Value.Replace("客戶代號：", "");
                    return true;
                }
            }
            return false;
        }
        private static bool CheckOrderNumber(ref string strOrderNumber, string strTextLine, List<string> listSettings)
        {
            string strRegex = string.Empty;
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
                            break;
                        case 2:
                            strRegex = set + "[0-9]{8}";
                            break;
                    }

                    Match m = new Regex(strRegex).Match(strTextLine);
                    if (m.Success)
                    {
                        strOrderNumber = m.Value;
                        return true;
                    }
                }
            }
            return false;
        }

        
    }
}
