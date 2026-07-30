using Accord.Math;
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
    public class A3_Invoice
    {
     
        public A3_Invoice(CommModel comModel,  ExcelMethods excelmethod, ProductComparer comp, LogMessageMethods logMessage, AllTables allTables)
        {

            A3_Invoice_Model a3_Model = new A3_Invoice_Model();
            Do2(allTables,  comModel,  a3_Model);

            //紀錄
            if (comModel.isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                throw new Exception(comModel.strErrorMessage);
            }
            //取的當天的累加執行表table只取沒有完成的
            comModel.ReciptTablePath = System.IO.Path.Combine(comModel.strFileToPath, "發票Table", comModel.time.ToString("yyyyMMdd"));
            if (!Directory.Exists(comModel.ReciptTablePath))
                Directory.CreateDirectory(comModel.ReciptTablePath);
            if (!File.Exists(Path.Combine(comModel.ReciptTablePath, "發票.xlsx")))
            {
                allTables.dtReciptTest = allTables.dtRecipt.Copy();
            }
            else
            {
                comModel.isError = excelmethod.GetTotalTable(comModel.ReciptTablePath, comModel.time, out System.Data.DataTable dtTempReciptAll,out string strErrorMessage, EnumPdfType.Recipt);
                allTables.dtTempReciptAll = dtTempReciptAll;
                comModel.strErrorMessage=strErrorMessage;
                //當日如果是空白的，則為當次，
                if (allTables.dtTempReciptAll.Rows.Count == 0)
                {
                    allTables.dtReciptTest = allTables.dtRecipt.Copy();
                }
                else
                {
                    //根據當次匯入有沒有來判別
                    if (allTables.dtRecipt.Rows.Count == 0)
                    {
                        if (allTables.dtTempReciptAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            allTables.dtReciptTest = (from dr in allTables.dtTempReciptAll.AsEnumerable()
                                                      where dr["isCompleted"].ToString().ToLower() == "false"
                                                      select dr).CopyToDataTable();
                        }
                        else
                        {
                            allTables.dtReciptTest = allTables.dtRecipt.Copy();
                        }
                    }
                    else
                    {
                        //先將當次與當日全部的並在一起
                        allTables.dtReciptAll = allTables.dtTempReciptAll.ToListDictionary().Union(allTables.dtRecipt.ToListDictionary()).ToList().ToDataTable();

                        //先找看看當日是否還有沒完成的, 跟當次的比對是否在這一次也有進來, 有的話刪除新的, 沒有的話用舊的
                        if (allTables.dtTempReciptAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                        {
                            var dtwithfail = (from dr in allTables.dtTempReciptAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "false"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithfail.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtReciptAll.Rows)
                                {
                                    if (dr["ReciptNumber"].ToString() == dr2["ReciptNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString() &&
                                        dr2["Source"].ToString().ToLower() == "new")
                                    {
                                        allTables.dtReciptAll.Rows.Remove(dr2);
                                        break;
                                    }
                                }
                            }

                            if (allTables.dtTempReciptAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                            {
                                var dtwithtrue = (from dr in allTables.dtTempReciptAll.AsEnumerable()
                                                  where dr["isCompleted"].ToString().ToLower() == "true"
                                                  select dr).CopyToDataTable();

                                foreach (DataRow dr in dtwithtrue.Rows)
                                {
                                    foreach (DataRow dr2 in allTables.dtReciptAll.Rows)
                                    {
                                        if (dr["ReciptNumber"].ToString() == dr2["ReciptNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                        {
                                            if (dr2["isCompleted"].ToString().ToLower() == "true")
                                            {
                                                continue;
                                            }
                                            else
                                            {
                                                allTables.dtReciptAll.Rows.Remove(dr2);
                                                break;
                                            }
                                        }
                                    }
                                }
                            }

                            allTables.dtReciptTest = (from dr in allTables.dtReciptAll.AsEnumerable()
                                                      where dr["isCompleted"].ToString().ToLower() == "false"
                                                      select dr).CopyToDataTable();
                        }
                        //當日全部都已經完成了
                        else
                        {
                            var dtwithtrue = (from dr in allTables.dtTempReciptAll.AsEnumerable()
                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                              select dr).CopyToDataTable();

                            foreach (DataRow dr in dtwithtrue.Rows)
                            {
                                foreach (DataRow dr2 in allTables.dtReciptAll.Rows)
                                {
                                    if (dr["ReciptNumber"].ToString() == dr2["ReciptNumber"].ToString() && dr["SOnumber"].ToString() == dr2["SOnumber"].ToString())
                                    {
                                        if (dr2["isCompleted"].ToString().ToLower() == "true")
                                        {
                                            continue;
                                        }
                                        else
                                        {
                                            allTables.dtReciptAll.Rows.Remove(dr2);
                                            break;
                                        }
                                    }
                                }
                            }

                            //如果當日全部都已完成, 這批進來的又跟原本的一模一樣, 則給一個空的
                            if (allTables.dtReciptAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "false").FirstOrDefault() != null)
                            {
                                allTables.dtReciptTest = (from dr in allTables.dtReciptAll.AsEnumerable()
                                                          where dr["isCompleted"].ToString().ToLower() == "false"
                                                          select dr).CopyToDataTable();
                            }
                        }
                    }
                }
            }

            //傳出前做一次distinct, 確保不會重複
            if (allTables.dtReciptTest.Rows.Count > 0)
                allTables.dtReciptTest = allTables.dtReciptTest.ToListDictionary().Distinct(comp).ToList().ToDataTable();

            allTables.dtReciptTest.TableName = "本次發票table(含當日未完成處理的)";



        }
        public static bool Do2(AllTables allTables, CommModel comModel, A3_Invoice_Model a3_Model)
        {
            comModel.strErrorMessage = string.Empty;
            comModel.isError = false;
            DirectoryInfo d = new DirectoryInfo(comModel.ReciptFromPath);
            FileInfo[] files = d.GetFiles("*.pdf");
            try
            {
                foreach (var file in files)
                {
                    a3_Model.Init();
                    List<string> listInput = PDFMethods.ReadTextFromPDF(file.FullName);

                    a3_Model.isCheckedPrintDate = true;
                    a3_Model.isCheckedOrderNumber = true;
                    a3_Model.strSO = file.Name.Split(new string[] { "_" }, StringSplitOptions.RemoveEmptyEntries).First();
                    a3_Model.strReciptFilePath = file.FullName;
                    int index = 0;

                    string[] arraystrPerpage = listInput[0].ToString().Split(new string[] { Environment.NewLine, "\n", "\r\n" }, StringSplitOptions.RemoveEmptyEntries);

                    foreach (string strLine in arraystrPerpage)
                    {
                        //先判斷是哪一種類型的發票
                        if (arraystrPerpage.IndexOf(strLine) == 0)
                        {
                            if (new Regex("久裕企業股份有限公司").Match(strLine).Success)
                            {
                                a3_Model.iReciptType = 2;
                            }
                            else
                            {
                                a3_Model.iReciptType = 1;
                            }
                            continue;
                        }

                        //找客戶號
                        if (!a3_Model.isCheckedCustomerNumber && new Regex("客戶號").Match(strLine).Success && a3_Model.iReciptType == 1)
                        {
                            comModel.isError = CheckCustomerNumber2(ref a3_Model.strCustomerNo, strLine, a3_Model.iReciptType);
                            a3_Model.isCheckedCustomerNumber = true;
                        }
                        else if (!a3_Model.isCheckedCustomerNumber && a3_Model.iReciptType == 2 && new Regex("客戶號").Match(strLine).Success)
                        {
                            string strLine2 = arraystrPerpage[arraystrPerpage.IndexOf(strLine) - 1];
                            comModel.isError = CheckCustomerNumber2(ref a3_Model.strCustomerNo, strLine2, a3_Model.iReciptType);
                            a3_Model.isCheckedCustomerNumber = true;
                        }


                        //找發票號碼
                        if (!a3_Model.isCheckedReciptNumber && new Regex("發票號碼").Match(strLine).Success && a3_Model.iReciptType == 1)
                        {
                            a3_Model.strReciptNumber = CheckReciptNumber2(strLine, a3_Model);
                            //Console.WriteLine(a3_Model.strReciptNumber);
                            a3_Model.isCheckedReciptNumber = true;
                        }
                        else if (!a3_Model.isCheckedReciptNumber && a3_Model.iReciptType == 2 && new Regex("發票號碼").Match(strLine).Success || !a3_Model.isCheckedReciptNumber && a3_Model.iReciptType == 2 && arraystrPerpage.IndexOf(strLine) == index)
                        {
                            if (new Regex("發票號碼").Match(strLine).Success)
                            {
                                index = arraystrPerpage.IndexOf(strLine) + 1;
                                continue;
                            }
                            if (arraystrPerpage.IndexOf(strLine) == index)
                            {
                                a3_Model.strReciptNumber = CheckReciptNumber2(strLine, a3_Model);
                                a3_Model.isCheckedReciptNumber = true;
                                //Console.WriteLine("");
                            }
                        }

                        if (a3_Model.isCheckedCustomerNumber && a3_Model.isCheckedReciptNumber)
                        {

                            DataRow dr = allTables.dtRecipt.NewRow();
                            dr[columnName: "Customnumber"] = a3_Model.strCustomerNo;
                            dr[columnName: "SOnumber"] = a3_Model.strSO;
                            dr[columnName: "Reciptdate"] = comModel.time.ToString("yyyyMMdd");
                            dr[columnName: "Startpage"] = "1";
                            dr[columnName: "Endpage"] = listInput.Count;
                            dr[columnName: "Recipttype"] = a3_Model.iReciptType.ToString();
                            dr[columnName: "Reciptnumber"] = a3_Model.strReciptNumber;
                            dr[columnName: "FilePath"] = a3_Model.strReciptFilePath;
                            dr[columnName: "SplitFilepath"] = string.Empty;
                            dr[columnName: "FilePathTo"] = string.Empty;
                            dr[columnName: "isCompleted"] = "false";
                            dr[columnName: "Source"] = "new";
                            allTables.dtRecipt.Rows.Add(dr);
                            break;
                        }
                    }

                }
                return comModel.isError;
            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return comModel.isError;
            }

        }
      

        private static bool CheckCustomerNumber2(ref string strCustomNumber, string strTextLine, int iRecipttype)
        {
            if (iRecipttype == 1)
            {
                if (new Regex("[客戶號]{3}").Match(strTextLine.Replace(" ", "")).Success)
                {
                    string strRegex = "[0-9]{7}";
                    Match m = new Regex(strRegex).Match(strTextLine.Replace(" ", ""));
                    if (m.Success)
                    {
                        strCustomNumber = m.Value.Split(new string[] { @"\" }, StringSplitOptions.RemoveEmptyEntries).First();
                    }
                }
            }
            else if (iRecipttype == 2)
            {
                strCustomNumber = strTextLine.Split(new string[] { " " }, StringSplitOptions.RemoveEmptyEntries).First();
            }
            return false;
        }
        private static string CheckReciptNumber2(string strTextLine, A3_Invoice_Model a3_Model)
        {
            a3_Model.strReciptNumber = new Regex("[A-Z]{2}[0-9]{8}").Match(strTextLine).Value.Trim().Replace(" ", "");
            if (a3_Model.strReciptNumber.Length > 0)
            {
                return a3_Model.strReciptNumber;
            }
            else
            {
                return a3_Model.strReciptNumber;
            }
        }
    }
}
