using ArichHelper.Model;
using ArichHelper.PDF;
using IniParser.Model;
using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.IO;
using System.Linq;
using System.ServiceModel.Description;
using System.Text;
using System.Threading;
using System.Windows.Navigation;
using ArichHelper.Comm;
using logMessage.CommUiltility;
using logMessage.Enums;
using iTextSharp.text.pdf.parser;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using ArichHelper.ExcelMethods;
using System.Windows;
using TesseractOCR.Renderers;
using static iTextSharp.text.pdf.AcroFields;


namespace ArichHelper.Activity
{
    [DisplayName("久裕 - 分類步驟")]
    public sealed class Check4Items : CodeActivity
    {
        [Category("In/Output")]
        [DisplayName("01. 撿貨表")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtPickup { get; set; }

        [Category("Input")]
        [DisplayName("02. 出貨表")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtShip { get; set; }

        [Category("Input")]
        [DisplayName("03. 發票表")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtRecipt { get; set; }

        [Category("Input")]
        [DisplayName("04. 折讓表")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtDiscount { get; set; }

        [Category("Input")]
        [DisplayName("05. 管藥表")]
        [RequiredArgument]
        public InOutArgument<DataTable> InOutArg_dtCD { get; set; }

        [Category("Input")]
        [DisplayName("06. 撿貨SO對照表")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtPickupSO { get; set; }

        [Category("Input")]
        [DisplayName("07. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("08. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

        [Category("Output")]
        [DisplayName("09. 總表陣列")]
        [RequiredArgument]
        public OutArgument<List<PickupModelCompleted>> OutArg_listTotalReport { get; set; }

        [Category("Output")]
        [DisplayName("10. 明細表陣列")]
        [RequiredArgument]
        public OutArgument<List<ShipModelCompleted>> OutArg_listDetailReport { get; set; }

        [Category("Output")]
        [DisplayName("11. 總表table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtTotalReport { get; set; }

        [Category("Output")]
        [DisplayName("12. 明細表table")]
        [RequiredArgument]
        public OutArgument<DataTable> OutArg_dtDetailReport { get; set; }

        [Category("Input")]
        [DisplayName("13. 是否最後一次執行")]
        [RequiredArgument]
        public InArgument<string> InArg_IsLast { get; set; }

        [Category("Output")]
        [DisplayName("14. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("15. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {
            AllTables allTables = new AllTables();
            CommModel comModel = new CommModel();
            allTables.InitalDt_Total();

            //傳進來是單次 dtPickupTest
            allTables.dtPickupTest = context.GetValue(InOutArg_dtPickup);
            allTables.dtShipTest = context.GetValue(InOutArg_dtShip);
            allTables.dtReciptTest = context.GetValue(InOutArg_dtRecipt);
            allTables.dtDiscountTest = context.GetValue(InOutArg_dtDiscount);
            allTables.dtCDTest = context.GetValue(InOutArg_dtCD);
            allTables.dtPickupSOTest = context.GetValue(InArg_dtPickupSO);
            comModel.ini_Data = context.GetValue(InArg_iniData);
            comModel.time = context.GetValue(InArg_ExecuteTime);
            string isLast = context.GetValue(InArg_IsLast);

            comModel.isError = false;
            comModel.strErrorMessage = string.Empty;
            comModel.strLogMessagePath = comModel.ini_Data["Settings"]["LogMessagePath"];

            LogMessageMethods logMessage = new LogMessageMethods();



            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "配對開始");

            comModel.isError = DoCheck5items(allTables, comModel);

            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "配對結束");

            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "將檔案複製至完整開始");
            comModel.isError = DoCopyFileToCompleted(allTables, comModel);
            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "將檔案複製至完整結束");

            if (isLast.ToString().ToLower() == "yes")
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "將檔案複製至不完整開始");
                comModel.isError = DoCopyFileToNotCompleted(allTables, comModel);
                if (comModel.isError)
                {
                    //紀錄
                    logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                    context.SetValue(OutArg_IsError, comModel.isError);
                    context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
                }
                logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "將檔案複製至不完整結束");
            }

            //紀錄 總表確認
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "回寫table開始");
            comModel.isError = CommUtility.DoWriteResultTable(comModel.strErrorMessage, allTables);
            if (comModel.isError)
            {
                //紀錄
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, comModel.strErrorMessage);
                context.SetValue(OutArg_IsError, comModel.isError);
                context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            }
        
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(comModel.strLogMessagePath, comModel.time.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "回寫table結束");
            context.SetValue(InOutArg_dtPickup, allTables.dtPickupTest);
            context.SetValue(InOutArg_dtShip, allTables.dtShipTest);
            context.SetValue(InOutArg_dtRecipt, allTables.dtReciptTest);
            context.SetValue(InOutArg_dtDiscount, allTables.dtDiscountTest);
            context.SetValue(InOutArg_dtCD, allTables.dtCDTest);

            context.SetValue(OutArg_listTotalReport, allTables.listTotalReport);
            context.SetValue(OutArg_listDetailReport, allTables.listDetailReport);

            context.SetValue(OutArg_IsError, comModel.isError);
            context.SetValue(OutArg_strMessage, comModel.strErrorMessage);
            context.SetValue(OutArg_dtTotalReport, allTables.dtTotalReport);
            context.SetValue(OutArg_dtDetailReport, allTables.dtDetailReport);

        }

        private static string strFileToFullPath1 = string.Empty;
        private static string strFileToFullPath2 = string.Empty;
        private static string strFileToFullPath3 = string.Empty;
        



        //根據是否完整分配
        public static bool DoCheck5items(AllTables allTables, CommModel comModel)
        {
            comModel.strErrorMessage = string.Empty;
            comModel.isError = false;


            PDFMethods pdfmethod = new PDFMethods();

            //取得全部的撿貨單號
            var listPickupNumber = allTables.dtPickupTest.ToListDictionary().ToList();
       

            try
            {
             
                foreach (var list in listPickupNumber)
                {
                    PickupModelCompleted pickupmodel = new PickupModelCompleted();

                    pickupmodel.strPickupNumber = list["PickupNumber"].ToString();

                    int iSOCount = 0;
                    var listPickupSOTemp = new List<DataRow>();

                    //取得該撿貨單號對應的sonumber =>20240512應該是dtPickupSOAll
                    if (allTables.dtPickupSOTest.AsEnumerable().Any(x => x["PickupNumber"].ToString().Equals(list["PickupNumber"].ToString())))
                    {
                        //取得這個撿貨單號對應的所有so
                        //2024/1/5新增
                        listPickupSOTemp = allTables.dtPickupSOTest.AsEnumerable().Where(x => x["PickupNumber"].ToString().Equals(list["PickupNumber"])).ToList();

                        iSOCount = listPickupSOTemp.Count();
                        pickupmodel.iPickupSOCount = iSOCount;
                    }
                    else
                    {
                        pickupmodel.iPickupSOCount = 0;
                    }

                    //找看看出貨單中是否有listPickupSOTemp中的sonumber並計算共有幾份
                    if (iSOCount > 0)
                    {
                        int j = 1;
                        for (int i = 0; i < iSOCount; i++)
                        {
                            if (allTables.dtShipTest == null)
                            {
                                allTables.dtShipTest = CommUtility.CreateShipTable();
                            }
                            // 出貨總表存不存在 SONumber 
                            bool isExist = allTables.dtShipTest.AsEnumerable().Any(row => row["SOnumber"].ToString().Equals(listPickupSOTemp[i]["SONumber"].ToString()));
                            if (isExist)
                            {
                                pickupmodel.iShipNumber = j;

                                var ShipSelect = allTables.dtShipTest.AsEnumerable().Where(row => row["SOnumber"].ToString().Equals(listPickupSOTemp[i]["SONumber"].ToString())).FirstOrDefault();

                                ShipModelCompleted shipmodel = new ShipModelCompleted();
                                shipmodel.isShipExist = true;
                                shipmodel.strPickupNumber = list["PickupNumber"].ToString();
                                shipmodel.strSOnumber = ShipSelect["SOnumber"].ToString();
                                shipmodel.isReciptExist = bool.Parse(ShipSelect["isReciptexist"].ToString().ToLower());
                                shipmodel.isDiscountExist = bool.Parse(ShipSelect["isDiscountexist"].ToString().ToLower());
                                shipmodel.datePickup = list["Pickupdate"].ToString();
                                shipmodel.dateShip = list["Shipdate"].ToString();
                                shipmodel.strSHnumber = list["Orinumber"].ToString();
                                shipmodel.strCustormerNumber = list["Customnumber"].ToString();
                                shipmodel.strCustormerName = list["Customname"].ToString();
                                shipmodel.strCustormerAddress = list["CustomAddress"].ToString();

                                //20230327管制藥品出貨單要提供管要憑證才能出貨
                                shipmodel.isCDShip = bool.Parse(ShipSelect["isCDShip"].ToString().ToLower());

                                if (shipmodel.isReciptExist)
                                {
                                    var reciptrow = allTables.dtReciptTest.AsEnumerable().Where(row => row["SOnumber"].ToString().Equals(ShipSelect["SOnumber"].ToString())).FirstOrDefault();
                                    if (reciptrow != null)
                                        shipmodel.isReciptRealExist = true;
                                }
                                if (shipmodel.isDiscountExist)
                                {
                                    var discountrow = allTables.dtDiscountTest.AsEnumerable().Where(row => row["SOnumber"].ToString().Equals(ShipSelect["SOnumber"].ToString())).FirstOrDefault();
                                    if (discountrow != null)
                                        shipmodel.isDiscountRealExist = true;
                                }
                                if (shipmodel.isCDShip)
                                {
                                    var cdrow = allTables.dtCDTest.AsEnumerable().Where(row => row["SOnumber"].ToString().ToLower().Equals(ShipSelect["SOnumber"].ToString().ToLower())).FirstOrDefault();
                                    if (cdrow != null)
                                        shipmodel.isCDShipRealExist = true;
                                }
                                //出貨單小表判斷是否完整
                                if
                                (
                                       ((shipmodel.isReciptExist && shipmodel.isReciptRealExist) && (shipmodel.isDiscountExist && shipmodel.isDiscountRealExist))
                                    || ((shipmodel.isReciptExist && shipmodel.isReciptRealExist) && (!shipmodel.isDiscountExist && !shipmodel.isDiscountRealExist))
                                    || ((!shipmodel.isReciptExist && !shipmodel.isReciptRealExist) && (shipmodel.isDiscountExist && shipmodel.isDiscountRealExist))
                                    || ((!shipmodel.isReciptExist && !shipmodel.isReciptRealExist) && (!shipmodel.isDiscountExist && !shipmodel.isDiscountRealExist))
                                )
                                {
                                    if (shipmodel.isCDShip)
                                    {
                                        if (shipmodel.isCDShipRealExist)
                                            shipmodel.isCompleted = true;
                                    }
                                    else
                                    {
                                        shipmodel.isCompleted = true;
                                    }

                                }
                                allTables.listDetailReport.Add(shipmodel);

                                j++;
                            }
                            //若沒有出貨單配對 則依撿貨單上的資訊填入
                            else
                            {
                                ShipModelCompleted shipmodel = new ShipModelCompleted();
                                shipmodel.strPickupNumber = list["PickupNumber"].ToString();
                                //shipmodel.strSOnumber = list["SOnumber"].ToString(); ////錯誤
                                shipmodel.strSOnumber = listPickupSOTemp[i]["SOnumber"].ToString();
                                shipmodel.isShipExist = false;
                                shipmodel.datePickup = list["Pickupdate"].ToString();
                                shipmodel.dateShip = list["Shipdate"].ToString();
                                shipmodel.strSHnumber = list["Orinumber"].ToString();
                                shipmodel.strCustormerNumber = list["Customnumber"].ToString();
                                shipmodel.strCustormerName = list["Customname"].ToString();
                                shipmodel.strCustormerAddress = list["CustomAddress"].ToString();
                                allTables.listDetailReport.Add(shipmodel);
                            }
                        }
                    }

                    //這邊判斷是否出貨單都有存在 且 每個出貨單都是完整的
                    //2023-12-19改版

                    var shipcompletedrowcount = allTables.listDetailReport.AsEnumerable().Where(m => m.strPickupNumber == pickupmodel.strPickupNumber && m.isCompleted).Count();
                    if (shipcompletedrowcount == pickupmodel.iShipNumber && pickupmodel.iPickupSOCount == pickupmodel.iShipNumber && shipcompletedrowcount != 0)
                        pickupmodel.isCompleted = true;

                    allTables.listTotalReport.Add(pickupmodel);

                  //  var filteredList = listPickupNumber
                  //.Where(x => x.ContainsKey("明細對應是否有完整") && x["明細對應是否有完整"].ToString() == "是")
                  //.ToList();
                }

                //開始分割
            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            return comModel.isError;
        }

        public static bool DoCopyFileToCompleted(AllTables allTables, CommModel comModel)
        {
            comModel.strErrorMessage = string.Empty;
            if (string.IsNullOrEmpty(comModel.strFileToPath))
            {
                comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];
            }

            try
            {
                //if (allTables.listDetailReport.Any(item => item.isCompleted == true))
                if (allTables.listTotalReport.Any(item => item.isCompleted == true))
                        
                {
                    //已完整的放入完整資料夾 20260720
                    foreach (var list in allTables.listDetailReport.Where(item => allTables.listTotalReport.Where(r => r.strPickupNumber == item.strPickupNumber).Select(r => r.isCompleted).FirstOrDefault() == true))
                        //foreach (var list in allTables.listDetailReport.Where(item => item.isCompleted == true))
                    {
                        // 20241210
                        if (allTables.listTotalReport.AsEnumerable().Where(item => item.strPickupNumber.ToString() == list.strPickupNumber).FirstOrDefault() != null)
                        //if (allTables.listTotalReport.AsEnumerable().Where(item => item.strPickupNumber.ToString() == list.strPickupNumber && item.isCompleted == true).FirstOrDefault() != null) 
                        { 
                            //撿貨
                            if (allTables.dtPickupTest.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber).FirstOrDefault() != null)
                            {
                                foreach (DataRow dr in allTables.dtPickupTest.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber))
                                {
                                    strFileToFullPath1 = string.Empty; //第一層
                                    strFileToFullPath2 = string.Empty; //第一層完整路徑
                                    strFileToFullPath3 = string.Empty; //第二層

                                    strFileToFullPath1 = System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"),
                                        dr["Orinumber"].ToString() + "_" + dr["PickupNumber"].ToString());

                                    if (!Directory.Exists(strFileToFullPath1))
                                        Directory.CreateDirectory(strFileToFullPath1);

                                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["PickupNumber"].ToString() + "_撿貨.pdf");



                                    File.Copy(dr["SplitFilePath"].ToString(), strFileToFullPath2, true);


                                    dr["FilePathTo"] = strFileToFullPath2;
                                    //把單表 路徑 FilePathTo 加進去 20240512 巧芳
                                    allTables.dtPickupTest.AsEnumerable().Where(x => x["PickupNumber"].ToString() == dr["PickupNumber"].ToString())
                                        .Select(x => x).ToList()
                                        .ForEach(x => x["FilePathTo"] = strFileToFullPath2);

                                }
                            }
                            //出貨
                            if (allTables.dtShipTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            {
                                foreach (DataRow dr in allTables.dtShipTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                                {
                                    strFileToFullPath1 = string.Empty; //第一層
                                    strFileToFullPath2 = string.Empty; //第一層完整路徑
                                    strFileToFullPath3 = string.Empty; //第二層

                                    var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                    var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                    strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                    if (!Directory.Exists(strFileToFullPath1))
                                        Directory.CreateDirectory(strFileToFullPath1);

                                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_出貨.pdf");
                                    var SplitFilePath = "";

                                    //出貨總表 該欄位為空值
                                    if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                    {
                                        SplitFilePath = dr["SplitFilePath"].ToString();

                                        File.Copy(SplitFilePath, strFileToFullPath2, true);
                                    }
                                    dr["FilePathTo"] = strFileToFullPath2;
                                }
                            }
                            //發票
                            if (allTables.dtReciptTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            {
                                foreach (DataRow dr in allTables.dtReciptTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                                {
                                    strFileToFullPath1 = string.Empty; //第一層
                                    strFileToFullPath2 = string.Empty; //第一層完整路徑
                                    strFileToFullPath3 = string.Empty; //第二層

                                    var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                    var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                    strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                    if (!Directory.Exists(strFileToFullPath1))
                                        Directory.CreateDirectory(strFileToFullPath1);

                                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_發票.pdf");

                                    var SplitFilePath = "";
                                    //發票總表 該欄位為空值
                                    if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                    {
                                        SplitFilePath = dr["SplitFilePath"].ToString();
                                        File.Copy(SplitFilePath, strFileToFullPath2, true);
                                    }

                                    dr["FilePathTo"] = strFileToFullPath2;
                                }
                            }
                            //折讓
                            if (allTables.dtDiscountTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            {
                                foreach (DataRow dr in allTables.dtDiscountTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                                {
                                    strFileToFullPath1 = string.Empty; //第一層
                                    strFileToFullPath2 = string.Empty; //第一層完整路徑
                                    strFileToFullPath3 = string.Empty; //第二層

                                    var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                    var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                    strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                    if (!Directory.Exists(strFileToFullPath1))
                                        Directory.CreateDirectory(strFileToFullPath1);

                                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_折讓.pdf");
                                    var SplitFilePath = "";
                                    //折讓總表 該欄位為空值
                                    if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                    {
                                        SplitFilePath = dr["SplitFilePath"].ToString();
                                        File.Copy(SplitFilePath, strFileToFullPath2, true);
                                    }

                                    dr["FilePathTo"] = strFileToFullPath2;
                                }
                            }
                            //管藥
                            if (allTables.dtCDTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                            {
                                foreach (DataRow dr in allTables.dtCDTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                                {
                                    strFileToFullPath1 = string.Empty; //第一層
                                    strFileToFullPath2 = string.Empty; //第一層完整路徑
                                    strFileToFullPath3 = string.Empty; //第二層

                                    var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                    var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                    strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                    if (!Directory.Exists(strFileToFullPath1))
                                        Directory.CreateDirectory(strFileToFullPath1);

                                    strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_管藥.pdf");

                                    var SplitFilePath = "";
                                    //折讓總表 該欄位為空值
                                    if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                    {
                                        SplitFilePath = dr["SplitFilePath"].ToString();
                                        File.Copy(SplitFilePath, strFileToFullPath2, true);
                                    }



                                    dr["FilePathTo"] = strFileToFullPath2;
                                }
                            }
                        }
                    }
                    // 整理重複檔案 2024/09/09
                    string[] current_folders = System.IO.Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")), "*", System.IO.SearchOption.TopDirectoryOnly);
                    string[] folders = System.IO.Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "完整", comModel.time.ToString("yyyyMMdd")), "*", System.IO.SearchOption.TopDirectoryOnly);
                    string[] targets = new string[] { };
                    string[] delete = new string[] { };
                    // 取得所有時間內資料夾
                    foreach (String item in folders)
                    {
                        if (!item.Contains(@"\" + comModel.time.ToString("HHmm")))
                        {
                            // Console.WriteLine(item);
                            targets = targets.Concat(System.IO.Directory.GetDirectories(item, "*", System.IO.SearchOption.TopDirectoryOnly)).ToArray();
                        }
                    }
                    if (targets.Length > 0)
                    {
                        foreach (string item in current_folders)
                        {
                            foreach (string target in targets)
                            {
                                if (item.Substring(item.Length - 15) == target.Substring(target.Length - 15))
                                {
                                    delete = delete.Concat(new string[] { item }).ToArray();
                                }
                            }
                        }
                        foreach (string item in delete)
                        {
                            var dir = new DirectoryInfo(item);
                            dir.Delete(true);
                        }
                    }
                    // End 2024/09/09
                }
            }
            catch (Exception ex)
            {
                comModel.strErrorMessage = $"{ex.Message}, {ex.StackTrace}";
                return true;
            }
            return false;
        }

        public static bool DoCopyFileToNotCompleted(AllTables allTables, CommModel comModel)
        {
            comModel.strErrorMessage = string.Empty;
            comModel.strFileToPath = comModel.ini_Data["Settings"]["FileToPath"];

            try
            {
                //if (allTables.listDetailReport.Where(item => item.isCompleted == false).FirstOrDefault() != null)
                if (allTables.listTotalReport.Where(item => item.isCompleted == false).FirstOrDefault() != null)
                {
                    //不完整的放入不完整資料夾 20260720
                    foreach (var list in allTables.listDetailReport.Where(item => allTables.listTotalReport.Where(r => r.strPickupNumber == item.strPickupNumber).Select(r => r.isCompleted).FirstOrDefault() == false))
                    {

                        //撿貨
                        if (allTables.dtPickupTest.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber).FirstOrDefault() != null)
                        {
                            foreach (DataRow dr in allTables.dtPickupTest.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber))
                            {
                                strFileToFullPath1 = string.Empty; //第一層
                                strFileToFullPath2 = string.Empty; //第一層完整路徑
                                strFileToFullPath3 = string.Empty; //第二層

                                strFileToFullPath1 = System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm"),
                                    dr["Orinumber"].ToString() + "_" + dr["PickupNumber"].ToString());

                                if (!Directory.Exists(strFileToFullPath1))
                                    Directory.CreateDirectory(strFileToFullPath1);

                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["PickupNumber"].ToString() + "_撿貨.pdf");

                                File.Copy(dr["SplitFilePath"].ToString(), strFileToFullPath2, true);

                                dr["FilePathTo"] = strFileToFullPath2;

                                //把單表 路徑 FilePathTo 加進去 20240512 巧芳
                                allTables.dtPickupTest.AsEnumerable().Where(x => x["PickupNumber"].ToString() == dr["PickupNumber"].ToString())
                                    .Select(x => x).ToList()
                                    .ForEach(x => x["FilePathTo"] = strFileToFullPath2);


                                //建立一個放出貨、發票、折讓的資料夾
                                var SOnumber = allTables.dtPickupSOAll.AsEnumerable().Where(r => r["PickupNumber"].ToString() == list.strPickupNumber).Select(x => x["SOnumber"].ToString()).FirstOrDefault();

                                strFileToFullPath3 = System.IO.Path.Combine(strFileToFullPath1, dr["PickupNumber"].ToString() + "_" + SOnumber);
                                if (!Directory.Exists(strFileToFullPath1))
                                    Directory.CreateDirectory(strFileToFullPath1);

                            }
                        }

                        //出貨
                        if (allTables.dtShipTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                        {
                            foreach (DataRow dr in allTables.dtShipTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                            {
                                strFileToFullPath1 = string.Empty; //第一層
                                strFileToFullPath2 = string.Empty; //第一層完整路徑
                                strFileToFullPath3 = string.Empty; //第二層

                                var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                if (!Directory.Exists(strFileToFullPath1))
                                    Directory.CreateDirectory(strFileToFullPath1);

                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_出貨.pdf");
                                var SplitFilePath = "";
                                //出貨總表 該欄位為空值
                                if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                {
                                    SplitFilePath = dr["SplitFilePath"].ToString();
                                    File.Copy(SplitFilePath, strFileToFullPath2, true);
                                }


                                dr["FilePathTo"] = strFileToFullPath2;
                            }
                        }
                        //發票
                        if (allTables.dtReciptTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                        {
                            foreach (DataRow dr in allTables.dtReciptTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                            {
                                strFileToFullPath1 = string.Empty; //第一層
                                strFileToFullPath2 = string.Empty; //第一層完整路徑
                                strFileToFullPath3 = string.Empty; //第二層

                                var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                if (!Directory.Exists(strFileToFullPath1))
                                    Directory.CreateDirectory(strFileToFullPath1);

                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_發票.pdf");
                                var SplitFilePath = "";
                                //發票總表 該欄位為空值
                                if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                {
                                    SplitFilePath = dr["SplitFilePath"].ToString();
                                    File.Copy(SplitFilePath, strFileToFullPath2, true);
                                }
                                dr["FilePathTo"] = strFileToFullPath2;
                            }
                        }
                        //折讓
                        if (allTables.dtDiscountTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                        {
                            foreach (DataRow dr in allTables.dtDiscountTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                            {
                                strFileToFullPath1 = string.Empty; //第一層
                                strFileToFullPath2 = string.Empty; //第一層完整路徑
                                strFileToFullPath3 = string.Empty; //第二層

                                var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                if (!Directory.Exists(strFileToFullPath1))
                                    Directory.CreateDirectory(strFileToFullPath1);

                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_折讓.pdf");
                                var SplitFilePath = "";
                                //折讓總表 該欄位為空值
                                if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                {
                                    SplitFilePath = dr["SplitFilePath"].ToString();
                                    File.Copy(SplitFilePath, strFileToFullPath2, true);
                                }

                                dr["FilePathTo"] = strFileToFullPath2;
                            }
                        }
                        //管藥
                        if (allTables.dtCDTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber).FirstOrDefault() != null)
                        {
                            foreach (DataRow dr in allTables.dtCDTest.AsEnumerable().Where(r => r["SOnumber"].ToString() == list.strSOnumber))
                            {
                                strFileToFullPath1 = string.Empty; //第一層
                                strFileToFullPath2 = string.Empty; //第一層完整路徑
                                strFileToFullPath3 = string.Empty; //第二層

                                var listfolderspath = Directory.GetDirectories(System.IO.Path.Combine(comModel.strFileToPath, "不完整", comModel.time.ToString("yyyyMMdd"), comModel.time.ToString("HHmm")));
                                var folderpath = listfolderspath.Where(line => line.Split('\\').Last().Split('_').Last() == list.strPickupNumber).FirstOrDefault();
                                strFileToFullPath1 = System.IO.Path.Combine(folderpath, list.strPickupNumber + "_" + list.strSOnumber);

                                if (!Directory.Exists(strFileToFullPath1))
                                    Directory.CreateDirectory(strFileToFullPath1);

                                strFileToFullPath2 = System.IO.Path.Combine(strFileToFullPath1, dr["SOnumber"].ToString() + "_管藥.pdf");
                                var SplitFilePath = "";
                                //折讓總表 該欄位為空值
                                if (!string.IsNullOrEmpty(dr["SplitFilePath"].ToString()))
                                {
                                    SplitFilePath = dr["SplitFilePath"].ToString();
                                    File.Copy(SplitFilePath, strFileToFullPath2, true);
                                }

                                dr["FilePathTo"] = strFileToFullPath2;
                            }
                        }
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
    }
}
