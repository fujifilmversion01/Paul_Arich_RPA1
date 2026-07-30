using ArichHelper.Comm;
using IniParser.Model;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class CommModel
    {
        /// <summary>
        /// 撿貨使用、出貨
        /// </summary>
        public DateTime time = DateTime.Now;
        public bool isError = false;
        public string strFolderPath = string.Empty;
        public string strFileFromPool = string.Empty; //撿貨 大水巢路徑
        public string LocalFolderPath { get; set; }
        public string strFileToPath { get; set; }
        public string strShareFolderPath { get; set; }
        public DataTable dtUnrecognize { get; set; }
        public IniData ini_Data { get; set; }
        public DirectoryInfo d { get; set; }
        public FileInfo[] files { get; set; }

        //夾帶檔案 and pp 
        public string isLast { get; set; }
        public string CCFolderPath { get; set; }
        public string COASettings { get; set; }
        public string COArootPath { get; set; }
        public string FileToPP { get; set; }
        public string EmailSettings { get; set; }
        public string FileToEmail { get; set; }

        /// <summary>
        /// 撿貨使用 GetPickupNProduct.cs Program.cs
        /// </summary>
        public string PickFromPath=string.Empty;


        /// <summary>
        /// 出貨使用 PDFParserShip.cs Program.cs
        /// </summary>
        public string ShipFromPath= string.Empty;
        public string strSOSettingsPath = string.Empty;

        /// <summary>
        /// 發票使用 PDFParserRecipt.cs Program.cs
        /// </summary>
        public string ReciptFromPath =string.Empty;

        /// <summary>
        /// 折讓使用 
        /// </summary>
        public string DiscountFromPath = string.Empty;

        /// <summary>
        /// 管藥使用
        /// </summary>
        public string CDFromPath = string.Empty;

        /// <summary>
        /// 總表使用
        /// </summary>
        public string TotalReportPath=string.Empty;

        /// <summary>
        /// 明細表 使用
        /// </summary>
        public string DetailReportPath=string.Empty;

        /// <summary>
        /// 完整 使用
        /// </summary>
        public string CompletedPath = string.Empty;

        /// <summary>
        /// 不完整 使用
        /// </summary>
        public string inCompletedPath = string.Empty;

        /// <summary>
        /// 寫在 WriteBackToDataTable.cs
        /// </summary>
        public string PickupTablePath = string.Empty;   //撿貨table
        public string PickupSoPath = string.Empty;      //撿貨SOtable
        public string PickupProductPath = string.Empty; //撿貨商品table
        public string ShipTablePath = string.Empty;     //出貨table
        public string ReciptTablePath = string.Empty;   //發票table
        public string DiscountTablePath = string.Empty; //折讓table
        public string CDTablePath = string.Empty;       //管藥table
        public string strErrorMessage = string.Empty;
        public string strLogMessagePath = string.Empty;

        /// <summary>
        /// 設置參數初始化
        /// </summary>
        //public void Inital()
        //{
        //    strFolderPath = @"D:\公司程式開發\7.久裕\FY22-045_營三處_久裕企業_Uipath專案開發_物流出貨流程_周正修\SourceCode\久裕新資料\指定本機端資料夾";
        //    strFileToPath = @"D:\公司程式開發\7.久裕\FY22-045_營三處_久裕企業_Uipath專案開發_物流出貨流程_周正修\SourceCode\久裕新資料\檔案輸出";
        //    strShareFolderPath = @"D:\公司程式開發\7.久裕\FY22-045_營三處_久裕企業_Uipath專案開發_物流出貨流程_周正修\SourceCode\久裕新資料\指定資料夾";
        //    dtUnrecognize = CommUtility.CreateUnRecognizeTable();
        //    ini_Data = new IniData();
        //    ini_Data["Settings"]["LocalFolderPath"] = @"D:\公司程式開發\7.久裕\FY22-045_營三處_久裕企業_Uipath專案開發_物流出貨流程_周正修\SourceCode\久裕新資料\指定本機端資料夾";
        //    ini_Data["Settings"]["FileToPath"] = @"D:\公司程式開發\7.久裕\FY22-045_營三處_久裕企業_Uipath專案開發_物流出貨流程_周正修\SourceCode\久裕新資料\檔案輸出";
        //    //建立未處理、已處理資料夾, 建立檢、出、發、折、管藥五個資料夾

        //    if (!Directory.Exists(Path.Combine(strFolderPath, "已處理", "撿貨", time.ToString("yyyyMMdd"), time.ToString("HHmm"))))
        //        Directory.CreateDirectory(Path.Combine(strFolderPath, "已處理", "撿貨", time.ToString("yyyyMMdd"), time.ToString("HHmm")));
        //    if (!Directory.Exists(Path.Combine(strFolderPath, "已處理", "出貨", time.ToString("yyyyMMdd"), time.ToString("HHmm"))))
        //        Directory.CreateDirectory(Path.Combine(strFolderPath, "已處理", "出貨", time.ToString("yyyyMMdd"), time.ToString("HHmm")));
        //    if (!Directory.Exists(Path.Combine(strFolderPath, "已處理", " 發票", time.ToString("yyyyMMdd"), time.ToString("HHmm"))))
        //        Directory.CreateDirectory(Path.Combine(strFolderPath, "已處理", "發票", time.ToString("yyyyMMdd"), time.ToString("HHmm")));
        //    if (!Directory.Exists(Path.Combine(strFolderPath, "已處理", "折讓", time.ToString("yyyyMMdd"), time.ToString("HHmm"))))
        //        Directory.CreateDirectory(Path.Combine(strFolderPath, "已處理", "折讓", time.ToString("yyyyMMdd"), time.ToString("HHmm")));
        //    if (!Directory.Exists(Path.Combine(strFolderPath, "已處理", "管藥", time.ToString("yyyyMMdd"), time.ToString("HHmm"))))
        //        Directory.CreateDirectory(Path.Combine(strFolderPath, "已處理", "管藥", time.ToString("yyyyMMdd"), time.ToString("HHmm")));

        //     ShipFromPath = System.IO.Path.Combine(strFolderPath, "已處理", "出貨", time.ToString("yyyyMMdd"), time.ToString("HHmm"));
        //     strSOSettingsPath = @"D:\公司程式開發\7.久裕\FY22-045_營三處_久裕企業_Uipath專案開發_物流出貨流程_周正修\SourceCode\久裕新資料\指定本機端資料夾\設定\出貨單號類型設定檔.xlsx";

        //     DiscountFromPath = System.IO.Path.Combine(strFolderPath, "已處理", "折讓", time.ToString("yyyyMMdd"), time.ToString("HHmm"));


        //}



    }
}
