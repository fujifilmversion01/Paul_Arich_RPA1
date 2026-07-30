using ArichHelper.Comm;
using ArichHelper.Model;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Runtime.Remoting.Contexts;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.ExcelMethods
{
    public class AllTables
    {
        public AllTables() { }

        #region 表格(撿貨表)
        public DataTable dtPickup { get; set; }

        public DataTable dtPickupTest { get; set; }
        public DataTable dtPickupAll { get; set; }
        public DataTable dtPickupProductsTest { get; set; }
        public DataTable dtPickupProductsAll { get; set; }

        public DataTable dtPickupSO { get; set; }
        public DataTable dtTempPickupSO { get; set; }
        public DataTable dtPickupSOTest { get; set; }
        public DataTable dtPickupSOAll { get; set; }

        public DataTable tempdtPickupAll { get; set; }

        public DataTable tempdtPickupSOAll { get; set; }

        public DataTable tempdtPickupProductAll { get; set; }

        #endregion


        #region  當日全部明細表 當日全部總表
        public DataTable dtTempDetailReport { get; set; }
        public DataTable dtDetailReportAll { get; set; }
        public DataTable dtTempTotalReport { get; set; }
        public DataTable dtTotalReportAll { get; set; }
        #endregion

        #region Commuity method parpmeter
        public DataTable dtShipTest { get; set; }
        public DataTable dtShip { get; set; }
        public DataTable dtShipAll { get; set; }
        public DataTable dtTempShipAll { get; set; }

        public DataTable dtReciptTest { get; set; }
        public DataTable dtRecipt { get; set; }
        public DataTable dtReciptAll { get; set; }
        public DataTable dtTempReciptAll { get; set; }


        public DataTable dtDiscount { get; set; }
        public DataTable dtDiscountTest { get; set; }
        public DataTable dtDiscountAll { get; set; }
        public DataTable dtTempDiscountAll { get; set; }

        public DataTable dtCDTest { get; set; }
        public DataTable dtCD { get; set; }
        public DataTable dtCDAll { get; set; }
        public DataTable dtTempCDAll { get; set; }

        public DataTable dtTotalReport { get; set; }
        public DataTable dtDetailReport { get; set; }
        public List<PickupModelCompleted> listTotalReport { get; set; }
        public List<ShipModelCompleted> listDetailReport { get; set; }


        #endregion

        //出貨 折讓 發票
        public DataTable dtUnrecognize { get; set; }

        #region 出貨 PDFParserShip.cs
        public List<string> listShip { get; set; }
        public List<string> strarraySOSettings { get; set; }
        public Dictionary<string, List<string>> dictShipFiles { get; set; }
        #endregion

        #region 折讓 PDFparserDiscount.cs
        public List<string> listDiscount { get; set; }
        public Dictionary<string, List<string>> dictDiscountFiles { get; set; }
        #endregion

        #region 管藥
        public List<string> listCD {get;set; }
        public Dictionary<string, List<string>> dictCDFiles { get; set; }

        #endregion

        #region 撿貨表格初始化 GetPickupNProducts.cs 使用
        public void InitalDt_Pic()
        {
            #region 表格(撿貨表)
            dtPickup = CommUtility.CreatePickupTable(); //本次輸入者
            dtPickupTest = CommUtility.CreatePickupTable(); //本次輸出者
            dtPickupAll = CommUtility.CreatePickupTable(); //全部
            #endregion

            #region 表格(商品表)
            dtPickupProductsTest = CommUtility.CreatePickupProductsTable(); //本次輸入者
            dtPickupProductsAll = CommUtility.CreatePickupProductsTable(); //全部
            #endregion

            #region 表格(撿貨出貨對照表)
            dtPickupSO = CommUtility.CreatePickupSONumberTable(); //本次輸入者
            dtPickupSOTest = CommUtility.CreatePickupSONumberTable(); //與本次有關的全部  
            dtPickupSOAll = CommUtility.CreatePickupSONumberTable(); //全部
            #endregion
        }
        #endregion

        #region 出貨表格初始化
        public void InitalDt_Ship()
        {
            if (dtUnrecognize == null)
            {
                dtUnrecognize = CommUtility.CreateUnRecognizeTable();
            }

            dtShipTest = CommUtility.CreateShipTable();
            dtShipAll = CommUtility.CreateShipTable();
            dtShip = CommUtility.CreateShipTable();
            dtTempShipAll = CommUtility.CreateShipTable();
            listShip = new List<string>();
            dictShipFiles = new Dictionary<string, List<string>>();
        }

        #endregion

        #region 發票表格初始化
        public void InitalDt_Invoice()
        {
            if (dtUnrecognize == null)
            {
                dtUnrecognize = CommUtility.CreateUnRecognizeTable();
            }

            dtRecipt = CommUtility.CreateReciptTable();
            dtReciptTest = CommUtility.CreateReciptTable();
            dtReciptAll = CommUtility.CreateReciptTable();
            dtTempReciptAll = CommUtility.CreateReciptTable();
        }

        #endregion

        #region 折讓表格初始化
        public void InitalDt_Distcount()
        {
            if (dtUnrecognize == null)
            {
                dtUnrecognize = CommUtility.CreateUnRecognizeTable();
            }
            dtDiscount = CommUtility.CreateDiscountTable();
            dtDiscountTest = CommUtility.CreateDiscountTable();
            dtDiscountAll = CommUtility.CreateDiscountTable();
            dtTempDiscountAll = CommUtility.CreateDiscountTable();
            listDiscount = new List<string>();
            dictDiscountFiles = new Dictionary<string, List<string>>();
        }
        #endregion

        #region 管藥表格初始化
        public void InitalDt_CD()
        {
            if (dtUnrecognize == null)
            {
                dtUnrecognize = CommUtility.CreateUnRecognizeTable();
            }
            dtCD = CommUtility.CreateCDTable();
            dtCDTest = CommUtility.CreateCDTable();
            dtCDAll = CommUtility.CreateCDTable();
            dtTempCDAll = CommUtility.CreateCDTable();
            listCD = new List<string>();
            dictCDFiles = new Dictionary<string, List<string>>();
        }
        #endregion


        #region 當日全部明細表 當日全部總表
        public void InitalDt_Total()
        {
            //當日全部明細表
            dtTempDetailReport = CommUtility.CreateTotalDetailTable();
            dtDetailReportAll = CommUtility.CreateTotalDetailTable();
            dtDetailReport = CommUtility.CreateTotalDetailTable();
            //當日全部總表
            dtTempTotalReport = CommUtility.CreateTotalResultTable();
            dtTotalReportAll = CommUtility.CreateTotalResultTable();
            dtTotalReport = CommUtility.CreateTotalResultTable();

            listTotalReport = new List<PickupModelCompleted>();
            listDetailReport = new List<ShipModelCompleted>();
        
        }
        #endregion
    }
}
