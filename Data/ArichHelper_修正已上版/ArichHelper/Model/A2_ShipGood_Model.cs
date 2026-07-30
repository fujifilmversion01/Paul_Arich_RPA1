using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class A2_ShipGood_Model
    {
        public A2_ShipGood_Model() { }

        public int iTotalPage; //總頁數

        public int iStartPage; //開始頁

        public int iEndPage;   //結束頁

        public string strCustomerNo; //客戶編號

        public string strSO;  //訂單編號

        public int iPageindex; //頁數編號

        public string strPrintDate;  //列印日期

        public string strOriName;  //原廠名稱

        public bool isCheckedCustomerNumber;  //是否已找到客戶編號

        public bool isCheckedPrintDate;   //是否已找到執行日期

        public bool isCheckedOrderNumber;   //是否已找到SO

        public bool IsHeaderBlock;  //是否尋找上半部

        public bool IsOtherBlock;    //是否尋找其他部位

        public bool IsReceiptExist;  //是否存在發票

        public bool IsDiscountExist; //是否存在折讓

        public bool IsCDShip;  //是否為管藥出貨單

        public bool isCheckRD;   //是否找到RD
        public string strSOold;
        //20230301 需求變更新增撿貨單號
        public bool isCheckPickupNumber;
        public string strPickupNumber;

        public void Init()
        {
            strCustomerNo = "N/A";
            strSO = "N/A";
            strPrintDate = "N/A";
            strOriName = "N/A";
            strPickupNumber = "N/A";
            IsHeaderBlock = false;
            IsOtherBlock = false;
            isCheckedCustomerNumber = false;
            isCheckedPrintDate = false;
            isCheckedOrderNumber = false;
            isCheckRD = false;
            IsReceiptExist = false;
            IsDiscountExist = false;
            IsCDShip = false;
            isCheckPickupNumber = false;
        }
    }
}
