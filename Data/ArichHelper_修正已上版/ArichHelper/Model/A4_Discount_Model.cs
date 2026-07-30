using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class A4_Discount_Model
    {
        public A4_Discount_Model() { }
        //總頁數
        public int iTotalPage;
        //開始頁
        public int iStartPage;
        //結束頁
        public int iEndPage;
        //客戶編號
        public string strCustomerNo;
        //訂單編號
        public string strSO;
        public string strSOold;
        //頁數編號
        public int iPageindex;
        //列印日期
        public string strPrintDate;
        //發票號碼
        public string strReciptNumber;
        //發票樣式種類
        public int iReciptType;
        //是否尋找上半部
        public bool IsHeaderBlock;
        //是否尋找其他部位
        public bool IsOtherBlock;
        //是否尋找底部
        public bool IsEndBlock;
        //是否已找到客戶編號
        public bool isCheckedCustomerNumber;
        //是否已找到執行日期
        public bool isCheckedPrintDate;
        //是否已找到SO
        public bool isCheckedOrderNumber;
        //是否找到發票號碼
        public bool isCheckedReciptNumber;

        public void Init()
        {
            strCustomerNo = "N/A";
            strSO = "N/A";
            strPrintDate = "N/A";
            strReciptNumber = "N/A";
            isCheckedCustomerNumber = false;
            isCheckedPrintDate = false;
            isCheckedOrderNumber = false;
            isCheckedReciptNumber = false;
            IsHeaderBlock = false;
            IsOtherBlock = false;
        }
    }
}
