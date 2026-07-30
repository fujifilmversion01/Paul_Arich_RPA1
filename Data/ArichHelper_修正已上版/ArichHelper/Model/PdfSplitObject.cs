using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class PdfSplitObject
    {
        //開始頁數
        public int iPageOfStart { get; set; }
        //結束頁數
        public int iPageOfEnd { get; set; }
        //列印日期
        public string strPrintDate { get; set; }
        //發票號碼so開頭的
        public string strOrderNumber { get; set; }
        //發票號碼
        public string strReciptNumber { get; set; }
        //客戶號馬
        public string strCustomerNumber { get; set; }
        //pdf樣式
        public int iPdfType { get; set; }
        //檔案名稱
        public string strFileName { get; set; }
        //檔案位置
        public string strFilePath { get; set; }
        //發票樣式
        public int iReceiptType { get; set; }
    }
}
