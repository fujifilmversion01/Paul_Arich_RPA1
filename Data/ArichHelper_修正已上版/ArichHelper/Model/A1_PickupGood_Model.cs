using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class A1_PickupGood_Model
    {
        public A1_PickupGood_Model() { }

        //撿貨單號
        public string strPickupNumber { get; set; }
        //客戶代碼、名稱、地址
        public string strCustomCode { get; set; }
        public string strCustomname { get; set; }
        public string strCustomAddress { get; set; }
        //撿貨日、出貨日
        public string strPickupdate { get; set; }
        public string strShipdate { get; set; }
        //倉庫代碼
        public string strOriNumber { get; set; }

        public void Init()
        {
            strPickupNumber = "N/A";
            strCustomCode = "N/A";
            strCustomname = "N/A";
            strCustomAddress = "N/A"; 
        }
    }
}
