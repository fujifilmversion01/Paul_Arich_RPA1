using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class ShipModelCompleted
    {
        public string strPickupNumber { get; set; } = "N/A";
        public string strSOnumber { get; set; } = "N/A";
        public bool isShipExist { get; set; } = false;
        public bool isCDShip { get; set; } = false;
        public bool isCDShipRealExist { get; set; } = false;
        public bool isReciptExist { get; set; } = false;
        public bool isReciptRealExist { get; set; } = false;
        public bool isDiscountExist { get; set; } = false;
        public bool isDiscountRealExist { get; set; } = false;
        public bool isCompleted { get; set; } = false;
        public string datePickup { get; set; } = string.Empty;
        public string dateShip { get; set; } = string.Empty;
        public string strSHnumber { get; set; } = string.Empty;
        public string strCustormerNumber { get; set; } = string.Empty;
        public string strCustormerName { get; set; } = string.Empty;
        public string strCustormerAddress { get; set; } = string.Empty;
    }
}
