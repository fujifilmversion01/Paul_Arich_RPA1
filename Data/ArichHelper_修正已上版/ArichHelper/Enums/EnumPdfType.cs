using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Enums
{
    public enum EnumPdfType
    {
        [Description("撿貨")]
        Pickup = 1,
        [Description("出貨")]
        Ship = 2,
        [Description("發票")]
        Recipt = 3,
        [Description("折讓")]
        Discount = 4,
        [Description("管藥")]
        CD = 5,
        [Description("撿貨商品")]
        Products = 6,
        [Description("明細表")]
        DetailReport = 7,
        [Description("撿貨SO對照")]
        PickupSO = 8,
        [Description("總表")]
        TotalReport = 9,
    }
}
