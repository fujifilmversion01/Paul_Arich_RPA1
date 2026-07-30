using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Model
{
    public class PickupModelCompleted
    {
        public string strPickupNumber { get; set; } = "N/A";
        public int iPickupSOCount { get; set; } = 0;
        public int iShipNumber { get; set; } = 0;
        public bool isCompleted { get; set; } = false;
    }
}
