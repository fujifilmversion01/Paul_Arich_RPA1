using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.ExcelMethods
{
    public class ProductComparer : IEqualityComparer<Dictionary<string, object>>
    {
        public bool Equals(Dictionary<string, object> x, Dictionary<string, object> y)
        {
            if (x.Keys.Contains("SOnumber") && x.Keys.Contains("PickupNumber"))
            {
                if (x["SOnumber"].ToString().Equals(y["SOnumber"].ToString()) 
                    && x["PickupNumber"].ToString().Equals(y["PickupNumber"].ToString())
                    && x["isCompleted"].ToString().ToLower().Equals(y["isCompleted"].ToString().ToLower()))
                    return true;
            }
            else if (x.Keys.Contains("SOnumber") && x.Keys.Contains("ReciptNumber"))
            {
                if (x["SOnumber"].ToString().Equals(y["SOnumber"].ToString()) 
                    && x["ReciptNumber"].ToString().Equals(y["ReciptNumber"].ToString())
                    && x["isCompleted"].ToString().ToLower().Equals(y["isCompleted"].ToString().ToLower()))
                    return true;
            }
            else if (x.Keys.Contains("PickupNumber")
                && x.Keys.Contains("Productnnumber")
                && x.Keys.Contains("Batchnumber")
                && x.Keys.Count == 3)
            {
                if (x["PickupNumber"].ToString().Equals(y["PickupNumber"].ToString()) && x["Productnnumber"].ToString().Equals(y["Productnnumber"].ToString())
                    && x["Batchnumber"].ToString().Equals(y["Batchnumber"].ToString()))
                    return true;
            }
            else if (x.Keys.Contains("SOnumber"))
            {
                if (x["SOnumber"].ToString().Equals(y["SOnumber"].ToString()) && x["isCompleted"].ToString().ToLower().Equals(y["isCompleted"].ToString().ToLower()))
                    return true;
            }
            return false;
        }

        // If Equals() returns true for a pair of objects
        // then GetHashCode() must return the same value for these objects.

        public int GetHashCode(Dictionary<string, object> product)
        {
            //Check whether the object is null
            if (Object.ReferenceEquals(product, null)) return 0;

            //Get hash code for the Name field if it is not null.
            string name = string.Empty;
            if (product.Keys.Contains("SOnumber") && product.Keys.Contains("PickupNumber"))
                name = product["SOnumber"].ToString() + product["PickupNumber"].ToString() + product["isCompleted"].ToString().ToLower();
            else if (product.Keys.Contains("SOnumber") && product.Keys.Contains("ReciptNumber"))
                name = product["SOnumber"].ToString() + product["ReciptNumber"].ToString() + product["isCompleted"].ToString().ToLower();
            else if (product.Keys.Contains("PickupNumber") && product.Keys.Contains("Productnnumber") && product.Keys.Contains("Batchnumber"))
                name = product["PickupNumber"].ToString() + product["Productnnumber"].ToString() + product["Batchnumber"].ToString();
            else if (product.Keys.Contains("SOnumber"))
                name = product["SOnumber"].ToString() + product["isCompleted"].ToString().ToLower();

            //Calculate the hash code for the product.
            return name.GetHashCode();
        }
    }
}
