using ArichHelper.Comm;
using ArichHelper.Enums;
using ArichHelper.Model;
using FUJIFilm.SSD.CSharpLibrary.Common.Extensions;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.ExcelMethods
{
    public class A4_Discount_All
    {
        public A4_Discount_All(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {
            DiscountAll(commModel, allTables, excelmethod);
        }
        public void DiscountAll(CommModel comModel, AllTables allTables, ExcelMethods excelmethod)
        {
            allTables.dtTempDiscountAll = CommUtility.CreateDiscountTable();
            comModel.isError = excelmethod.GetTotalTable(comModel.DiscountTablePath, comModel.time, out System.Data.DataTable dtTempDiscountAll, out string strErrorMessage, EnumPdfType.Discount);
            allTables.dtTempDiscountAll = dtTempDiscountAll;
            comModel.strErrorMessage = strErrorMessage;
            if (allTables.dtTempDiscountAll.Rows.Count > 0)
            {
                if (allTables.dtTempDiscountAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                {
                    System.Data.DataTable dtDiscountWithTrue = (from dr in allTables.dtTempDiscountAll.AsEnumerable()
                                                                where dr["isCompleted"].ToString().ToLower() == "true"
                                                                select dr).CopyToDataTable();

                    allTables.dtDiscountAll = allTables.dtDiscountTest.ToListDictionary().Union(dtDiscountWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtDiscountAll = allTables.dtDiscountTest.Copy();
                }
            }
            else
            {
                allTables.dtDiscountAll = allTables.dtDiscountTest.Copy();
            }
            foreach (DataRow dr in allTables.dtDiscountAll.Rows)
            {
                dr["Source"] = "old";
            }
        }



    }
}
