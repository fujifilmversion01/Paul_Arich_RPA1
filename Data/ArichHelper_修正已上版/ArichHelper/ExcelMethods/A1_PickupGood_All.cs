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
    public class A1_PickupGood_All
    {
        public  A1_PickupGood_All(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {
            PickupAll_Method(commModel, allTables, excelmethod);
        }
        public void PickupAll_Method(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {

            ProductComparer comp = new ProductComparer();
            //撿貨
            allTables.tempdtPickupAll = CommUtility.CreatePickupTable();
            commModel.isError = excelmethod.GetTotalTable(commModel.PickupTablePath, commModel.time, out DataTable tempdtPickupAll, out string strErrorMessage, EnumPdfType.Pickup);
            allTables.tempdtPickupAll = tempdtPickupAll;
            commModel.strErrorMessage = strErrorMessage;

            if (allTables.tempdtPickupAll.Rows.Count > 0)
            {
                if (allTables.tempdtPickupAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                {
                    System.Data.DataTable dtPickupWithTrue = (from dr in allTables.tempdtPickupAll.AsEnumerable()
                                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                                              select dr).CopyToDataTable();

                    allTables.dtPickupAll = allTables.dtPickupTest.ToListDictionary().Union(dtPickupWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtPickupAll = allTables.dtPickupTest.Copy();
                }

            }
            else
            {
                allTables.dtPickupAll = allTables.dtPickupTest.Copy();
            }

            foreach (DataRow dr in allTables.dtPickupAll.Rows)
            {
                dr["Source"] = "old";
            }


            //撿貨商品
            allTables.tempdtPickupProductAll = CommUtility.CreatePickupProductsTable();
            commModel.isError = excelmethod.GetTotalTable(commModel.PickupProductPath, commModel.time, out DataTable tempdtPickupProductAll, out strErrorMessage, EnumPdfType.Products);
            allTables.tempdtPickupProductAll = tempdtPickupProductAll;
            commModel.strErrorMessage = strErrorMessage;
            if (allTables.tempdtPickupProductAll.Rows.Count > 0)
            {
                allTables.dtPickupProductsAll = allTables.dtPickupProductsTest.ToListDictionary().Union(allTables.tempdtPickupProductAll.ToListDictionary()).Distinct(comp).ToList().ToDataTable();
            }
            else
            {
                allTables.dtPickupProductsAll = allTables.dtPickupProductsTest.Copy();
            }

            //撿貨SO對照
            allTables.tempdtPickupSOAll = CommUtility.CreatePickupSONumberTable();
            commModel.isError = excelmethod.GetTotalTable(commModel.PickupSoPath, commModel.time, out DataTable tempdtPickupSOAll, out strErrorMessage, EnumPdfType.PickupSO);
            allTables.tempdtPickupSOAll = tempdtPickupSOAll;
            commModel.strErrorMessage = strErrorMessage;


            if (allTables.tempdtPickupSOAll.Rows.Count > 0)
            {
                if (allTables.tempdtPickupSOAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                {
                    System.Data.DataTable dtPickupSOWithTrue = (from dr in allTables.tempdtPickupSOAll.AsEnumerable()
                                                                where dr["isCompleted"].ToString().ToLower() == "true"
                                                                select dr).CopyToDataTable();

                    allTables.dtPickupSOAll = allTables.dtPickupSOTest.ToListDictionary().Union(dtPickupSOWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtPickupSOAll = allTables.dtPickupSOTest.Copy();
                }

            }
            else
            {
                allTables.dtPickupSOAll = allTables.dtPickupSOTest.Copy();
            }
        }
    }
}
