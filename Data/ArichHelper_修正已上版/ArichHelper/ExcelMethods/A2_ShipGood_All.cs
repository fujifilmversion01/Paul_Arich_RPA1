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
    public class A2_ShipGood_All
    {
        public A2_ShipGood_All(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {
            ShipAll(commModel, allTables, excelmethod);
        }
        public void ShipAll(CommModel comModel, AllTables allTables, ExcelMethods excelmethod)
        {
            allTables.dtTempShipAll = CommUtility.CreateShipTable();

            comModel.isError = excelmethod.GetTotalTable(comModel.ShipTablePath, comModel.time, out System.Data.DataTable dtTempShipAll, out string strErrorMessage, EnumPdfType.Ship);
            allTables.dtTempShipAll = dtTempShipAll;
            comModel.strErrorMessage = strErrorMessage;
            if (allTables.dtTempShipAll.Rows.Count > 0)
            {
                if (allTables.dtTempShipAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                {
                    System.Data.DataTable dtShipWithTrue = (from dr in allTables.dtTempShipAll.AsEnumerable()
                                                            where dr["isCompleted"].ToString().ToLower() == "true"
                                                            select dr).CopyToDataTable();

                    allTables.dtShipAll = allTables.dtShipTest.ToListDictionary().Union(dtShipWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtShipAll = allTables.dtShipTest.Copy();
                }
            }
            else
            {
                allTables.dtShipAll = allTables.dtShipTest.Copy();
            }
            foreach (DataRow dr in allTables.dtShipAll.Rows)
            {
                dr["Source"] = "old";
            }
        }
    }
}
