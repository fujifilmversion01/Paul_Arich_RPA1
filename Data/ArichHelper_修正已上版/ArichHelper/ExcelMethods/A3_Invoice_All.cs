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
    public class A3_Invoice_All
    {
        public A3_Invoice_All(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {
            InvoiceAll(commModel, allTables, excelmethod);

        }
        public void InvoiceAll(CommModel comModel, AllTables allTables, ExcelMethods excelmethod)
        {
            allTables.dtTempReciptAll = CommUtility.CreateReciptTable();
            comModel.isError = excelmethod.GetTotalTable(comModel.ReciptTablePath, comModel.time, out System.Data.DataTable dtTempReciptAll, out string strErrorMessage, EnumPdfType.Recipt);
            allTables.dtTempReciptAll = dtTempReciptAll;
            comModel.strErrorMessage = strErrorMessage;
            if (allTables.dtTempReciptAll.Rows.Count > 0)
            {
                if (allTables.dtTempReciptAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                {
                    System.Data.DataTable dtReciptWithTrue = (from dr in allTables.dtTempReciptAll.AsEnumerable()
                                                              where dr["isCompleted"].ToString().ToLower() == "true"
                                                              select dr).CopyToDataTable();

                    allTables.dtReciptAll = allTables.dtReciptTest.ToListDictionary().Union(dtReciptWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtReciptAll = allTables.dtReciptTest.Copy();
                }
            }
            else
            {
                allTables.dtReciptAll = allTables.dtReciptTest.Copy();
            }
            foreach (DataRow dr in allTables.dtReciptAll.Rows)
            {
                dr["Source"] = "old";
            }
        }
    }
}
