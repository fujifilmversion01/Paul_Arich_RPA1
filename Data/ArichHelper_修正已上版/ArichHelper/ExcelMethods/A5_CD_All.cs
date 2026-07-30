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
    internal class A5_CD_All
    {
        public A5_CD_All(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {
            CD_All(commModel, allTables, excelmethod);
        }
        public void CD_All(CommModel commModel, AllTables allTables, ExcelMethods excelmethod)
        {
            allTables.dtTempCDAll = CommUtility.CreateCDTable();
            commModel.isError = excelmethod.GetTotalTable(commModel.CDTablePath, commModel.time, out System.Data.DataTable dtTempCDAll, out string strErrorMessage, EnumPdfType.CD);
            allTables.dtTempCDAll = dtTempCDAll;
            commModel.strErrorMessage = strErrorMessage;
            if (allTables.dtTempCDAll.Rows.Count > 0)
            {
                if (allTables.dtTempCDAll.AsEnumerable().Where(r => r["isCompleted"].ToString().ToLower() == "true").FirstOrDefault() != null)
                {
                    System.Data.DataTable dtCDWithTrue = (from dr in allTables.dtTempCDAll.AsEnumerable()
                                                          where dr["isCompleted"].ToString().ToLower() == "true"
                                                          select dr).CopyToDataTable();

                    allTables.dtCDAll = allTables.dtCDTest.ToListDictionary().Union(dtCDWithTrue.ToListDictionary()).ToList().ToDataTable();
                }
                else
                {
                    allTables.dtCDAll = allTables.dtCDTest.Copy();
                }
            }
            else
            {
                allTables.dtCDAll = allTables.dtCDTest.Copy();
            }
            foreach (DataRow dr in allTables.dtCDAll.Rows)
            {
                dr["Source"] = "old";
            }
        }
    }
}
