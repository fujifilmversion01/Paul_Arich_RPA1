using System;
using System.Collections.Generic;
using System.Data;
using System.Dynamic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace FUJIFilm.SSD.CSharpLibrary.Common.Extensions
{
    /// <summary>
    /// DataTableExtension DataTable相關擴充
    /// </summary>
    public static class DataTableExtension
    {
        /// <summary>
        /// 泛用型轉換 DataTable To List
        /// </summary>
        /// <typeparam name="T">擴充對像泛型:T</typeparam>
        /// <param name="dt">擴充對象:DataTable</param>
        /// <returns>結果陣列</returns>
        public static List<T> ToList<T>(this DataTable dt) where T : new()
        {
            List<T> Temp = new List<T>();
            try
            {
                var columnNames = dt.Columns.Cast<DataColumn>()
                .Select(c => c.ColumnName)
                .ToList();
                return dt.AsEnumerable().Select(row =>
                {
                    T model = new T();
                    var ps = model.GetType().GetProperties();
                    foreach (var property in ps)
                    {
                        if (columnNames.Contains(property.Name))
                        {
                            var value = row[property.Name] == DBNull.Value ? null : Convert.ChangeType(row[property.Name], property.PropertyType);
                            property.SetValue(model, value);
                        }
                    }
                    return model;
                }).ToList();
            }
            catch (Exception) { throw; }
        }
        /// <summary>
        /// 將DataTable轉成List Dictionary
        /// </summary>
        /// <param name="dt">目標物件</param>
        /// <returns>結果陣列</returns>
        public static List<Dictionary<string, dynamic>> ToListDictionary(this DataTable dt)
        {
            List<Dictionary<string, dynamic>> Temp = new List<Dictionary<string, dynamic>>();
            try
            {
                return dt.AsEnumerable().Select(row =>
                {
                    Dictionary<string, dynamic> model = new Dictionary<string, dynamic>();
                    foreach (DataColumn oDC in dt.Columns)
                    {
                        if (row[oDC.ColumnName] is DBNull)
                            model.Add(oDC.ColumnName, string.Empty);
                        else
                            model.Add(oDC.ColumnName, Convert.ChangeType(row[oDC.ColumnName], oDC.DataType));
                    }
                    return model;
                }).ToList();
            }
            catch (Exception) { throw; }
        }


        public static List<dynamic> ToExpandoObjectList(this DataTable self)
        {
            var result = new List<dynamic>(self.Rows.Count);
            foreach (var row in self.Rows.OfType<DataRow>())
            {
                var expando = new ExpandoObject() as IDictionary<string, object>;
                foreach (var col in row.Table.Columns.OfType<DataColumn>())
                {
                    expando.Add(col.ColumnName, row[col]);
                }
                result.Add(expando);
            }
            return result;
        }


        public static List<List<dynamic>> ToExpandoObjectList(this DataSet self)
        {
            var result = new List<List<dynamic>>(self.Tables.Count);
            foreach (var table in self.Tables.OfType<DataTable>())
            {
                result.Add(table.ToExpandoObjectList().ToList());
            }
            return result;
        }
    }

}
