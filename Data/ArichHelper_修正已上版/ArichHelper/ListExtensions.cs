using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;

namespace FUJIFilm.SSD.CSharpLibrary.Common.Extensions
{
    /// <summary>
    /// ListExtensions List相關擴充
    /// </summary>
    public static class ListExtensions
    {
        /// <summary>
        /// 轉成DataTable
        /// </summary>
        /// <typeparam name="T">擴充對像泛型:T</typeparam>
        /// <param name="items">擴充對象:List</param>
        /// <returns>DataTable</returns>
        public static DataTable ToDataTable<T>(this List<T> items)
        {
            try
            {
                DataTable dataTable = new DataTable(typeof(T).Name);

                //Get all the properties
                PropertyInfo[] Props = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance);
                foreach (PropertyInfo prop in Props)
                {
                    //Defining type of data column gives proper data table 
                    var type = (prop.PropertyType.IsGenericType && prop.PropertyType.GetGenericTypeDefinition() == typeof(Nullable<>) ? Nullable.GetUnderlyingType(prop.PropertyType) : prop.PropertyType);
                    //Setting column names as Property names
                    dataTable.Columns.Add(prop.Name, type);
                }
                foreach (T item in items)
                {
                    var values = new object[Props.Length];
                    for (int i = 0; i < Props.Length; i++)
                    {
                        //inserting property values to datatable rows
                        values[i] = Props[i].GetValue(item, null);
                    }
                    dataTable.Rows.Add(values);
                }
                //put a breakpoint here and check datatable
                return dataTable;
            }
            catch (Exception) { throw; }
        }
        public static DataTable ToDataTable<T>(this IEnumerable<T> items, List<dynamic> listCheckDate)
        {
            try
            {
                List<string> listKeepColumns = new List<string>() { "_STATE_" };
                DataTable dataTable = new DataTable(typeof(T).Name);

                //Get all the properties
                int jIndex = 0;
                PropertyInfo[] Props = typeof(T).GetProperties();
                foreach (PropertyInfo prop in Props)
                {
                    if (prop.Name.IndexOf("dto") == 0)
                        continue;
                    if (listKeepColumns.Contains(prop.Name))
                        continue;
                    //Defining type of data column gives proper data table 
                    //var type = (prop.PropertyType.IsGenericType && prop.PropertyType.GetGenericTypeDefinition() == typeof(Nullable<>) ? Nullable.GetUnderlyingType(prop.PropertyType) : prop.PropertyType);
                    //Setting column names as Property names
                    dataTable.Columns.Add(prop.Name);
                    jIndex++;
                }
                var listCols = (listCheckDate[0] as Dictionary<string, string>).Keys;
                foreach (string k in listCols)
                {
                    dataTable.Columns.Add(k);
                    jIndex++;
                }
                int oldjIndex = jIndex;

                int iIndex = 1;
                foreach (T item in items)
                {
                    jIndex = 0;
                    var values = new object[oldjIndex];
                    foreach (PropertyInfo prop in Props)
                    {
                        if (prop.Name.IndexOf("dto") == 0)
                            continue;
                        if (listKeepColumns.Contains(prop.Name))
                            continue;
                        values[jIndex] = prop.GetValue(item, null);
                        jIndex++;
                    }
                    var main = listCheckDate[iIndex - 1];
                    foreach (string k in listCols)
                    {
                        values[jIndex] = main[k];
                        jIndex++;
                    }
                    dataTable.Rows.Add(values);
                    iIndex++;
                }
                return dataTable;
            }
            catch (Exception ex) { throw; }
        }
        public static DataTable ToDataTable(this List<Dictionary<string, dynamic>> items)
        {
            try
            {
                DataTable dataTable = new DataTable();

                //Get all the properties
                foreach (string prop in items[0].Keys)
                {
                    dataTable.Columns.Add(prop);
                }
                foreach (Dictionary<string, dynamic> item in items)
                {
                    DataRow row = dataTable.NewRow();
                    foreach (string prop in item.Keys)
                    {
                        row[prop] = item[prop];
                    }
                    dataTable.Rows.Add(row);
                }
                //put a breakpoint here and check datatable
                return dataTable;
            }
            catch (Exception) { throw; }
        }
    }

}
