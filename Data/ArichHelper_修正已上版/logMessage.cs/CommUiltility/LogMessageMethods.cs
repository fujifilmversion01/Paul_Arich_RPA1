using logMessage.Enums;
using logMessage.ExcelMethods;
using System;
using System.Windows;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace logMessage.CommUiltility
{
    public class LogMessageMethods
    {
        LogMessageToExcel logMessage = new LogMessageToExcel();

        public void LogMessage(LogLevel loglevel, FileType filetype, string strfilepath, DateTime ExecuteTime, string strmessage)
        {
            string strErrorMessage = string.Empty;
            bool iserror = false;

            switch ((int)filetype)
            {
                case 2:
                    iserror = logMessage.DoLogMessageToExcel(loglevel.ToString(), strfilepath, ExecuteTime, strmessage, out strErrorMessage);
                    if (loglevel.ToString() == "Error")
                    {
                        MessageBox.Show(strmessage, "程式異常結束", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        Environment.Exit(0); // 強制結束程式
                    }
                    break;

            }
        }
    }
}
