using logMessage.Enums;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace logMessage.Models
{
    public class MessageModel
    {
        public LogLevel enumLoglevel { get; set; }
        public string strFilePath { get; set; }
        public string strErrorMessage { get; set; }
        public string strFileName { get; set; }
        public FileType enumFileType { get; set; }
        
        //public MessageModel(LogLevel enumLoglevel, FileType enumFileType, string strFilePath, string strFileName, string strErrorMessage)
        //{
        //    this.enumLoglevel = enumLoglevel;
        //    this.enumFileType = enumFileType;
        //    this.strFilePath = strFilePath;
        //    this.strFileName = strFileName;
        //    this.strErrorMessage = strErrorMessage;
        //}

    }
}
