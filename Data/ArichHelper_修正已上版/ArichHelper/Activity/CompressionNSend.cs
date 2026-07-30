using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 壓縮檔案並傳送至指定資料夾")]
    public class CompressionNSend : CodeActivity
    {

        [RequiredArgument]
        [Category("Input")]
        [DisplayName("01. 檔案來源位置")]
        public InArgument<string> InArg_strFileFullPath { get; set; }

        [RequiredArgument]
        [Category("Input")]
        [DisplayName("02. 檔案輸出位置")]
        public InArgument<string> InArg_strFileOutputPath { get; set; }

        [RequiredArgument]
        [Category("Output")]
        [DisplayName("03. 是否出錯")]
        public OutArgument<bool> OutArg_isError { get; set; }

        [RequiredArgument]
        [Category("Output")]
        [DisplayName("04. 錯誤訊息")]
        public OutArgument<string> OutArg_strErrorMessage { get; set; }


        protected override void Execute(CodeActivityContext context)
        {
            string strfilefullpath = context.GetValue(InArg_strFileFullPath);
            string strfileoutputpath = context.GetValue(InArg_strFileOutputPath);


            

        }
    }
}
