using System;
using System.Activities;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 解析")]
    public sealed class PDFParserAll : CodeActivity
    {
        [Category("Input")]
        [DisplayName("01. PDF來源位置")]
        [RequiredArgument]
        public InArgument<string> InArg_strInputPath { get; set; }

        [Category("Input")]
        [DisplayName("02. 結果放置位置")]
        [RequiredArgument]
        public InArgument<string> InArg_strOutPutPath { get; set; }

        [Category("Input")]
        [DisplayName("03. 字串陣列")]
        [RequiredArgument]
        public InArgument<List<string>> InArg_listInput { get; set; }

        [Category("Input")]
        [DisplayName("04.PDF類型")]
        [RequiredArgument]
        public InArgument<int> InArg_iPdfType { get; set; }

        [Category("Output")]
        [DisplayName("05. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("06. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {

        }
    }
}
