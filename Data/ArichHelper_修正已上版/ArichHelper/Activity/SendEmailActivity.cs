using System;
using System.Activities;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.ComponentModel;
using IniParser.Model;
using System.Data;
using logMessage.Enums;
using logMessage.CommUiltility;
using System.Security.Cryptography.X509Certificates;

namespace ArichHelper.Activity
{
    [DisplayName("久裕 PDF 寄信")]
    public class SendEmailActivity : CodeActivity
    {

        [Category("Input")]
        [DisplayName("01. 設定檔")]
        [RequiredArgument]
        public InArgument<IniData> InArg_iniData { get; set; }

        [Category("Input")]
        [DisplayName("02. 執行時間")]
        [RequiredArgument]
        public InArgument<DateTime> InArg_ExecuteTime { get; set; }

        [Category("Input")]
        [DisplayName("03. 收件者Table")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtTo { get; set; }

        [Category("Input")]
        [DisplayName("04. CC者Table")]
        [RequiredArgument]
        public InArgument<DataTable> InArg_dtCC { get; set; }

        [Category("Input")]
        [DisplayName("05. 主旨")]
        [RequiredArgument]
        public InArgument<string> InArg_strSubject { get; set; }

        [Category("Input")]
        [DisplayName("06. 內容")]
        [RequiredArgument]
        public InArgument<string> InArg_strBody { get; set; }

        [Category("Input")]
        [DisplayName("07. 附件位置")]
        [RequiredArgument]
        public InArgument<string> InArg_strAttachmentPath { get; set; }

        [Category("Output")]
        [DisplayName("08. 執行是否發生錯誤")]
        [RequiredArgument]
        public OutArgument<bool> OutArg_IsError { get; set; }

        [Category("Output")]
        [DisplayName("09. 錯誤訊息")]
        [RequiredArgument]
        public OutArgument<string> OutArg_strMessage { get; set; }

        protected override void Execute(CodeActivityContext context)
        {
            LogMessageMethods logMessage = new LogMessageMethods();

            bool isError = false;
            string strErrorMessage = string.Empty;
            IniData ini_Data = context.GetValue(InArg_iniData);
            DateTime ExecuteTime = context.GetValue(InArg_ExecuteTime);
            DataTable dtTo = context.GetValue(InArg_dtTo);
            DataTable dtCC = context.GetValue(InArg_dtCC);
            string strSubject = context.GetValue(InArg_strSubject);
            string strBody = context.GetValue(InArg_strBody);
            string strAttachmentPath = context.GetValue(InArg_strAttachmentPath);
            string strLogMessagePath = ini_Data["Settings"]["LogMessagePath"];

            List<string> listTo = new List<string>();
            List<string> listCC = new List<string>();

            //收件者
            foreach (DataRow dr in dtTo.Rows)
            {
                listTo.Add(dr["收件人"].ToString());
            }

            //CC
            foreach(DataRow dr in dtCC.Rows)
            {
                listCC.Add(dr["CC"].ToString());
            }

            //紀錄
            logMessage.LogMessage(LogLevel.Trace, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, "夾帶檔案開始");

            isError = DoSendEmail(listTo, listCC, strAttachmentPath, strBody, strSubject, out strErrorMessage);
            if (isError)
            {
                logMessage.LogMessage(LogLevel.Error, FileType.xlsx, System.IO.Path.Combine(strLogMessagePath, ExecuteTime.ToString("yyyyMMdd"), "流程紀錄.xlsx"), DateTime.Now, strErrorMessage);
                context.SetValue(OutArg_IsError, true);
                context.SetValue(OutArg_strMessage, strErrorMessage);
            }


            context.SetValue(OutArg_IsError, isError);
            context.SetValue(OutArg_strMessage, strErrorMessage);

        }

        private bool DoSendEmail(List<string> To, List<string> CC, string strAttachmentPath, string strBody, string strSubject, out string strErrorMessage)
        {
            strErrorMessage = string.Empty;
            try
            {
                System.Net.ServicePointManager.ServerCertificateValidationCallback = new System.Net.Security.RemoteCertificateValidationCallback(ValidateServerCertificate);
                System.Net.Mail.SmtpClient smtpClient = new System.Net.Mail.SmtpClient("smtp-mail.outlook.com");
                smtpClient.Port = 587;
                smtpClient.EnableSsl = true;
                System.Net.NetworkCredential credentials = new System.Net.NetworkCredential("wms.rpa@arich.com.tw", "fujifilmrpa99");
                smtpClient.Credentials = credentials;


                System.Net.Mail.MailMessage mail = new System.Net.Mail.MailMessage();
                mail.From = new System.Net.Mail.MailAddress("wms.rpa@arich.com.tw", "fujifilmrpa99");

                string strTo = string.Empty;
                string strCC = string.Empty;

                //新增收件者
                for (int i = 0; i < To.Count(); i++)
                {
                    mail.To.Add(string.Format("{0}", To[i].ToString()));
                }

                //新增CC
                for (int i = 0; i < CC.Count(); i++)
                {
                    mail.CC.Add(string.Format("{0}", CC[i].ToString()));
                }

                //寫入主旨
                mail.Subject = strSubject;

                //寫入信件內容
                mail.Body = strBody;

                //加入附件
                mail.Attachments.Add(new System.Net.Mail.Attachment(strAttachmentPath));

                smtpClient.Send(mail);

                mail.Dispose();

                smtpClient.Dispose();
            }
            catch (Exception ex)
            {
                strErrorMessage = string.Format("錯誤訊息: {0}, 步驟: {1}", ex.Message, ex.StackTrace);
                return true;
            }

            return false;
        }

        private static bool ValidateServerCertificate(Object sender, X509Certificate certificate, X509Chain chain, System.Net.Security.SslPolicyErrors sslPolicyErrors)
        {
            return true;
        }

    }
}
