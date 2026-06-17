using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Threading;
using System.Timers;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Data.SqlClient;
using CAPADATOS;
using SAPbobsCOM;
using System.Net;
using System.Net.Mail;
using System.Net.Mime;
using ExcelLibrary.BinaryDrawingFormat;
using ExcelLibrary.BinaryFileFormat;
using ExcelLibrary.CompoundDocumentFormat;
using ExcelLibrary.SpreadSheet;

namespace CierreORDR
{
    public partial class FormPrincipal : Form
    {
        SqlDataReader dr02 = null;
        SqlCommand cmd02 = null;
        public SAPbobsCOM.Company oCompany;
        public SAPbobsCOM.UserTable OTabla;
        public SAPbobsCOM.Recordset rss, rss2, rsse = null;
        public string SQL, SQL2, SQLe = null;
        public string temp_string;
        public int lRetCode, temp_int;
        public bool bloqueo = true;
        public string Corre = null;
        public string activeDir = null;
        
        [DllImport("kernel32.dll", EntryPoint = "SetProcessWorkingSetSize", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
       private static extern int SetProcessWorkingSetSize(IntPtr process, int minimumWorkingSetSize, int maximumWorkingSetSize);
      
        public FormPrincipal()
        {
            InitializeComponent();

            Directorio();
        }

        public  static void alzheimer()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            SetProcessWorkingSetSize(System.Diagnostics.Process.GetCurrentProcess().Handle, -1, -1);
        }

        private void Directorio()
        {
            activeDir = @"c:\TMPXLSSAP";
            string newPath = System.IO.Path.Combine(activeDir, "");
            System.IO.Directory.CreateDirectory(newPath);

            string[] picList = Directory.GetFiles(activeDir, "*.xls");

            foreach (string f in picList)
            {
                File.Delete(f);
            }
        }

     
        private void CERRARORDENESDEVENTA()
        {
            Datos dsReporte = new Datos();
            SAPbobsCOM.Documents Document;
            Document = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders);
                  
            AsignarRecordset();
            ValoresPublicos.string_SQL = "EXEC SPA19_CIERREORDENESDEVENTA";
            rss.DoQuery(ValoresPublicos.string_SQL);
            while (!rss.EoF)
            {
                Corre = null;
                try
                {
                   Document = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders);
                    string sError = "";
                   if (Document.GetByKey(Convert.ToInt32(rss.Fields.Item("DOCENTRY").Value)))
                    {
                        int iVal2 = Document.Close();
                //        int iVal2 = 0;
                        if (iVal2 != 0)
                        {
                            oCompany.GetLastError(out iVal2, out sError);
                            Corre = "Saltar";
                            rss.MoveNext();
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(Document);
                            Document = null;
                        }
                        else
                        {
                            try
                            {
                                DataRow drFilaNueva = dsReporte.Tables["Tabla"].NewRow();
                                drFilaNueva["DOCNUM"] = rss.Fields.Item("DOCNUM").Value.ToString();
                                drFilaNueva["DOCENTRY"] = rss.Fields.Item("DOCENTRY").Value.ToString();
                                drFilaNueva["DOCDATE"] = rss.Fields.Item("DOCDATE").Value.ToString();
                                drFilaNueva["CARDCODE"] = rss.Fields.Item("CARDCODE").Value.ToString();
                                drFilaNueva["CARDNAME"] = rss.Fields.Item("CARDNAME").Value.ToString();
                                drFilaNueva["DOCTOTAL"] = rss.Fields.Item("DOCTOTAL").Value.ToString();
                                drFilaNueva["MESES"] = rss.Fields.Item("MESES").Value.ToString();
                                dsReporte.Tables["Tabla"].Rows.Add(drFilaNueva);
                            }
                            catch (Exception eX)
                            {
                                Console.WriteLine("{0} La causa probable es: ", eX);
                            }
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(Document);
                            Document = null;
                        }

                    }
                }
                catch (Exception ex)
                {
                  
                    Corre = "Error";
                  }
               
              
                if (Corre == null)
                {
                    rss.MoveNext();
                }

                if (Corre == "Error")
                {
                    break;
                }
            }
            ExcelLibrary.DataSetHelper.CreateWorkbook("" + activeDir + "\\" + "ORDENESDEVENTACERRADAS.xls", dsReporte);
            dsReporte.Tables["Tabla"].Clear();
            ENVIOCORREO();
            CerrarRecordSet();
        }

        private void BUSCARDATOSCONEXIONSAP()
        {
            List<entDocumentosdatossap> DATOS = negDocumentos.Datossap();
            if (DATOS != null)
            {
                ValoresPublicos.DbServerType = DATOS[0].DbServerType.ToString().Trim();
                ValoresPublicos.Language = DATOS[0].Language.ToString().Trim();
                ValoresPublicos.Server = DATOS[0].Server.ToString().Trim();
                ValoresPublicos.CompanyDB = DATOS[0].CompanyDB.ToString().Trim();
                ValoresPublicos.DbUserName = DATOS[0].DbUserName.ToString().Trim();
                ValoresPublicos.DbPassword = DATOS[0].DbPassword.ToString().Trim();
                ValoresPublicos.UserName = DATOS[0].UserName.ToString().Trim();
                ValoresPublicos.Password = DATOS[0].Password.ToString().Trim();
                ValoresPublicos.UseTrusted = DATOS[0].UseTrusted.ToString().Trim();
                ValoresPublicos.Periodobloqueo = DATOS[0].Periodobloqueado.ToString().Trim();
                ValoresPublicos.CONFIGSET = DATOS[0].CONFIGSET.ToString().Trim();
                ValoresPublicos.HOST = DATOS[0].HOST.ToString().Trim();
                ValoresPublicos.SMTP_PASSWORD = DATOS[0].SMTP_PASSWORD.ToString().Trim();
                ValoresPublicos.SMTP_USERNAME = DATOS[0].SMTP_USERNAME.ToString().Trim();
                ValoresPublicos.USUARIO_CORREO = DATOS[0].USUARIO_CORREO.ToString().Trim();
                ValoresPublicos.PUERTO = DATOS[0].PUERTO.ToString().Trim();

                oCompany = new SAPbobsCOM.Company();
                switch (ValoresPublicos.DbServerType)
                {
                    case "MSSQL2012":
                        oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2012;
                        break;
                    case "MSSQL2008":
                        oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2008;
                        break;
                    case "MSSQL2014":
                        oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2014;
                        break;
                    default:
                        oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB;
                        break;
                }

                switch (ValoresPublicos.Language)
                {
                    case "Español":
                        oCompany.language = SAPbobsCOM.BoSuppLangs.ln_Spanish;
                        break;
                    default:
                        oCompany.language = SAPbobsCOM.BoSuppLangs.ln_English;
                        break;
                }
                oCompany.Server = ValoresPublicos.Server;
                oCompany.LicenseServer = ValoresPublicos.Server;
                oCompany.CompanyDB = ValoresPublicos.CompanyDB;
                oCompany.DbUserName = ValoresPublicos.DbUserName;
                oCompany.DbPassword = ValoresPublicos.DbPassword;
                oCompany.UserName = ValoresPublicos.UserName;
                oCompany.Password = ValoresPublicos.Password;
                oCompany.UseTrusted = Convert.ToBoolean(ValoresPublicos.UseTrusted);
                lRetCode = oCompany.Connect();
                if (lRetCode != 0)
                {
                    oCompany.GetLastError(out temp_int, out temp_string);
                    MessageBox.Show(temp_string);
                    Application.Exit();
                }
            }

        }


        private void ENVIOCORREO()
        {
            String FROMNAME = "Departamento TI Anwo";
            MailMessage message = new MailMessage();
            message.IsBodyHtml = true;
            message.From = new MailAddress(ValoresPublicos.USUARIO_CORREO, FROMNAME);

            Coneccion cn02 = new Coneccion();
            SqlConnection cnx02 = cn02.conectar();
            cmd02 = new SqlCommand("SPA16_BUSCARUSUARIOSCORREOCIERREORDENESDEVENTA", cnx02);
            cmd02.CommandType = CommandType.StoredProcedure;
            cnx02.Open();
            dr02 = cmd02.ExecuteReader();
            while (dr02.Read())
            {
                message.To.Add(new MailAddress(dr02["CORREO"].ToString()));
            }


            message.CC.Add(new MailAddress(ValoresPublicos.USUARIO_CORREO));

            switch (ValoresPublicos.Tipoenvio)
            {
                case "ERROR":
                    {
                        message.Subject = ValoresPublicos.Tipoenvio + " : Cierre de ordenes de venta no realizada";
                        message.Body = ValoresPublicos.Mensaje;
                        break;
                    }

                default:
                    {
                        message.Subject = ValoresPublicos.Tipoenvio + " : Cierre de ordenes de venta realizada";
                        message.Body = ValoresPublicos.Mensaje;
                        break;
                    }

            }
            string file = "" + activeDir + "\\" + "ORDENESDEVENTACERRADAS.xls";
            System.Net.Mail.Attachment data = new System.Net.Mail.Attachment(file, MediaTypeNames.Application.Octet);

		// Add time stamp information for the file.
		ContentDisposition disposition = data.ContentDisposition;
		disposition.CreationDate = System.IO.File.GetCreationTime(file);
		disposition.ModificationDate = System.IO.File.GetLastWriteTime(file);
		disposition.ReadDate = System.IO.File.GetLastAccessTime(file);

		// Add the file attachment to this e-mail message.
		message.Attachments.Add(data);

            /*

            message.Attachments.Add()
            message.Attachments.Add();
            message.Attachments.Item(0).FileName = 
             * */
            message.Headers.Add("X-SES-CONFIGURATION-SET", ValoresPublicos.CONFIGSET);
            using (var client = new System.Net.Mail.SmtpClient(ValoresPublicos.HOST, Convert.ToInt32(ValoresPublicos.PUERTO)))
            {
                client.Credentials =
                    new System.Net.NetworkCredential(ValoresPublicos.SMTP_USERNAME, ValoresPublicos.SMTP_PASSWORD);
                client.EnableSsl = true;
                client.Timeout = 1000000;
                try
                {
                    client.Send(message);
                    client.Dispose();
                }
                catch
                {
                    client.Dispose();
                }
            }
        }


        private void AsignarRecordset()
        {
            rss = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            ValoresPublicos.string_SQL = null;
        }

        private void CerrarRecordSet()
        {
            if (rss != null) //Liberamos el Recordset haya habido o no excepción
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rss);

        }

        private void Form1_Load(object sender, EventArgs e)
        {
            BUSCARDATOSCONEXIONSAP();
            alzheimer();
            string path = @"c:\LogP\odln2015.txt";
            try
            {
  
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
              
            }
            catch
            {

            }
            CERRARORDENESDEVENTA();
            while (true)
            {
                if (Corre != "Error")
                {
                    break;
                }
                else
                {
                    oCompany.Disconnect();
                    CerrarRecordSet();
                    BUSCARDATOSCONEXIONSAP();
                    Corre = null;
                    CERRARORDENESDEVENTA();
                }
            }
            using (StreamWriter sw = File.CreateText(path)) { }
            alzheimer();
            Application.Exit();
        }
    }
}