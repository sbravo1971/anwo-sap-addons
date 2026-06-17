using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Runtime.InteropServices;

namespace WindowsApplication4
{
   


    public partial class FormPrincipal : Form
    {
        
        private SAPbobsCOM.Recordset rss = null;
        public SAPbobsCOM.Company oCompany;
        public string SQL = null;
        public string Corre = null;
        public string Ruta = Application.StartupPath.ToString();
        public string fileName = null;
        public string Linea = "";
        public string Server = "";
        public string DataBase = "";
        public string DBUser = "";
        public string DBPass = "";
        public string User = "";
        public string Pass = "";
        public string MSQL = "";
        
        [DllImport("kernel32.dll", EntryPoint = "SetProcessWorkingSetSize", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
       private static extern int SetProcessWorkingSetSize(IntPtr process, int minimumWorkingSetSize, int maximumWorkingSetSize);
      
        public FormPrincipal()
        {
            InitializeComponent();
        }

        public  static void alzheimer()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            SetProcessWorkingSetSize(System.Diagnostics.Process.GetCurrentProcess().Handle, -1, -1);
        }

        private void Leerdatos()
        {
            SAPbobsCOM.Recordset _recordset = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            AsignarRecordset();
           
            string Fecha = Convert.ToString(DateTime.Now);
            int salida = 0;
            rss.DoQuery("select max(str(Code))  as ultimo from [@DOCCERR]");
            if (!rss.EoF)
            {
                salida = Convert.ToInt32(rss.Fields.Item("Ultimo").Value);
            }

            if (salida == 0)
            {
                salida++;
            }
            CerrarRecordSet();
        }
        private void AsignarRecordset()
        {
            rss = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            SQL = null;
        }
        private void CerrarRecordSet()
        {
            if (rss != null) //Liberamos el Recordset haya habido o no excepción
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rss);
        }

        private void ProcesarDatos()
        {
           
            SAPbobsCOM.Recordset rss_Cierre = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            string sSQL_Consulta = "SELECT T0.DOCENTRY FROM ORDN T0 WITH (NOLOCK) WHERE T0.DocStatus = 'O' AND convert(char(8),T0.DocDate ,112) < = DATEADD(MM,-18,convert(char(8),GETDATE() ,112)) ORDER BY T0.DocDate DESC";
            rss_Cierre.DoQuery(sSQL_Consulta);
            while (!rss_Cierre.EoF)
            {
                Corre = null;
                int Docentry = Convert.ToInt32(rss_Cierre.Fields.Item("DocEntry").Value);
              
                /* int dias = Convert.ToInt32(rss_Cierre.Fields.Item("Dias").Value);
                   DateTime  docdate = Convert.ToDateTime(rss_Cierre.Fields.Item("Docdate").Value);
                   int Docnum = Convert.ToInt32(rss_Cierre.Fields.Item("Docnum").Value);
                */

                try
                {
                    SAPbobsCOM.Documents Document;
                    Document = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oReturns);
                    string sError = "";
                    bool iVal = Document.GetByKey(Docentry);
                    if (iVal)
                    {
                        int iVal2 = Document.Close();
                        if (iVal2 != 0)
                        {
                            oCompany.GetLastError(out iVal2, out sError);
                            //    Fecha = DateTime.Now.ToString();
                            //    Application.Exit();
                            Corre = "Saltar";
                            rss_Cierre.MoveNext();
                        }

                    }
                }
                catch (Exception ex)
                {
                  
                    Corre = "Error";
                    
                }
               
                /*
                try
                {
                    SAPbobsCOM.UserTable sboTable = (SAPbobsCOM.UserTable)oCompany.UserTables.Item("DOCCERR");
                    sboTable.Code = Convert.ToString(salida);
                    sboTable.Name = Convert.ToString(salida);
                    sboTable.UserFields.Fields.Item("U_Tipo").Value = "Cotizacion";
                    sboTable.UserFields.Fields.Item("U_Docentry").Value = Docentry;
                    sboTable.UserFields.Fields.Item("U_DOcnum").Value = Docnum;
                    sboTable.UserFields.Fields.Item("U_dias").Value = dias;
                    sboTable.UserFields.Fields.Item("U_Docdate").Value = docdate;

                    int ErrCode = sboTable.Add();
                    if (ErrCode != 0)
                    { }


                }
                catch(Exception ex)
                {
                    lRetCode = oCompany.Connect();

                    MessageBox.Show("Aqui Nombre de evento: " + ex.Message);
                }
                */
                if (Corre == null)
                {
                    rss_Cierre.MoveNext();
                }

                if (Corre == "Error")
                {
                   
                    break;
                }
            }
        }

        private void ConectarSAP()
        {
            alzheimer();     
            using (System.IO.StreamReader sr = System.IO.File.OpenText(fileName))
            {
                string s = "";
                int i = 0;
                while ((s = sr.ReadLine()) != null)
                {
                    Linea = s;
                    if (i > 0)
                    {
                        if (Linea.Substring(0, 4) == "SERV")
                        {
                            Server = Linea.Substring(5, Linea.Length - 5);
                        }
                        if (Linea.Substring(0, 4) == "BASE")
                        {
                            DataBase = Linea.Substring(5, Linea.Length - 5);
                        }
                        if (Linea.Substring(0, 4) == "USDB")
                        {
                            DBUser = Linea.Substring(5, Linea.Length - 5);
                        }
                        if (Linea.Substring(0, 4) == "PADB")
                        {
                            DBPass = Linea.Substring(5, Linea.Length - 5);
                        }
                        if (Linea.Substring(0, 4) == "USSI")
                        {
                            User = Linea.Substring(5, Linea.Length - 5);
                        }
                        if (Linea.Substring(0, 4) == "PASI")
                        {
                            Pass = Linea.Substring(5, Linea.Length - 5);
                        }
                        if (Linea.Substring(0, 4) == "MSQL")
                        {
                            MSQL = Linea.Substring(5, Linea.Length - 5);
                        }
                    }

                    i++;
                }
            }
        }

        private void EntrarASAP()
        {

            int lRetCode, temp_int;
            string temp_string;
            //    SAPbobsCOM.Company oCompany = new SAPbobsCOM.Company();
            oCompany = new SAPbobsCOM.Company();
            if (MSQL == "2012")
            {
                oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2012;
            }
            else
            {
                oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2008;
            }
            oCompany.language = SAPbobsCOM.BoSuppLangs.ln_English;
            oCompany.Server = Server;
            oCompany.CompanyDB = DataBase;
            oCompany.DbUserName = DBUser;
            oCompany.DbPassword = DBPass;
            oCompany.UserName = User;
            oCompany.Password = Pass;
            lRetCode = oCompany.Connect();
            oCompany.GetLastError(out temp_int, out temp_string);
            String error = temp_string;

            if (lRetCode != 0)
            {
                if (lRetCode == -107)
                {
                    MessageBox.Show("Nombre de usuario o clave de acceso incorrectos");
                    Application.Exit();
                }
                if (lRetCode != 0)
                {
                    oCompany.GetLastError(out temp_int, out temp_string);
                    MessageBox.Show(temp_string);
                    Application.Exit();
                }
            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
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

            fileName = Ruta + "\\Coneccion.ini";
            if (!System.IO.File.Exists(fileName))
            {
                MessageBox.Show("Verifique que el archivo [Coneccion.ini] este junto al programa ejecutable");
                Application.Exit();
            }
            else
            {
                ConectarSAP();
                EntrarASAP();
               
            }
            Leerdatos();
            ProcesarDatos();
            while (true)
            {
                if (Corre != "Error")
                {
                    break;
                }
                else
                {
               
                    oCompany.Disconnect();
                    ConectarSAP();
                    EntrarASAP();
                    Leerdatos();
                    Corre = null;
                    ProcesarDatos();
                  
                }
            }
            using (StreamWriter sw = File.CreateText(path)) { }
            alzheimer();
            Application.Exit();
        }
    }
}