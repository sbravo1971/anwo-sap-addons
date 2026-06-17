using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.IO;


namespace WindowsApplication4
{

    public partial class FormPrincipal : Form
    {
        public FormPrincipal()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {

            string path = @"c:\LogP\Cotizaciones.txt";
            try
            {
  
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
              
            }
            catch
            {
               // Console.WriteLine("Double copying is not allowed, as expected.");
            }

            string Ruta = Application.StartupPath.ToString();
            string fileName = Ruta + "\\Coneccion.ini";
            string Linea = "";
            string Server = "";
            string DataBase = "";
            string DBUser = "";
            string DBPass = "";
            string User = "";
            string Pass = "";
            string MSQL = "";

            #region " Lee Ini"
            //Lee Ini para coneccion base de dato.
            if (!System.IO.File.Exists(fileName))
            {
                MessageBox.Show("Verifique que el archivo [Coneccion.ini] este junto al programa ejecutable");
                Application.Exit();
            }
            else
            {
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
            #endregion

            #region Coneccion Database
            SAPbobsCOM.CompanyService oCompService;
            int lRetCode, temp_int;
            string temp_string;
            SAPbobsCOM.Company oCompany = new SAPbobsCOM.Company();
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
            #endregion



            SAPbobsCOM.Recordset _recordset = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            SAPbobsCOM.Recordset _recordsetUsd = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            SAPbobsCOM.Recordset _recordsetUlt = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            string sSQLAut = "";
            oCompService = oCompany.GetCompanyService();
            string Corre = "";
            string Fecha = Convert.ToString(DateTime.Now);
            int salida = 0;
            _recordsetUlt.DoQuery("select max(str(Code))  as ultimo from [@DOCCERR]");
            if (!_recordsetUlt.EoF)
            {
                Corre = Convert.ToString(_recordsetUlt.Fields.Item("Ultimo").Value);
                salida = Convert.ToInt32(Corre);
            }
            if (salida == 0)
            {
                salida++;
            }
           
            SAPbobsCOM.Recordset rss_Cierre = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            string sSQL_Consulta = "SELECT docentry,DATEDIFF(day, docdate, getdate()) as Dias,docdate,docnum from oqut where docdate <= getdate() and docstatus = 'O' and DATEDIFF(day, docdate, getdate()) >30";
            rss_Cierre.DoQuery(sSQL_Consulta);
            while (!rss_Cierre.EoF)
            {
                int Docentry = Convert.ToInt32(rss_Cierre.Fields.Item("Docentry").Value);
                int dias = Convert.ToInt32(rss_Cierre.Fields.Item("Dias").Value);
                string docdate = Convert.ToString(rss_Cierre.Fields.Item("Docdate").Value);
                int Docnum = Convert.ToInt32(rss_Cierre.Fields.Item("Docnum").Value);
                try
                {
                    SAPbobsCOM.Documents Document;
                    Document = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oQuotations);
                    string sError = "";
                    bool iVal = Document.GetByKey(Docentry);
                    if (iVal)
                    {
                        int iVal2 = Document.Close();
                        if (iVal2 != 0)
                        {
                            oCompany.GetLastError(out iVal2, out sError);
                            Fecha = DateTime.Now.ToString();
                            Application.Exit();
                        }
                      
                    }
                }
                catch 
                {
                    Application.Exit();
                }
                salida++;
                Corre = Convert.ToString(salida);
                sSQLAut = "insert into [@DOCCERR](Code,Name,U_Tipo,U_Docentry,U_DOcnum,U_dias,U_Docdate) Values('" + Corre + "','" + Corre + "','" + "Cotizacion" + "','" + Docentry + "','" + Docnum + "','" + dias + "','" + docdate + "')";
                _recordsetUlt.DoQuery(sSQLAut);

                rss_Cierre.MoveNext();
            }
            using (StreamWriter sw = File.CreateText(path)) { }
            Application.Exit();
        }
    }
}