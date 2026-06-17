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

            string path = @"c:\LogP\Entregas.txt";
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
                oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2008;
            }
            else
            {
                oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2012;
            }
          


            oCompany.language = SAPbobsCOM.BoSuppLangs.ln_Spanish;
            oCompany.LicenseServer = "192.9.200.161";
            oCompany.Server = "192.9.200.161";
            oCompany.CompanyDB = DataBase;
            oCompany.DbUserName = DBUser;
            oCompany.DbPassword = DBPass;
            oCompany.UserName = User;
            oCompany.Password = Pass;
         //   oCompany.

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

            try
            {

                SAPbobsCOM.Recordset _recordset = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                SAPbobsCOM.Recordset _recordsetUsd = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                SAPbobsCOM.Recordset _recordsetUlt = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                string sSQLAut = "";
                oCompService = oCompany.GetCompanyService();
                string Corre = "";
                string Fecha = Convert.ToString(DateTime.Now);
                int salida = 0;
                _recordsetUlt.DoQuery("select isnull(max(str(Code)),0)  as ultimo from [@ORDENESCERRADAS]");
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
                //string sSQL_Consulta = "SELECT docentry,DATEDIFF(day, docdate, getdate()) as Dias,docdate,docnum from odln where docdate <= getdate() and docstatus = 'O' and DATEDIFF(day, docdate, getdate()) < 96";
                string sSQL_Consulta = "SELECT O.DOCENTRY, DATEDIFF(DAY, O.DOCDATE, GETDATE()) AS DIAS, O.DOCDATE, O.DocNum FROM OINV O WHERE O.DocStatus = 'O' AND O.DocDate < = '20151231' ORDER BY O.DocDate ASC";
                rss_Cierre.DoQuery(sSQL_Consulta);
                while (!rss_Cierre.EoF)
                {
                    int Docentry = Convert.ToInt32(rss_Cierre.Fields.Item("Docentry").Value);
                    int dias = Convert.ToInt32(rss_Cierre.Fields.Item("Dias").Value);
                    string docdate = Convert.ToString(rss_Cierre.Fields.Item("Docdate").Value);
                    int Docnum = Convert.ToInt32(rss_Cierre.Fields.Item("Docnum").Value);
                    //      string Itemcode = Convert.ToString(rss_Cierre.Fields.Item("Itemcode").Value);

                    SAPbobsCOM.Documents Document;
                    //Entregas
                    //Document = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                    Document = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                    string sError = "";

                    bool iVal = Document.GetByKey(Docentry);
                    if (iVal)

                        Application.Exit();

                    {
                        int iVal2 = Document.Close();
                        if (iVal2 != 0)
                        {
                            oCompany.GetLastError(out iVal2, out sError);
                            Fecha = DateTime.Now.ToString();
                            using (System.IO.StreamWriter file = new System.IO.StreamWriter(@"L:\Tarea Programada\Cierre Facturas\Errores.txt", true))
                            {
                                file.WriteLine("ERROR:" + sError + ":::::" + "DocEntry" + " " + Docentry);
                            }
                            Application.Exit();
                        }
                        else
                        {
                            salida++;
                            Corre = Convert.ToString(salida);
                            sSQLAut = "insert into [@ORDENESCERRADAS](Code,Name,U_Tipo,U_Docentry,U_DOcnum,U_dias,U_Docdate) Values('" + Corre + "','" + Corre + "','" + "Cotizacion" + "','" + Docentry + "','" + Docnum + "','" + dias + "','" + docdate + "')";
                            _recordsetUlt.DoQuery(sSQLAut);
                        }
                    }


                    rss_Cierre.MoveNext();
                }
            }
            catch (Exception ex)

            {
                
                Application.Exit();
            }


            using (StreamWriter sw = File.CreateText(path)) { }
            Application.Exit();
        }
    }
}