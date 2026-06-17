using System;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using System.Data;


namespace UPDATERETENCION
{

    public partial class UPDATERETENCION : Form
    {
        public SAPbobsCOM.Recordset rss = null;
        public SAPbobsCOM.Company oCompany;
        public SAPbobsCOM.Documents oDocuments;

        public UPDATERETENCION()
        {
            InitializeComponent();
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

        private void UPDATESN()
        {
            try
            {
                SAPbobsCOM.BusinessPartners BP;
                AsignarRecordset();
                ValoresPublicos.string_SQL = "EXEC SBOUPDATERETENCIONPROVEEDORES";
                rss.DoQuery(ValoresPublicos.string_SQL);
                while (!rss.EoF)
                {
                    BP = ((SAPbobsCOM.BusinessPartners)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oBusinessPartners)));
                    bool iVal = BP.GetByKey(Convert.ToString(rss.Fields.Item("CardCode").Value));
                    if (iVal)
                    {
                        BP.BPWithholdingTax.Add();
                        string xxxxx = Convert.ToString(rss.Fields.Item("CardCode").Value);
                        switch (Convert.ToString(rss.Fields.Item("Code").Value))
                        {
                            case "W1":

                                BP.BPWithholdingTax.WTCode = "W11";
                                break;
                            default:
                                BP.BPWithholdingTax.WTCode = "W41";
                                break;
                        }
                        BP.Update();
                    }
                    rss.MoveNext();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(BP);
                    BP = null;
                }
            }
            catch (Exception ex)
            {

                Application.Exit();
            }
            finally
            {


                CerrarRecordSet();
                Application.Exit();
            }
        }
        private void CONECTARSENVIAR()
        {
            int lRetCode, temp_int;
            string temp_string;
            oCompany = new SAPbobsCOM.Company();
            oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2012;

            /*
             
            oCompany.Server = "srvhanaexplora:30015";
            oCompany.LicenseServer = "srvhanaexplora:40000";
            oCompany.CompanyDB = "PRDEXPLORA";
            oCompany.DbUserName = "SYSTEM";
            oCompany.DbPassword = "eXpadmin*1";
            oCompany.UserName = "manager";
            oCompany.Password = "3xpl0r5!";
            oCompany.UseTrusted = true;
             */
            oCompany.Server = "SERV-SAP";
            oCompany.CompanyDB = "Anwo_Produccion";
            oCompany.DbUserName = "sa";
            oCompany.DbPassword = "mindri";
            oCompany.UserName = "TI_PROCE";
            oCompany.Password = "anwo2019";
            //oCompany.UseTrusted = true;

            lRetCode = oCompany.Connect();
            oCompany.GetLastError(out temp_int, out temp_string);
            String error = temp_string;

            if (lRetCode != 0)
            {
                if (lRetCode == -107)
                {
                    MessageBox.Show("Nombre de usuario o clave de acceso incorrectos");
                }
                if (lRetCode != 0)
                {
                    oCompany.GetLastError(out temp_int, out temp_string);
                    MessageBox.Show(temp_string);
                }
                Application.Exit();
            }
        }

      
        private void UPDATERETENCION_Load(object sender, EventArgs e)
        {
          CONECTARSENVIAR();
          UPDATESN();
            if (oCompany.Connected)
            {
                oCompany.Disconnect();
            }
            Application.Exit();
        }


    }
}