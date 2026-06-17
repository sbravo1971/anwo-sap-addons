
using System;
using System.Windows.Forms;
using System.Text;
using System.Drawing;
using System.IO;

using Microsoft.VisualBasic;
using System.Collections;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Drawing.Printing;
using System.Data;
using System.Timers;

using System.Threading;
using System.Globalization;


//Namespaces necesarios

using System.Data.OleDb;
using System.Collections.Generic;
using System.Threading;
using System.Diagnostics;
using SolicitudPedido64;
using System.Xml;
using SAPbouiCOM;





class AddingMenuItems
{
    #region variables publicas
    //Publicas
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.Documents oDocumento;
    public SAPbobsCOM.StockTransfer Document;
    private bool _updated = false;
    private SAPbouiCOM.Matrix oMatrix;
    public SAPbobsCOM.Items OITM;
    private SAPbouiCOM.UserDataSources uds;
    public SAPbobsCOM.GeneralDataCollection oDocLinesCollection;
    public SAPbobsCOM.GeneralData oDocLineGeneralData;
    public SAPbobsCOM.CompanyService oCompService;
    public SAPbobsCOM.GeneralService oDocGeneralService;
    public SAPbobsCOM.GeneralData oDocGeneralData;
    private SAPbouiCOM.PictureBox oPictureBox = null;
    public SAPbobsCOM.GeneralDataParams oGenralParameter;
    public string imagendepantalla = null;
    private SAPbouiCOM.CheckBox oCheckBox = null;
    private SAPbouiCOM.Button oBoton = null;
    public System.Windows.Forms.PrintDialog PrintDialog1 = null;
    public string cflUID4 = null, cflUID22 = null;
    public string codTabla2 = null, codTabla4 = null;
    public string FileName = "";
    public string Cuenta = null;
    public string Directorio;
    public string CuentaB = null;
    public int ColorBeige = 0;
    public int ColorVerde = 0;
    public int ColorRojo = 0;
    public int ColorAzul = 0;
    private SAPbouiCOM.OptionBtn oOpB, oOpBT, oOpBE, oOpBP;
    private SAPbouiCOM.OptionBtn oOpC, oOpCF, oOpCP;
    public string NroInterno = null;
    #endregion
    [DllImport("user32.dll")]
    //  [DllImport("user64.dll")]
    #region variables privadas
    private static extern IntPtr GetForegroundWindow();
    //Privadas
  //  private SAPbouiCOM.UserDataSources uds;
    private SAPbouiCOM.ProgressBar oProgBar;
    private SAPbouiCOM.Application SBO_Application;


    private SAPbouiCOM.Form oForm, oForm2, oFormTrans, oFormTrans2;
    private SAPbouiCOM.Item oItem = null;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.EditTextColumn EdiColGrid = null;
    private SAPbobsCOM.Recordset rss, rss1 = null;
    private SAPbouiCOM.StaticText stati = null;


    private SAPbouiCOM.Cell oCell;

    private SAPbouiCOM.ComboBox oComboBox = null;

    private SAPbouiCOM.Column oColumn = null;
    private SAPbouiCOM.Columns oColumns;
    private SAPbouiCOM.Grid oGrid;
    private SAPbouiCOM.Grid oGrid1;

    private SAPbouiCOM.Grid oGridpr;
    private SAPbouiCOM.GridColumn oGridColumn;

    private SAPbouiCOM.ButtonCombo BC;
    private SAPbouiCOM.EditText oEdit = null;

    private SAPbouiCOM.PictureBox oPic = null;
    public string EXT;
   
    public string SQL = null;
    private string exito = null;
    public string valor = null;
    public string valord = null;
    public string valoro = null;
    public string valorFMR = null;
    public string valorC = null;
    public string valorFE = null;
    public string valorPE = null;
    public string valorP = null;
    public string UsuarioC = null;
    public string UsuarioN = null;
    public string strimagen = null;


   
    public string Opcion = null;
    public int NroSolicitud = 0;
    public string FechaI = null;
    public string FechaF = null;
    public string UserID = null;
    public string User_Cod = null;
    public string NombreSAPU = null;


    //   private SAPbouiCOM.iu

    public System.Timers.Timer aTimer = new System.Timers.Timer();
    public System.Timers.Timer aTimer_RD = new System.Timers.Timer();
    #endregion






    private void Disconnect()
    {

        if (oCompany.Connected)
        {
            oCompany.Disconnect();
        }
    }



    private void SetApplication()
    {
        SAPbouiCOM.SboGuiApi SboGuiApi;
        string sConnectionString;
        SboGuiApi = new SAPbouiCOM.SboGuiApi();
        sConnectionString = Environment.GetCommandLineArgs().GetValue(1).ToString();
        SboGuiApi.Connect(sConnectionString);
        SBO_Application = SboGuiApi.GetApplication(-1);
    }

    private bool Conectar()
    {
        try
        {
            SetApplication();
            oCompany = new SAPbobsCOM.Company();
            oCompany = (SAPbobsCOM.Company)SBO_Application.Company.GetDICompany();
            return true;
        }
        catch (Exception ex)
        {
            //   SBO_Application.MessageBox(ex + "Ocurrió una falla al conectar DI API, reinicie SAP y vuelva a intentarlo", 1, "Ok", "", "");
            return false;
        }
    }



    #region menuentrada
    private void AddMenuItems()
    {
        SAPbouiCOM.MenuCreationParams oCreationPackage = ((SAPbouiCOM.MenuCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)));
        try
        {
            SAPbouiCOM.MenuItem oMenuItem = SBO_Application.Menus.Item("43540"); // moudles'
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
            oCreationPackage.UniqueID = "Mnu_Solicitud";
            oCreationPackage.String = "Abastecimiento ANWO";
            oCreationPackage.Enabled = true;
            oCreationPackage.Position = oMenuItem.SubMenus.Count + 1;
            SAPbouiCOM.Menus oMenus = oMenuItem.SubMenus;
            oMenus.AddEx(oCreationPackage);
            oMenuItem = SBO_Application.Menus.Item("Mnu_Solicitud");
            oMenus = oMenuItem.SubMenus;
            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
            oCreationPackage.UniqueID = "Abastecimiento";
            oCreationPackage.String = "Solicitud de Abastecimiento Sucursal";
            oMenus.AddEx(oCreationPackage);
        }
        catch (Exception ex)
        {
            //     SBO_Application.MessageBox(ex + "Add.on Cargado con exito", 1, "Ok", "", "");
        }

    }



    #endregion
    #region llamada al formulario

    private void AddFormXMLAdicional(ref string formulario)
    {
        if (formulario == "Transferencia.xml")
        {
            if (oFormTrans2 != null)
            {
                oFormTrans2.Close();
                string Path = System.Windows.Forms.Application.StartupPath;
                //      Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
                string xmlData;
                System.Xml.XmlDocument oXML = null;
                oXML = new System.Xml.XmlDocument();
                //oXML.Load(Path + formulario);
                oXML.Load(Path + "\\" + formulario);
                xmlData = oXML.InnerXml.ToString();
                SAPbouiCOM.FormCreationParams oCreationPackage1 = null;
                oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
                oCreationPackage1.XmlData = xmlData;
                oFormTrans = SBO_Application.Forms.AddEx(oCreationPackage1);
            }
            else
            {

                string Path = System.Windows.Forms.Application.StartupPath;
                //      Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
                string xmlData;
                System.Xml.XmlDocument oXML = null;
                oXML = new System.Xml.XmlDocument();
                //oXML.Load(Path + formulario);
                oXML.Load(Path + "\\" + formulario);
                xmlData = oXML.InnerXml.ToString();
                SAPbouiCOM.FormCreationParams oCreationPackage1 = null;
                oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
                oCreationPackage1.XmlData = xmlData;
                oFormTrans = SBO_Application.Forms.AddEx(oCreationPackage1);
            }

        }






        if (formulario == "Transferencia.xml")
        {
            oFormTrans2 = oFormTrans;
            oFormTrans.Freeze(true);
            try
            {
                oFormTrans.Items.Item("GTrans").Enabled = false;
                oItem = oFormTrans.Items.Item("GTrans");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
/*REINICIADATOS*/
                oGrid.DataTable.ExecuteQuery("EXEC  SPA20_SOLICITUDANDTRANSFERENCIA " + ValoresPublicos.string_SOLICITUDT + "");
                oItem = oFormTrans.Items.Item("GTrans");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                for (int COL = 0; COL < oGrid.Columns.Count; COL++)
                {
                    if (COL == 0)
                    {
                        oGrid.Columns.Item(COL).Width = 75;
                    }


                    if (COL == 1)
                    {
                        oGrid.Columns.Item(COL).Width = 90;
                    }

                    if (COL == 5)
                    {
                        oGrid.Columns.Item(COL).RightJustified = true;
                        EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                        EdiColGrid.TitleObject.Sortable = true;
                        EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                        oGrid.CommonSetting.SeparateLine(3, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                    }
                }

                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                EdiColGrid.LinkedObjectType = "67";
                oGrid.CollapseLevel = 2;
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            }
            catch (Exception ex)
            { oFormTrans.Freeze(false); }
            finally
            { oFormTrans.Freeze(false); }

        }

    }

    private void ClearUnManagedObject()
    {
     //   if (oLinkedButton != null) { Marshal.ReleaseComObject(oLinkedButton); } oLinkedButton = null;
        if (oCheckBox != null) { Marshal.ReleaseComObject(oCheckBox); } oCheckBox = null;
     //   if (oRS != null) { Marshal.ReleaseComObject(oRS); } oRS = null;
     ///   if (oDB_M != null) { Marshal.ReleaseComObject(oDB_M); } oDB_M = null;
      //  if (oDB_1 != null) { Marshal.ReleaseComObject(oDB_1); } oDB_1 = null;
      //  if (oMatrix != null) { Marshal.ReleaseComObject(oMatrix); } oMatrix = null;
      //  if (pMatrix != null) { Marshal.ReleaseComObject(pMatrix); } pMatrix = null;
        if (oComboBox != null) { Marshal.ReleaseComObject(oComboBox); } oComboBox = null;
      //  if (oUDS != null) { Marshal.ReleaseComObject(oUDS); } oUDS = null;
        if (oEditText != null) { Marshal.ReleaseComObject(oEditText); } oEditText = null;
      //  if (oButton != null) { Marshal.ReleaseComObject(oButton); } oButton = null;
     //   if (pForm != null) { Marshal.ReleaseComObject(pForm); } pForm = null;
        if (oForm != null) { Marshal.ReleaseComObject(oForm); } oForm = null;

        System.GC.Collect();
        System.GC.WaitForPendingFinalizers();
    }




    private void AddFormXML(ref string formulario)
    {


        if (formulario == "Solicitud.xml")
        {
            if (oForm2 != null)
            {
                oForm2.Close();
            }


        }






        string Path = System.Windows.Forms.Application.StartupPath;
        string xmlData;
        System.Xml.XmlDocument oXML = null;
        oXML = new System.Xml.XmlDocument();
        oXML.Load(Path + "\\" + formulario);
        xmlData = oXML.InnerXml.ToString();
        SAPbouiCOM.FormCreationParams oCreationPackage1 = null;
        oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
        oCreationPackage1.XmlData = xmlData;
        oForm = SBO_Application.Forms.AddEx(oCreationPackage1);





        if (formulario == "Solicitud.xml")
        {
            try
            {
                oForm.Freeze(true);
                oForm = oForm;
               
                ColorBeige = Color.Beige.R | (Color.Beige.G << 8) | (Color.Beige.B << 16);
                ColorRojo = Color.Red.R | (Color.Red.G << 8) | (Color.Red.B << 16);
                ColorVerde = Color.LimeGreen.R | (Color.LimeGreen.G << 8) | (Color.LimeGreen.B << 16);
                ColorAzul = Color.Azure.R | (Color.Azure.G << 18) | (Color.Azure.B << 16);
                oForm.DataSources.UserDataSources.Add("txtcodigou", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtnombreu", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtsucursa", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("NLINEA", SAPbouiCOM.BoDataType.dt_SHORT_NUMBER, 10);
                oForm.DataSources.UserDataSources.Add("PM", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.UserDataSources.Add("txthora", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 5);
                oForm.DataSources.UserDataSources.Add("txtfecha", SAPbouiCOM.BoDataType.dt_DATE, 20);
                oForm.DataSources.UserDataSources.Add("txtfechai", SAPbouiCOM.BoDataType.dt_DATE, 20);
                oForm.DataSources.UserDataSources.Add("txtfechaf", SAPbouiCOM.BoDataType.dt_DATE, 20);
                oForm.DataSources.UserDataSources.Add("txtlinea", SAPbouiCOM.BoDataType.dt_SHORT_NUMBER, 10);
                oForm.DataSources.UserDataSources.Add("txtqty", SAPbouiCOM.BoDataType.dt_SHORT_NUMBER, 10);
                oForm.DataSources.UserDataSources.Add("TXTQTYS", SAPbouiCOM.BoDataType.dt_SHORT_NUMBER, 10);
                oForm.DataSources.UserDataSources.Add("txtitemcod", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 50);
                oForm.DataSources.UserDataSources.Add("TXTITEM", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 50);
                oForm.DataSources.UserDataSources.Add("txtitemna", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("TXTNOMBRE", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtserie", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                oForm.DataSources.UserDataSources.Add("txtudm", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txttexto", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("PRFam", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 254);
                oForm.DataSources.UserDataSources.Add("PRCost", SAPbouiCOM.BoDataType.dt_MEASURE, 10);
                oForm.DataSources.UserDataSources.Add("TXTDOCNUM", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                oForm.DataSources.UserDataSources.Add("OpBtnDS", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.UserDataSources.Add("Localidad", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("Bodegades", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("BodegaTo", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("BodegaSol", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("BodegaFrom", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("Cliente", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtnumero", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtuserc", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtusern", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("txtglosam", SAPbouiCOM.BoDataType.dt_LONG_TEXT, 254);
                oForm.DataSources.UserDataSources.Add("txtglosa", SAPbouiCOM.BoDataType.dt_LONG_TEXT, 254);
                oForm.DataSources.UserDataSources.Add("NROSOLTRA", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                oForm.DataSources.UserDataSources.Add("OpBtnDC", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.UserDataSources.Add("CBESPECIAL", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.UserDataSources.Add("CBTRAS", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.UserDataSources.Add("CBCAMBIO", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);

                CARGARESTRUCTURADEGDOCL();
                CARGADATOSINICIALES();
                



                 oItem = oForm.Items.Item("Todas");
                 oOpB = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                 oOpB.DataBind.SetBound(true, "", "OpBtnDS");

                 oItem = oForm.Items.Item("Pendiente");
                 oOpB = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                 oOpB.GroupWith("Todas");

                 oItem = oForm.Items.Item("Enviadas");
                 oOpB = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                 oOpB.GroupWith("Todas");


                 oItem = oForm.Items.Item("OB_PEDIDO");
                 oOpC = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                 oOpC.DataBind.SetBound(true, "", "OpBtnDC");

                 oItem = oForm.Items.Item("OB_FACTURA");
                 oOpC = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                 oOpC.GroupWith("OB_PEDIDO");


                 oItem = oForm.Items.Item("CBESPECIAL");
                 oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
                 oCheckBox.DataBind.SetBound(true, "", "CBESPECIAL");
                 oCheckBox.ValOff = "N";
                 oCheckBox.ValOn = "Y";

                 oItem = oForm.Items.Item("CBTRAS");
                 oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
                 oCheckBox.DataBind.SetBound(true, "", "CBTRAS");
                 oCheckBox.ValOff = "N";
                 oCheckBox.ValOn = "Y";



                 oItem = oForm.Items.Item("CBCAMBIO");
                oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
                oCheckBox.DataBind.SetBound(true, "", "CBCAMBIO");
                oCheckBox.ValOff = "N";
                oCheckBox.ValOn = "Y";

                oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx = "Y";


                oItem = oForm.Items.Item("PM");
                oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
                oCheckBox.DataBind.SetBound(true, "", "PM");
                oCheckBox.ValOff = "N";
                oCheckBox.ValOn = "Y";



                SAPbouiCOM.ChooseFromListCollection cflCollection = oForm.ChooseFromLists;
                SAPbouiCOM.ChooseFromListCreationParams cflParams = (SAPbouiCOM.ChooseFromListCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                cflParams.MultiSelection = false;

                cflParams.ObjectType = "4";
                cflParams.UniqueID = "txtitemcod";
                SAPbouiCOM.ChooseFromList prod = cflCollection.Add(cflParams);

                SAPbouiCOM.Conditions oConditions1 = prod.GetConditions();

                SAPbouiCOM.Condition oCond1 = oConditions1.Add();
                oCond1.Alias = "FrozenFor";
                oCond1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCond1.CondVal = "N";
                oCond1.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;
                oCond1 = oConditions1.Add();
                oCond1.Alias = "QryGroup31";
                oCond1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCond1.CondVal = "Y";
                oCond1.Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
                oCond1 = oConditions1.Add();
                oCond1.Alias = "QryGroup32";
                oCond1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCond1.CondVal = "Y";


                prod.SetConditions(oConditions1);

                oForm.Items.Item("txtitemcod").Enabled = true;
                oItem = oForm.Items.Item("txtitemcod");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtitemcod");
                oEditText.ChooseFromListUID = "txtitemcod";
                oEditText.ChooseFromListAlias = "ItemCode";






                SAPbouiCOM.ChooseFromListCollection COLECCIONITEMCODE = oForm.ChooseFromLists;
                SAPbouiCOM.ChooseFromListCreationParams PARAMETROITEMCODE = (SAPbouiCOM.ChooseFromListCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                PARAMETROITEMCODE.MultiSelection = false;

                PARAMETROITEMCODE.ObjectType = "4";
                PARAMETROITEMCODE.UniqueID = "TXTITEM";
                SAPbouiCOM.ChooseFromList PRODUCTO = COLECCIONITEMCODE.Add(PARAMETROITEMCODE);

                SAPbouiCOM.Conditions CONDICIONESITEMCODE = PRODUCTO.GetConditions();
                SAPbouiCOM.Condition CONDICIONITEMCODE = CONDICIONESITEMCODE.Add();
                CONDICIONITEMCODE.Alias = "FrozenFor";
                CONDICIONITEMCODE.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                CONDICIONITEMCODE.CondVal = "N";
                CONDICIONITEMCODE.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;
                CONDICIONITEMCODE = CONDICIONESITEMCODE.Add();
                CONDICIONITEMCODE.Alias = "QryGroup31";
                CONDICIONITEMCODE.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                CONDICIONITEMCODE.CondVal = "Y";
                CONDICIONITEMCODE.Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
                CONDICIONITEMCODE = CONDICIONESITEMCODE.Add();
                CONDICIONITEMCODE.Alias = "QryGroup32";
                CONDICIONITEMCODE.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                CONDICIONITEMCODE.CondVal = "Y";


                PRODUCTO.SetConditions(CONDICIONESITEMCODE);




                oForm.Items.Item("TXTITEM").FontSize = 18;
                oItem = oForm.Items.Item("TXTITEM");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "TXTITEM");
                oEditText.ChooseFromListUID = "TXTITEM";
                oEditText.ChooseFromListAlias = "ItemCode";

                oItem = oForm.Items.Item("NLINEA");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "NLINEA");



                oItem = oForm.Items.Item("txtnumero");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtnumero");

                oItem = oForm.Items.Item("txtuserc");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtuserc");

                oItem = oForm.Items.Item("txtusern");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtusern");

                oItem = oForm.Items.Item("txttexto");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txttexto");

                oItem = oForm.Items.Item("txtglosam");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtglosam");

                oItem = oForm.Items.Item("txtglosa");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtglosa");

                oItem = oForm.Items.Item("TXTDOCNUM");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "TXTDOCNUM");


          /*      oItem = oForm.Items.Item("txtserie");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtserie");

   

                oItem = oForm.Items.Item("txtudm");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtudm");

                */

                oItem = oForm.Items.Item("txtitemna");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtitemna");

                oForm.Items.Item("TXTNOMBRE").FontSize = 18;
                oItem = oForm.Items.Item("TXTNOMBRE");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "TXTNOMBRE");
                oForm.Items.Item("txtqty").Enabled = true;
                oItem = oForm.Items.Item("txtqty");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtqty");

                oForm.Items.Item("TXTQTYS").FontSize = 24;
                oItem = oForm.Items.Item("TXTQTYS");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "TXTQTYS");


                oItem = oForm.Items.Item("txtfecha");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtfecha");

                oItem = oForm.Items.Item("txtfechai");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtfechai");


                oItem = oForm.Items.Item("txtfechaf");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtfechaf");


                oItem = oForm.Items.Item("txthora");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txthora");

                try
                {

                    cflParams.MultiSelection = false;
                    cflParams.ObjectType = "12";
                    cflParams.UniqueID = "txtuserc";
                    SAPbouiCOM.ChooseFromList cfl = cflCollection.Add(cflParams);
                    SAPbouiCOM.Conditions oConditions = cfl.GetConditions();
                    SAPbouiCOM.Condition oCond = oConditions.Add();
                    oCond.Alias = "Locked";
                    oCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    oCond.CondVal = "N";
                    oCond.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;
                    oCond = oConditions.Add();
                    oCond.Alias = "U_NAME";
                    oCond.Operation = SAPbouiCOM.BoConditionOperation.co_NOT_EQUAL;
                    oCond.CondVal = "B1i";
                    oCond.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;
                    oCond = oConditions.Add();
                    oCond.Alias = "U_NAME";
                    oCond.Operation = SAPbouiCOM.BoConditionOperation.co_NOT_NULL;
                    cfl.SetConditions(oConditions);

                }
                catch (Exception ex)
                { }

              

                oItem = oForm.Items.Item("txtuserc");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtuserc");
                oEditText.ChooseFromListUID = "txtuserc";
                oEditText.ChooseFromListAlias = "userid";


                oItem = oForm.Items.Item("txtcodigou");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtcodigou");



                oItem = oForm.Items.Item("txtnombreu");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtnombreu");


                oItem = oForm.Items.Item("txtsucursa");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.DataBind.SetBound(true, "", "txtsucursa");

                oForm.DataSources.UserDataSources.Item("txtcodigou").ValueEx = UsuarioC;
                oForm.DataSources.UserDataSources.Item("txtnombreu").ValueEx = UsuarioN;

                AsignarRecordset();
                SQL = "EXEC SPA20_USUARIOSSUCURSAL '" + oForm.DataSources.UserDataSources.Item("txtcodigou").ValueEx + "'";
               
                rss.DoQuery(SQL);
                if (!rss.EoF)
                {

                    oForm.DataSources.UserDataSources.Item("txtsucursa").ValueEx = Convert.ToString(rss.Fields.Item("Sucursal").Value);
                    oForm.DataSources.UserDataSources.Item("BodegaTo").ValueEx = Convert.ToString(rss.Fields.Item("BodegaTo").Value);
                    oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx = Convert.ToString(rss.Fields.Item("BodegaSol").Value);
                    oForm.DataSources.UserDataSources.Item("BodegaFrom").ValueEx = Convert.ToString(rss.Fields.Item("BodegaFrom").Value);
                    oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx = Convert.ToString(rss.Fields.Item("Destino").Value);
                    oForm.DataSources.UserDataSources.Item("Localidad").ValueEx = Convert.ToString(rss.Fields.Item("Localidad").Value);
                    oForm.DataSources.UserDataSources.Item("Cliente").ValueEx = Convert.ToString(rss.Fields.Item("Cliente").Value);
               
                    bool bsucursal = string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("txtsucursa").ValueEx);
                    if (bsucursal)
                    {
                        SBO_Application.MessageBox("No existe una sucursal asignada al usuario, no podra continuar con la solicitud", 1, "btnaceptar", "", "");
                          oForm.Items.Item("btncrearl").Visible = false;
                    //    oForm.Items.Item("btnupdate").Visible = false;
                        oForm.Items.Item("btngenerar").Visible = false;
                        oForm.Items.Item("btnejecuta").Visible = false;
                        oForm.Items.Item("btnlimpiar").Visible = false;
                //        oForm.Items.Item("btnexport").Visible = false;
                        oForm.Items.Item("btnaceptar").Visible = false;
                        oForm.Items.Item("btnmensaje").Visible = false;
                        return;
                    }
                    else
                    {
                          oForm.Items.Item("btncrearl").Visible = true;
                  //      oForm.Items.Item("btnupdate").Visible = true;
                        oForm.Items.Item("btngenerar").Visible = true;
                        oForm.Items.Item("btnejecuta").Visible = true;
                        oForm.Items.Item("btnlimpiar").Visible = true;
                   //     oForm.Items.Item("btnexport").Visible = true;
                        oForm.Items.Item("btnaceptar").Visible = true;
                        oForm.Items.Item("btnmensaje").Visible = true;
                    }
                }
                CerrarRecordSet();
               

                DateTime FechaP = DateTime.Now;
                try
                {
                    string Fecha = string.Format("{0:yyyyMMdd}", FechaP);

                    oForm.DataSources.UserDataSources.Item("txtfecha").ValueEx = string.Format("{0:yyyyMMdd}", DateTime.Now);
                    oForm.DataSources.UserDataSources.Item("txtfechai").ValueEx = string.Format("{0:yyyyMMdd}", DateTime.Now);
                    oForm.DataSources.UserDataSources.Item("txtfechaf").ValueEx = string.Format("{0:yyyyMMdd}", DateTime.Now);
                  
                }
                catch (Exception ex)
                {


                }

                try
                {
                    DateTime dt = new DateTime();
                    oForm.DataSources.UserDataSources.Item("txthora").Value = String.Format("{0:t}", Convert.ToDateTime(DateTime.Now.Hour.ToString() + ":" + DateTime.Now.Minute.ToString()));

                }
                catch (Exception ex)

                { }

                CargaInicial();
                oForm.Items.Item("txttexto").Visible = false;
                oForm.Visible = true;
            

            }

            catch (Exception ex)
            {
                oForm.Freeze(false);
                
            }
            finally
            {
               
                oForm.Freeze(false);
                oForm.PaneLevel = 1;
                oItem = oForm.Items.Item("Todas");
                oOpB = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                oOpB.Selected = true;
                oOpB.ValOff = "N";
                oOpB.ValOn = "Y";


               

               
            }
        }

    }
    #endregion


    private void SetFilters()
    {
        oFilters = new SAPbouiCOM.EventFilters();
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MENU_CLICK);
        oFilter.AddEx("Solicitud");


        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED);
        oFilter.AddEx("Solicitud");
        oFilter.AddEx("Transferencia");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_COLLAPSE_PRESSED);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("Solicitud");
        oFilter.AddEx("Transferencia");

       
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_COMBO_SELECT);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
        oFilter.AddEx("Solicitud");
        oFilter.AddEx("Transferencia");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("Solicitud");
        oFilter.AddEx("Transferencia");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_LOST_FOCUS);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_GOT_FOCUS);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_KEY_DOWN);
        oFilter.AddEx("Solicitud");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED);
        oFilter.AddEx("Solicitud");
        SBO_Application.SetFilter(oFilters);

    }

    private void Application_FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
    {
        BubbleEvent = true;
        if (BusinessObjectInfo.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE
            && BusinessObjectInfo.ActionSuccess && !BusinessObjectInfo.BeforeAction)
        {
            //Do your update
            _updated = true;
        }
    }



    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == false))
        {
            //SBO_Application.Menus.Item("1293").Enabled = true;
            oForm.EnableMenu("1293", true);
   

        }


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST) & (pVal.ItemUID == "Usuario") & (pVal.BeforeAction == true))
        {
            oItem = oForm.Items.Item("txtglosam");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.Active = true;

        }



        if (pVal.FormTypeEx == "Solicitud" &  pVal.ItemUID == "TXTDOCNUM" & pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &
         pVal.BeforeAction)
        {
            switch (pVal.CharPressed)
            {
                case 8:   //BCKSPC
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 9:   //TAB
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 13:  //Enter
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;

            }

            if (!char.IsLetterOrDigit(char.ConvertFromUtf32(pVal.CharPressed), 0))
                BubbleEvent = false;
        }


        if (pVal.FormTypeEx == "Solicitud" && ValoresPublicos.bool_CAMBIARCELDA && pVal.ItemUID == "TXTDOCNUM" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &&
    !pVal.BeforeAction)
        {
            ValoresPublicos.bool_CAMBIARCELDA = false;
            oItem = oForm.Items.Item("txtglosa");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.Active = true;
            oForm.Items.Item("BTNBUSCAR").Click();
        }


        if (pVal.FormTypeEx == "Solicitud" & pVal.ItemUID == "NLINEA" & pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &
         pVal.BeforeAction)
        {
            switch (pVal.CharPressed)
            {
                case 8:   //BCKSPC
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                 
                    return;
                case 9:   //TAB
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 13:  //Enter
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
               
            }

            if (!char.IsLetterOrDigit(char.ConvertFromUtf32(pVal.CharPressed), 0))
                BubbleEvent = false;
        }

        if (pVal.FormTypeEx == "Solicitud" && ValoresPublicos.bool_CAMBIARCELDA && pVal.ItemUID == "NLINEA" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &&
       !pVal.BeforeAction)
        {
            oItem = oForm.Items.Item("txtglosa");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.Active = true;

            oForm.Items.Item("BTNADDGR").Click();
        }




        if (pVal.FormTypeEx == "Solicitud" & pVal.ColUID == "SOLICITADA" & pVal.ItemUID == "GDet" & pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &
          pVal.BeforeAction)
        {
           ValoresPublicos.bool_CAMBIARCELDA = false;

           oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            switch (pVal.CharPressed)
            {
                case 8:   //BCKSPC
                    ValoresPublicos.bool_CAMBIARCELDA = false;
                    return;
                case 9:   //TAB
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 13:  //Enter
                    ValoresPublicos.bool_CAMBIARCELDA = false;
                    return;
                case 35:  //End
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 36:  //Home, Canc
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 37:  //Right arrow
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 38:  //Up arrow
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 39:  //Left arrow
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 40:  //Down arrow
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 45:  //Down arrow
                    ValoresPublicos.bool_CAMBIARCELDA = true;
                    return;
                case 46:  //.
                    ValoresPublicos.bool_CAMBIARCELDA = false;
                    return;
                case 44:  //,
                    ValoresPublicos.bool_CAMBIARCELDA = false;
                    return;
            }

            if (!char.IsLetterOrDigit(char.ConvertFromUtf32(pVal.CharPressed), 0))
                BubbleEvent = false;
        }


        if (pVal.ItemUID == "G_SOLH" && pVal.FormMode != 0 && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
        {
            int SelectedRow = pVal.Row;

            oItem = oForm.Items.Item("G_SOLH");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
          
        }
        

        if (pVal.FormTypeEx == "Solicitud" &&  pVal.ItemUID == "G_DOCL" && pVal.FormMode != 0 && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
        {
            ValoresPublicos.VALORGRILLA = pVal.ItemUID;
            ValoresPublicos.NELIMINA = pVal.Row;
        }

        if (pVal.FormTypeEx == "Solicitud" && pVal.ItemUID == "GSOLH" && pVal.FormMode != 0 && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
        {
            ValoresPublicos.VALORGRILLA = pVal.ItemUID;
            ValoresPublicos.NELIMINA = pVal.Row;
        }

        if (pVal.FormTypeEx == "Solicitud" && pVal.ItemUID == "GDet" && pVal.FormMode != 0 && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
        {
            ValoresPublicos.VALORGRILLA = pVal.ItemUID;
            ValoresPublicos.NELIMINA = pVal.Row;
        }


        if (pVal.FormTypeEx == "Solicitud" && ValoresPublicos.bool_CAMBIARCELDA == true && pVal.ItemUID == "GDet" && pVal.ColUID == "SOLICITADA" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &&
         !pVal.BeforeAction)
        {
            if (ValoresPublicos.bool_CAMBIARCELDA)
            {
                oItem = oForm.Items.Item("GDet");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                bool bValor = string.IsNullOrEmpty(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(pVal.Row).Value));
                bool bmin = string.IsNullOrEmpty(Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(pVal.Row).Value));


                if (string.IsNullOrEmpty(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(pVal.Row).Value)))
                {
                    oGrid.DataTable.Columns.Item(5).Cells.Item(pVal.Row).Value = "0";
                }

                if ((Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(pVal.Row).Value).Replace(".", ",")) > Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(pVal.Row).Value).Replace(".", ",")))
                     && Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(pVal.Row).Value) == "PEDIDO SUGERIDO")
                {
                    SBO_Application.MessageBox("La cantidad a solicitar no puede ser mayor a la recomendada ", 1, "Ok", "", "");
                    oGrid.DataTable.Columns.Item(5).Cells.Item(pVal.Row).Value = oGrid.DataTable.Columns.Item(6).Cells.Item(pVal.Row).Value;
                    return;
                }
                else
                {
                    if (oGrid.Rows.Count > pVal.Row + 1)
                    {
                        oGrid.Columns.Item(5).Click(pVal.Row + 1, false, 0);
                    }
                }
            }
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "PM") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.Before_Action == false))
        {

            if (oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx != "")
            {
                oItem = oForm.Items.Item("PM");
                oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));

                if (oCheckBox.Checked == true)
                {
                    oForm.Items.Item("btnejecuta").Enabled = false;
                }
                else
                { oForm.Items.Item("btnejecuta").Enabled = true; }
            }
        }


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "BTNLE") & (pVal.BeforeAction == true))
        {
            try
            {
                oForm.Freeze(true);
                if (string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("TXTQTYS").Value))
                {
                    SBO_Application.MessageBox("La cantidad a solicitar debe ser valida ", 1, "Ok", "", "");
                }
                else
                {
                    if (Convert.ToDouble(oForm.DataSources.UserDataSources.Item("TXTQTYS").Value) <= Convert.ToDouble(ValoresPublicos.PROMEDIOPERMITIDO))
                    {
                        oItem = oForm.Items.Item("GSOLH");
                        oGrid1 = (SAPbouiCOM.Grid)oItem.Specific;
                        oGrid1.DataTable.Rows.Add();
                        int ir = oGrid1.Rows.Count - 1;
                        oGrid1.DataTable.Columns.Item(0).Cells.Item(ir).Value = "Y";
                        oGrid1.DataTable.Columns.Item(1).Cells.Item(ir).Value = oGrid1.Rows.Count;
                        oGrid1.DataTable.Columns.Item(2).Cells.Item(ir).Value = oForm.DataSources.UserDataSources.Item("TXTITEM").Value;
                        oGrid1.DataTable.Columns.Item(3).Cells.Item(ir).Value = oForm.DataSources.UserDataSources.Item("TXTNOMBRE").Value;
                        oGrid1.DataTable.Columns.Item(4).Cells.Item(ir).Value = oForm.DataSources.UserDataSources.Item("TXTQTYS").Value;
                        oGrid1.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                        oGrid1.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                        oForm.DataSources.UserDataSources.Item("TXTITEM").Value = null;
                        oForm.DataSources.UserDataSources.Item("TXTNOMBRE").Value = null;
                        oForm.DataSources.UserDataSources.Item("TXTQTYS").Value = null;
                        ValoresPublicos.PROMEDIOPERMITIDO = 0;
                    }
                    else
                    {
                        SBO_Application.MessageBox("La cantidad a solicitar no puede ser mayor a la recomendada ", 1, "Ok", "", "");
                        oForm.DataSources.UserDataSources.Item("TXTQTYS").ValueEx = ValoresPublicos.PROMEDIOPERMITIDO.ToString();
                        oItem = oForm.Items.Item("TXTQTYS");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        oEditText.Active = true;
                    }
                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }

            finally
            {
                oForm.Freeze(false);
            }
        }


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "BTNCARGAG") & (pVal.BeforeAction == true))
        {
            try
            {
                oForm.Freeze(true);
                oItem = oForm.Items.Item("G_DOCL");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                if (oGrid.DataTable.IsEmpty)
                {
                }
                else
                {
                    for (int COL = 0; COL < oGrid.Rows.Count; COL++)
                    {
                        oItem = oForm.Items.Item("GSOLH");
                        oGrid1 = (SAPbouiCOM.Grid)oItem.Specific;
                        oGrid1.DataTable.Rows.Add();
                        int ir = oGrid1.Rows.Count - 1;
                        oGrid1.DataTable.Columns.Item(0).Cells.Item(ir).Value = "Y";
                        oGrid1.DataTable.Columns.Item(1).Cells.Item(ir).Value = oGrid1.Rows.Count;
                        oGrid1.DataTable.Columns.Item(2).Cells.Item(ir).Value = oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value;
                        oGrid1.DataTable.Columns.Item(3).Cells.Item(ir).Value = oGrid.DataTable.Columns.Item(3).Cells.Item(COL).Value;
                        oGrid1.DataTable.Columns.Item(4).Cells.Item(ir).Value = oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value;
                    }
                    oGrid1.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                    oGrid1.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                    LimpiaG_DOCL();
                    LimpiaGDOC();
                    CARGARESTRUCTURADEGDOCLCT();
                    oForm.DataSources.UserDataSources.Item("NLINEA").Value = null;
                    oForm.DataSources.UserDataSources.Item("TXTDOCNUM").Value = null;
                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }

            finally
            { oForm.Freeze(false); 
            }
        }





        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btnejecuta") & (pVal.BeforeAction == true))
        {
            oForm.Items.Item("txttexto").Visible = true;
            oForm.DataSources.UserDataSources.Item("txttexto").ValueEx = "abastecimiento de sucursal " + oForm.DataSources.UserDataSources.Item("Localidad").ValueEx;
            oForm.Items.Item("txttexto").ForeColor = ColorRojo;
            oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx = null;
            CargaGGdetActPedido();
            oForm.Items.Item("txttexto").Visible = false;
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btnaceptar") & (pVal.BeforeAction == true))
        {

            Opcion = null;
            oItem = oForm.Items.Item("Todas");
            oOpBT = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
      //      bool SeleccionT = oOpBT.Selected;

            oItem = oForm.Items.Item("Pendiente");
            oOpBP = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
       //     bool SeleccionP = oOpBP.Selected;

            oItem = oForm.Items.Item("Enviadas");
            oOpBE = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
     //       bool SeleccionE = oOpBE.Selected;

            if (oOpBT.Selected)
            {
                Opcion = "Todas";
            }

            if (oOpBP.Selected)
            {
                Opcion = "Procesado";
            }

            if (oOpBE.Selected)
            {
                Opcion = "Enviado";
            }


            try
            {
                oForm.Freeze(true);
                CARGARGRILLAAJUSTES();
                LimpiaGDet();

            }
            catch (Exception ex)
            { oForm.Freeze(false); }

            finally
            { oForm.Freeze(false); }

        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "BTNBUSCAR") & (pVal.BeforeAction == true))
        {
            LimpiaG_DOCL();
          //  LimpiaGSOLH();
            LimpiaGDOC();
            CARGARESTRUCTURADEGDOCLCT();
            oItem = oForm.Items.Item("TXTDOCNUM");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.Active = true;

            Opcion = null;
            oItem = oForm.Items.Item("OB_PEDIDO");
            oOpCP = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
            //      bool BOOLPEDIDO = oOpCP.Selected;

            oItem = oForm.Items.Item("OB_FACTURA");
            oOpCF = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
            //       bool BOOLFACTURA = oOpCF.Selected;

            try
            {
                oForm.Freeze(true);

                if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("TXTDOCNUM").ValueEx))
                { }
                else
                {
                    oForm.Items.Item("G_DOC").Enabled = false;
                    oItem = oForm.Items.Item("G_DOC");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    if (oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx == "Y")
                    {
                        if (oOpCP.Selected)
                        {
                            oGrid.DataTable.ExecuteQuery("EXEC SPA20_BUSCARPEDIDODOCNUMSOLICITA " + oForm.DataSources.UserDataSources.Item("TXTDOCNUM").ValueEx + ",'" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "'");
                        }

                        if (oOpCF.Selected)
                        {
                            oGrid.DataTable.ExecuteQuery("EXEC SPA20_BUSCARFACTURADOCNUMSOLICITA " + oForm.DataSources.UserDataSources.Item("TXTDOCNUM").ValueEx + ",'" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "'");
                        }
                    }
                    if (oForm.DataSources.UserDataSources.Item("CBCAMBIO").ValueEx == "Y")
                    {
                        oGrid.DataTable.ExecuteQuery("EXEC SPA20_BUSCARFACTURADOCNUMSOLICITASOLOCAMBIO " + oForm.DataSources.UserDataSources.Item("TXTDOCNUM").ValueEx + "");
                    }

                    if (oForm.DataSources.UserDataSources.Item("CBTRAS").ValueEx == "Y")
                    {
                        string sssss = "EXEC SPA20_BUSCARSOLICITUDOCNUMSOLICITA " + oForm.DataSources.UserDataSources.Item("TXTDOCNUM").ValueEx + ",'" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "'";
                        oGrid.DataTable.ExecuteQuery("EXEC SPA20_BUSCARSOLICITUDOCNUMSOLICITA " + oForm.DataSources.UserDataSources.Item("TXTDOCNUM").ValueEx + ",'" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "'");
                    }
                    if (oGrid.DataTable.IsEmpty)
                    {
                        SBO_Application.MessageBox(" Problemas con los Datos ingresados ", 1, "Ok", "", "");
                        return;
                    }
                    else
                    {
                        oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                    }
                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }

            finally
            { oForm.Freeze(false); }
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btnmensaje") & (pVal.BeforeAction == true))
        {
            SAPbobsCOM.Messages oMensajes = ((SAPbobsCOM.Messages)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oMessages)));
            oMensajes.Priority = SAPbobsCOM.BoMsgPriorities.pr_High;
            oMensajes.MessageText = oForm.DataSources.UserDataSources.Item("txtglosam").ValueEx;
            oMensajes.Subject = "Solicitud de reposición enviada";
            oMensajes.Recipients.Add();
            oMensajes.Recipients.SetCurrentLine(0);
            oMensajes.Recipients.UserCode = oForm.DataSources.UserDataSources.Item("txtuserc").ValueEx;
            oMensajes.Recipients.NameTo = oForm.DataSources.UserDataSources.Item("txtuserc").ValueEx;
            oMensajes.Recipients.SendInternal = SAPbobsCOM.BoYesNoEnum.tYES;
            int iGrabaFA = oMensajes.Add();
            if (iGrabaFA != 0)
            {
                string sError = "";
                oCompany.GetLastError(out iGrabaFA, out sError);
                SAPbouiCOM.BoStatusBarMessageType mt;
                mt = SAPbouiCOM.BoStatusBarMessageType.smt_Error;
                SBO_Application.StatusBar.SetText(sError + " Problema al Enviar btnmensaje", SAPbouiCOM.BoMessageTime.bmt_Short, (SAPbouiCOM.BoStatusBarMessageType)mt);
                return;
            }
            else
            {
                oForm.DataSources.UserDataSources.Item("txtglosam").ValueEx = null;
                oForm.DataSources.UserDataSources.Item("txtuserc").ValueEx = null;
                oForm.DataSources.UserDataSources.Item("txtusern").ValueEx = null;
            }
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST) & (pVal.ItemUID == "txtuserc") & (pVal.BeforeAction == false))
        {
            SAPbouiCOM.IChooseFromListEvent oCFLEvento = null;
            oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
            string sCFL_ID = null;
            sCFL_ID = oCFLEvento.ChooseFromListUID;
            oForm = null;
            oForm = SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.ChooseFromList oCFL = null;
            oCFL = oForm.ChooseFromLists.Item(sCFL_ID);
            if (oCFLEvento.BeforeAction == false)
            {
                SAPbouiCOM.DataTable oDataTable = null;
                oDataTable = oCFLEvento.SelectedObjects;
                UserID = null;
                NombreSAPU = null;
                try
                {
                    UserID = System.Convert.ToString(oDataTable.GetValue(0, 0));
                    oForm.DataSources.UserDataSources.Item("txtuserc").ValueEx = System.Convert.ToString(oDataTable.GetValue(5, 0));
                    oForm.DataSources.UserDataSources.Item("txtusern").ValueEx = System.Convert.ToString(oDataTable.GetValue(6, 0));

                }
                catch (Exception ex)
                {
                }

             
            }


        }
        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST) & (pVal.ItemUID == "txtitemcod") & (pVal.BeforeAction == true))
        {
            oItem = oForm.Items.Item("txtqty");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.Active = true;
        }
        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST) & (pVal.ItemUID == "txtitemcod") & (pVal.BeforeAction == false))
        {
            SAPbouiCOM.IChooseFromListEvent oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
            oForm = SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item(oCFLEvento.ChooseFromListUID);
            if (oCFLEvento.BeforeAction == false)
            {
                SAPbouiCOM.DataTable oDataTable = null;
                oDataTable = oCFLEvento.SelectedObjects;
                try
                {
                    oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx = System.Convert.ToString(oDataTable.GetValue(0, 0));
                    oForm.DataSources.UserDataSources.Item("txtitemna").ValueEx = System.Convert.ToString(oDataTable.GetValue(1, 0));
                    oForm.DataSources.UserDataSources.Item("txtserie").ValueEx = System.Convert.ToString(oDataTable.GetValue(61, 0));
                    oForm.DataSources.UserDataSources.Item("txtudm").ValueEx = System.Convert.ToString(oDataTable.GetValue(223, 0));
                    oForm.DataSources.UserDataSources.Item("PRCost").ValueEx = System.Convert.ToString(oDataTable.GetValue(179, 0));

                    if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("PRCost").ValueEx))
                    { oForm.DataSources.UserDataSources.Item("PRCost").ValueEx = "0"; }

                    if (oForm.DataSources.UserDataSources.Item("txtudm").ValueEx == "")
                    { oForm.DataSources.UserDataSources.Item("txtudm").ValueEx = "UNI"; }

                    if (oForm.DataSources.UserDataSources.Item("txtserie").ValueEx == "Y")
                   { oForm.DataSources.UserDataSources.Item("txtserie").ValueEx = "S"; }

                    if (oForm.DataSources.UserDataSources.Item("txtserie").ValueEx == null)
                   {
                        if (System.Convert.ToString(oDataTable.GetValue(185, 0)) == "Y")
                        { oForm.DataSources.UserDataSources.Item("txtserie").ValueEx = "L"; }
                        else { oForm.DataSources.UserDataSources.Item("txtserie").ValueEx = "N"; }
                    }
                  
                    SAPbobsCOM.ItemGroups IG = ((SAPbobsCOM.ItemGroups)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItemGroups)));
                    IG.GetByKey(Convert.ToInt32(System.Convert.ToString(oDataTable.GetValue(3, 0))));
                    oForm.DataSources.UserDataSources.Item("PRFam").ValueEx = IG.GroupName;
                    if (IG != null) //Liberamos el Recordset haya habido o no excepción
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(IG);
                }
                catch (Exception ex)
                {
                }
            }
        
        
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "BTNADDGR") & (pVal.BeforeAction == true))
        {
            if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("NLINEA").ValueEx))
            { }
            else
            {
                try
                {
                    oForm.Freeze(true);
                    oItem = oForm.Items.Item("G_DOCL");
                    oGrid = (SAPbouiCOM.Grid)oItem.Specific;
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    for (int ROW = 0; ROW < Convert.ToInt32(oForm.DataSources.UserDataSources.Item("NLINEA").ValueEx); ROW++)
                    {

                        oGrid.DataTable.Rows.Add();
                        int i = oGrid.Rows.Count - 1;
                        oGrid.DataTable.Columns.Item(0).Cells.Item(i).Value = "Y";
                        oGrid.DataTable.Columns.Item(1).Cells.Item(i).Value = oGrid.Rows.Count;
                        oGrid.DataTable.Columns.Item(2).Cells.Item(i).Value = "Codigo" + Convert.ToString(i);
                        oGrid.DataTable.Columns.Item(3).Cells.Item(i).Value = "Descripción";
                        oGrid.DataTable.Columns.Item(4).Cells.Item(i).Value = 0;
                    }

                    for (int COL = 0; COL < oGrid.Columns.Count; COL++)
                    {
                        if ((COL == 1))
                        {
                            oGrid.Columns.Item(COL).Editable = false;
                        }
                        else
                        {
                            oGrid.Columns.Item(COL).Editable = true;
                        }
                    }
                }
                catch
                { }
                finally
                { oForm.Freeze(false); }
            }

        }

       

        

        if ((pVal.ColUID == "RowsHeader") & (pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "G_DOC") & (pVal.Before_Action == false))
        {


            if (oDocumento != null) { Marshal.ReleaseComObject(oDocumento); } oDocumento = null;
            if (Document != null) { Marshal.ReleaseComObject(Document); } Document = null;           

            oItem = oForm.Items.Item("OB_PEDIDO");
            oOpCP = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
          
            oItem = oForm.Items.Item("OB_FACTURA");
            oOpCF = ((SAPbouiCOM.OptionBtn)(oItem.Specific));



            oItem = oForm.Items.Item("G_DOC");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            for (int row = 0; row < oGrid.Rows.Count; row++)
            {
                if (oGrid.Rows.IsSelected(row))
                {
                    if (oGrid.GetDataTableRowIndex(pVal.Row) >= 0)
                    {
                        if (oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx == "Y")
                        {
                            if (oOpCP.Selected)
                            {
                                oDocumento = ((SAPbobsCOM.Documents)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)));
                            }
                            if (oOpCF.Selected)
                            {
                                oDocumento = ((SAPbobsCOM.Documents)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices)));
                            }
                        }

                      

                        if (oForm.DataSources.UserDataSources.Item("CBCAMBIO").ValueEx == "Y")
                        {
                            oDocumento = ((SAPbobsCOM.Documents)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices)));
                        }


                        if (oForm.DataSources.UserDataSources.Item("CBTRAS").ValueEx == "Y")
                        {
                            Document = (SAPbobsCOM.StockTransfer)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInventoryTransferRequest);
                            Document.GetByKey(Convert.ToInt32(oGrid.DataTable.Columns.Item(0).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value));
                            try
                            {
                                oForm.Freeze(true);
                                for (int i = 0; i < Document.Lines.Count; i++)
                                {
                                    Document.Lines.SetCurrentLine(i);
                                    oItem = oForm.Items.Item("G_DOCL");
                                    oGrid1 = (SAPbouiCOM.Grid)oItem.Specific;
                                    if (Document.Lines.RemainingOpenQuantity == 0)
                                    { }
                                    else
                                    {
                                        oGrid1.DataTable.Rows.Add();
                                        int ir = oGrid1.Rows.Count - 1;
                                        oGrid1.DataTable.Columns.Item(0).Cells.Item(ir).Value = "Y";
                                        oGrid1.DataTable.Columns.Item(1).Cells.Item(ir).Value = oGrid1.Rows.Count;
                                        oGrid1.DataTable.Columns.Item(2).Cells.Item(ir).Value = Document.Lines.ItemCode;
                                        oGrid1.DataTable.Columns.Item(3).Cells.Item(ir).Value = Document.Lines.ItemDescription;
                                        oGrid1.DataTable.Columns.Item(4).Cells.Item(ir).Value = Document.Lines.RemainingOpenQuantity;
                                    }
                                }
                            }
                            catch
                            { }
                            finally
                            { oForm.Freeze(false); }
                        }
                        else
                        {
                            oDocumento.GetByKey(Convert.ToInt32(oGrid.DataTable.Columns.Item(0).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value));
                            
                            if (oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx == "Y")
                            {
                                if (oOpCP.Selected)
                                { CARGARDOCUMENTOS(); }

                                if ((oOpCF.Selected) && (oDocumento.ReserveInvoice.ToString().Equals("tYES")))
                                { CARGARDOCUMENTOS(); }
                            }

                            if ((oForm.DataSources.UserDataSources.Item("CBCAMBIO").ValueEx == "Y") && (oDocumento.ReserveInvoice.ToString().Equals("tYES")))
                            {
                                { CARGARDOCUMENTOS(); }
                            }
                        }

                    }
                }
            }
            /*
           
              for (int i = 0; i < oOrdenCompras.Lines.Count; i++)
              {
                  oEntradacompras.Lines.SetCurrentLine(i);
                  oEntradacompras.Lines.BaseType = (int)SAPbobsCOM.BoObjectTypes.oPurchaseOrders;
                  oEntradacompras.Lines.BaseLine = oOrdenCompras.Lines.LineNum;
                  oEntradacompras.Lines.BaseEntry = oOrdenCompras.Lines.DocEntry;
                  oEntradacompras.Lines.ItemCode = oOrdenCompras.Lines.ItemCode;
                  oEntradacompras.Lines.Quantity = oOrdenCompras.Lines.Quantity;
                  oEntradacompras.Lines.UnitPrice = oOrdenCompras.Lines.UnitPrice;
                  if (oOrdenCompras.Lines.CostingCode != null)
                  {
                      if (oOrdenCompras.Lines.TaxCode != "IVA")
                      {
                          string destino = oEntradacompras.Lines.UserFields.Fields.Item("U_EXP_DES").Value;
                          switch (destino)
                          {
                              case "PMP":
                                  oEntradacompras.Lines.CostingCode = "PNP1200";
                                  break;
                              case "ATACAMA":
                                  oEntradacompras.Lines.CostingCode = "ATA1200";
                                  break;
                              case "PATAGONIA":
                                  oEntradacompras.Lines.CostingCode = "PAT1200";
                                  break;
                              case "RAPA NUI":
                                  oEntradacompras.Lines.CostingCode = "RAP1200";
                                  break;
                              default:
                                  oEntradacompras.Lines.CostingCode = "STG6300";
                                  break;
                          }
                      }
                      else
                      {
                          oEntradacompras.Lines.CostingCode = oEntradacompras.Lines.CostingCode;
                      }
                  }
              }
             * */
        }

       



        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST) & (pVal.ItemUID == "TXTITEM") & (pVal.BeforeAction == false))
        {
            SAPbouiCOM.IChooseFromListEvent oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
            oForm = SBO_Application.Forms.Item(FormUID);
             SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item(oCFLEvento.ChooseFromListUID);
            if (oCFLEvento.BeforeAction == false)
            {
                SAPbouiCOM.DataTable oDataTable = oCFLEvento.SelectedObjects;
                double Costo = 0;
                try
                {
                    try
                    {
                        Costo = System.Convert.ToDouble(oDataTable.GetValue(179, 0));
                    }
                    catch (Exception ex)
                    {
                        Costo = 0;
                    }

                    SAPbobsCOM.ItemGroups IG = ((SAPbobsCOM.ItemGroups)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItemGroups)));
                    IG.GetByKey(Convert.ToInt32(System.Convert.ToInt32(oDataTable.GetValue(3, 0))));
                    oForm.DataSources.UserDataSources.Item("TXTITEM").ValueEx =  System.Convert.ToString(oDataTable.GetValue(0, 0));
                    oForm.DataSources.UserDataSources.Item("TXTNOMBRE").ValueEx = System.Convert.ToString(oDataTable.GetValue(1, 0));

                    ABRIROITM();
                    OITM.GetByKey(System.Convert.ToString(oDataTable.GetValue(0, 0)));
                    for (var i = 1; i < OITM.WhsInfo.Count; i++)
                    {
                        OITM.WhsInfo.SetCurrentLine(i - 1);
                        if (OITM.WhsInfo.WarehouseCode == ValoresPublicos.VALORBODEGAPPAL)
                        {
                            double STOCKPRODUCTO = OITM.WhsInfo.InStock;


                            if (OITM.WhsInfo.InStock == 0)
                            {
                                SBO_Application.MessageBox("Producto sin unidades en el sistema", 1, "Ok", "", "");
                                return;
                            }
                            else
                            {
                                double RESUKTADO = (STOCKPRODUCTO * ValoresPublicos.MAXIMOPERMITIDO) / 100;
                                ValoresPublicos.PROMEDIOPERMITIDO = (int)Math.Ceiling(Convert.ToDouble(RESUKTADO));
                                oForm.DataSources.UserDataSources.Item("TXTQTYS").ValueEx = ValoresPublicos.PROMEDIOPERMITIDO.ToString();
                                oForm.Items.Item("BTNLE").Enabled = true;
                                oItem = oForm.Items.Item("TXTDOCNUM");
                                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                                oEditText.Active = true;
                            }
                        }
                    }
                    CERRAROITM();
                
                  
                }
                catch (Exception ex)
                { }
            }
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "BT_BORRAX") & (pVal.Before_Action == true))
        {
            LimpiaG_DOCL();
            CARGARESTRUCTURADEGDOCLCT();
            oForm.DataSources.UserDataSources.Item("NLINEA").Value = null;
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btncrearl") & (pVal.Before_Action == true))
        {
            bool EstadoB = oForm.Items.Item("btncrearl").Enabled;
            if (EstadoB)
            {
                if (oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx != "")
                {
                    
                    try
                    {
                        Thread.CurrentThread.CurrentCulture = new CultureInfo("es-CL");
                        Thread.CurrentThread.CurrentCulture.NumberFormat.CurrencyDecimalDigits = 2;
                        Thread.CurrentThread.CurrentCulture.NumberFormat.NumberDecimalSeparator = ".";
                        double Costo = Convert.ToDouble(oForm.DataSources.UserDataSources.Item("PRCost").ValueEx);
                       oItem = oForm.Items.Item("txtfechai");
                       oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                       oEditText.Active = true;
                        AsignarRecordset();

                        SQL = "EXEC SPA20_LINEAPRODUCTOREPOSICIONSUCURSAL  '" + oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx + "'";
                        rss.DoQuery(SQL);

                        if (Convert.ToString(rss.Fields.Item("STOCK").Value) == "0")
                        {
                            SBO_Application.MessageBox("EL stock del CDL no es suficiente para satistacer a la sucursal", 1, "Ok", "", "");
                            return;
                        }
                        else
                        {

                            if (string.IsNullOrEmpty(Convert.ToString(oForm.DataSources.UserDataSources.Item("txtqty").ValueEx)))
                            {
                                oForm.DataSources.UserDataSources.Item("txtqty").ValueEx = "0";
                            }


                            if (Convert.ToDouble(oForm.DataSources.UserDataSources.Item("txtqty").ValueEx) > Convert.ToDouble(rss.Fields.Item("STOCK").Value))
                            {
                                SBO_Application.MessageBox("EL stock del CDL no es suficiente para satistacer a la sucursal", 1, "Ok", "", "");
                                return;
                            }
                           

                            oItem = oForm.Items.Item("PM");
                            oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));

                            if ((oCheckBox.Checked == false) & (oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx == ""))
                            {
                                SBO_Application.MessageBox("Para Grabar la linea de este pedido debe estar seleccionada la opción de Pedido manual", 1, "Ok", "", "");
                                return;
                            }
                            oCompService = oCompany.GetCompanyService();
                            oCompany.StartTransaction();
                            oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PEDIDO");

                            if (oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx == "")
                            {
                                oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                oDocGeneralData.SetProperty("U_FI", System.DateTime.Now);
                                oDocGeneralData.SetProperty("U_HI", System.DateTime.Now);
                                oDocGeneralData.SetProperty("U_LC", oForm.DataSources.UserDataSources.Item("Localidad").ValueEx); // Ubicacion del usuario
                                oDocGeneralData.SetProperty("U_ST", "Sin Enviar"); // Ubicacion del usuario
                                oDocGeneralData.SetProperty("U_US", oForm.DataSources.UserDataSources.Item("txtcodigou").ValueEx); //usuario sistema
                                oDocGeneralData.SetProperty("U_UN", oForm.DataSources.UserDataSources.Item("txtnombreu").ValueEx); // nombre del usuario
                                oDocGeneralData.SetProperty("U_GlosaG", oForm.DataSources.UserDataSources.Item("txtglosa").ValueEx); // nombre del usuario
                                oDocGeneralData.SetProperty("U_BD", oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx); // bodega
                                oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");
                                oDocLineGeneralData = oDocLinesCollection.Add();
                                oDocLineGeneralData.SetProperty("U_PD", oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx);
                                oDocLineGeneralData.SetProperty("U_NP", oForm.DataSources.UserDataSources.Item("txtitemna").ValueEx);
                                oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(oForm.DataSources.UserDataSources.Item("txtqty").ValueEx));
                                oDocLineGeneralData.SetProperty("U_CA", Convert.ToDouble(oForm.DataSources.UserDataSources.Item("txtqty").ValueEx)); 
                                oDocLineGeneralData.SetProperty("U_ET", "Sin Enviar");
                                oDocLineGeneralData.SetProperty("U_UM", oForm.DataSources.UserDataSources.Item("txtudm").ValueEx.ToUpper());
                                oDocLineGeneralData.SetProperty("U_FM", oForm.DataSources.UserDataSources.Item("PRFam").ValueEx);
                                oDocLineGeneralData.SetProperty("U_LineaP", Convert.ToString(rss.Fields.Item("LINEA").Value));
                                oDocLineGeneralData.SetProperty("U_Seriable", oForm.DataSources.UserDataSources.Item("txtserie").ValueEx);
                                oDocLineGeneralData.SetProperty("U_GL", "LINEA PEDIDO ADICIONAL");
                                oDocLineGeneralData.SetProperty("U_CT", Costo);
                                oDocGeneralService.Add(oDocGeneralData);
                            }
                            else
                            {
                                oGenralParameter = (SAPbobsCOM.GeneralDataParams)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                oGenralParameter.SetProperty("DocEntry", Convert.ToString(oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx));
                                oDocGeneralData = oDocGeneralService.GetByParams(oGenralParameter);
                                oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");
                                oDocLineGeneralData = oDocLinesCollection.Add();
                                oDocLineGeneralData.SetProperty("U_PD", oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx);
                                oDocLineGeneralData.SetProperty("U_NP", oForm.DataSources.UserDataSources.Item("txtitemna").ValueEx);
                                oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(oForm.DataSources.UserDataSources.Item("txtqty").ValueEx));
                                oDocLineGeneralData.SetProperty("U_CA", Convert.ToDouble(oForm.DataSources.UserDataSources.Item("txtqty").ValueEx));
                                oDocLineGeneralData.SetProperty("U_ET", "Sin Enviar");
                                oDocLineGeneralData.SetProperty("U_UM", oForm.DataSources.UserDataSources.Item("txtudm").ValueEx.ToUpper());
                                oDocLineGeneralData.SetProperty("U_FM", oForm.DataSources.UserDataSources.Item("PRFam").ValueEx);
                                oDocLineGeneralData.SetProperty("U_CT", Costo);
                                oDocLineGeneralData.SetProperty("U_LineaP", Convert.ToString(rss.Fields.Item("Linea").Value));
                               oDocLineGeneralData.SetProperty("U_Seriable", oForm.DataSources.UserDataSources.Item("txtserie").ValueEx);
                               oDocLineGeneralData.SetProperty("U_GL", "LINEA PEDIDO ADICIONAL");
                                oDocGeneralService.Update(oDocGeneralData);
                            }
                            CerrarRecordSet();
                            if (oCompany.InTransaction)
                            {
                                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                                if ((string.IsNullOrEmpty(Convert.ToString(oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx))) & (oCheckBox.Checked == true))
                                {
                                    AsignarRecordset();
                                    SQL = "EXEC SPA20_DOCENTRYSOLICITUDGRABADA '" + oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx + "'";
                                    rss.DoQuery(SQL);
                                    if (!rss.EoF)
                                    {
                                        oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx = Convert.ToString(rss.Fields.Item("Docentry").Value);
                                    }
                                    CerrarRecordSet();
                                }


                                try
                                {
                                    oForm.Freeze(true);
                                    CargaGGdetAct();
                                    LIMPIARINGRESOMANUAL();
                                }
                                catch (Exception ex)
                                { }
                                finally
                                { oForm.Freeze(false); }

                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        SBO_Application.MessageBox("Proceso en error:" + ex, 1, "btnaceptar", "", "");
                    }
                    finally
                    {

                    }
                }
            }
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btngenerar") & (pVal.Before_Action == true))
        {
            if (oForm.PaneLevel == 1)
            {
                oForm.Items.Item("txttexto").Visible = true;
                oForm.DataSources.UserDataSources.Item("txttexto").ValueEx = "Generando solicitud de transferencia";

                oForm.Items.Item("txttexto").ForeColor = ColorRojo;

                bool EstadoB = oForm.Items.Item("btngenerar").Enabled;
                if (EstadoB)
                {
                    oItem = oForm.Items.Item("GDet");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    if (oGrid.Rows.Count != 0)
                    {
                        GenerarSolTransferencia();

                        if (oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx != "")
                        {
                            if (oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx != "")
                            {
                                oCompService = oCompany.GetCompanyService();
                                try
                                {
                                    oCompany.StartTransaction();
                                    oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PEDIDO");
                                    oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                    oGenralParameter = (SAPbobsCOM.GeneralDataParams)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                    oGenralParameter.SetProperty("DocEntry", Convert.ToString(oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx));
                                    oDocGeneralData = oDocGeneralService.GetByParams(oGenralParameter);
                                    oDocGeneralData.SetProperty("U_ST", "Enviado");
                                    oDocGeneralData.SetProperty("U_FA", System.DateTime.Now);
                                    oDocGeneralData.SetProperty("U_HA", System.DateTime.Now);
                                    oDocGeneralData.SetProperty("U_NT", oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx);
                                    oDocGeneralData.SetProperty("U_GlosaG", Convert.ToString(oForm.DataSources.UserDataSources.Item("txtglosa").ValueEx));
                                    oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");


                                    double CantidadA = 0;
                                    string CantidadAP = "";


                                    oItem = oForm.Items.Item("GDet");
                                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


                                    for (int COL = 0; COL < oGrid.Rows.Count; COL++)
                                    {
                                        //+= sirve para anadir valores
                                        CantidadAP = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value);
                                        CantidadAP = CantidadAP.Replace(" ", "");
                                        CantidadAP = CantidadAP.Replace("*", ",");
                                        CantidadAP = CantidadAP.Replace(".", ",");
                                        CantidadA = Convert.ToDouble(CantidadAP);
                                        oDocLineGeneralData = oDocLinesCollection.Item(Convert.ToInt32(Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(COL).Value)) - 1);
                                        oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(CantidadA));
                                        oDocLineGeneralData.SetProperty("U_ET", "Enviado");
                                        oDocLineGeneralData.SetProperty("U_GL", Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value));
                                    }


                                    oDocGeneralService.Update(oDocGeneralData);

                                    if (oCompany.InTransaction)
                                    {
                                        oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                                        SBO_Application.MessageBox("Proceso de terminado", 1, "Ok", "", "");
                                        CargaInicial();

                                        oForm.DataSources.UserDataSources.Item("txtglosam").ValueEx = "Se ha Generado la solicitud de transferencia Nro: " + oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx;
                                        LimpiaGDet();
                                    }

                                }
                                catch (Exception ex)
                                {
                                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                    MessageBox.Show(ex.ToString());
                                }
                            }
                            else
                            {

                                oCompService = oCompany.GetCompanyService();
                                try
                                {
                                    oCompany.StartTransaction();
                                    oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PEDIDO");
                                    oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                    oDocGeneralData.SetProperty("U_FI", System.DateTime.Now);
                                    oDocGeneralData.SetProperty("U_HI", System.DateTime.Now);
                                    oDocGeneralData.SetProperty("U_LC", oForm.DataSources.UserDataSources.Item("Localidad").ValueEx); // Ubicacion del usuario
                                    oDocGeneralData.SetProperty("U_US", oForm.DataSources.UserDataSources.Item("txtcodigou").ValueEx); //usuario sistema
                                    oDocGeneralData.SetProperty("U_UN", oForm.DataSources.UserDataSources.Item("txtnombreu").ValueEx); // nombre del usuario
                                    oDocGeneralData.SetProperty("U_GlosaG", oForm.DataSources.UserDataSources.Item("txtglosa").ValueEx); // nombre del usuario
                                    oDocGeneralData.SetProperty("U_FA", System.DateTime.Now);
                                    oDocGeneralData.SetProperty("U_HA", System.DateTime.Now);
                                    oDocGeneralData.SetProperty("U_ST", "Enviado");
                                    oDocGeneralData.SetProperty("U_BD", oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx); // bodega
                                    oDocGeneralData.SetProperty("U_NT", oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx);
                                    oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");


                                    double CantidadG = 0;
                                    double CantidadA = 0;
                                    string CantidadGN = "";
                                    string CantidadAP = "";



                                    string Costo = "";

                                    oItem = oForm.Items.Item("GDet");
                                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


                                    for (int COL = 0; COL < oGrid.Rows.Count; COL++)
                                    {
                                        if (Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(COL).Value) != null)
                                        {

                                            if ((Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value).Replace(".", ",")) > Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value).Replace(".", ",")))
                      && Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value) == "PEDIDO SUGERIDO")
                                            {
                                                oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value = oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value;
                                            }
                                            //       oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value).Replace(".", ",")));

                                            //     oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value).Replace(".", ".")));

                                            CantidadGN = Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value);
                                            CantidadAP = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value);
                                            if (CantidadAP == "")
                                            {
                                                CantidadAP = "0";
                                            }

                                            Costo = Convert.ToString(oGrid.DataTable.Columns.Item(10).Cells.Item(COL).Value);
                                            CantidadGN = CantidadGN.Replace(" ", "");
                                            CantidadGN = CantidadGN.Replace("*", ",");
                                            CantidadGN = CantidadGN.Replace(".", ",");
                                            CantidadG = Convert.ToDouble(CantidadGN);
                                            CantidadAP = CantidadAP.Replace(" ", "");
                                            CantidadAP = CantidadAP.Replace("*", ",");
                                            CantidadAP = CantidadAP.Replace(".", ",");
                                            CantidadA = Convert.ToDouble(CantidadAP);


                                            if (Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value) != "")
                                            {
                                                oDocLineGeneralData = oDocLinesCollection.Add();
                                                oDocLineGeneralData.SetProperty("U_PD", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_NP", Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_CA", Convert.ToDouble(CantidadG));
                                                oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(CantidadA));
                                                oDocLineGeneralData.SetProperty("U_ET", "Enviado");
                                                oDocLineGeneralData.SetProperty("U_UM", Convert.ToString(oGrid.DataTable.Columns.Item(3).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_FM", Convert.ToString(oGrid.DataTable.Columns.Item(8).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_LineaP", Convert.ToString(oGrid.DataTable.Columns.Item(9).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_Seriable", Convert.ToString(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_CT", Convert.ToString(oGrid.DataTable.Columns.Item(10).Cells.Item(COL).Value));
                                                oDocLineGeneralData.SetProperty("U_GL", Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value));
                                            }
                                        }
                                    }

                                    oDocGeneralService.Add(oDocGeneralData);

                                    if (oCompany.InTransaction)
                                    {
                                        oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                                        SBO_Application.MessageBox("Proceso de terminado", 1, "Ok", "", "");

                                        CargaInicial();

                                        oForm.DataSources.UserDataSources.Item("txtglosaM").ValueEx = "Se ha Generado la solicitud de transferencia Nro" + oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx;

                                        LimpiaGDet();
                                    }

                                }
                                catch (Exception ex)
                                {
                                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                    MessageBox.Show(ex.ToString());
                                }
                            }
                        }
                    }
                }
                oForm.Items.Item("txttexto").Visible = false;
            }


            if (oForm.PaneLevel == 2)
            {
                oForm.Items.Item("txttexto").Visible = true;
                oForm.DataSources.UserDataSources.Item("txttexto").ValueEx = "Generando solicitud de transferencia";

                oForm.Items.Item("txttexto").ForeColor = ColorRojo;
                oItem = oForm.Items.Item("GSOLH");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                if (oGrid.DataTable.IsEmpty)
                {
                }
                else
                {
                    GENERARSOLICITUDESPECIAL();
                    CARGASOLICITUDESPECIALENTABLA();
                    CARGARESTRUCTURADEGSOLHCT();
                }
            }
            oForm.Items.Item("txttexto").Visible = false;
        }


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btnupdate") & (pVal.Before_Action == true))
        {
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
           
            if (oGrid.Rows.Count <= 6)
            {
                oForm.Items.Item("btnupdate").Enabled = false;
            }

            bool EstadoB = oForm.Items.Item("btnupdate").Enabled;
            if (EstadoB)
            {
                oForm.Items.Item("txttexto").Visible = true;
                oForm.DataSources.UserDataSources.Item("txttexto").ValueEx = "Actualizando datos";
                oForm.Items.Item("txttexto").ForeColor = ColorRojo;

                oItem = oForm.Items.Item("txtglosa");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.Active = true;

              
                oItem = oForm.Items.Item("GDet");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                
                if (oGrid.Rows.Count != 0)
                {

                    if (oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx != "")
                    {

                        oCompService = oCompany.GetCompanyService();
                        try
                        {
                            oCompany.StartTransaction();
                            oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PEDIDO");
                            oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                            oGenralParameter = (SAPbobsCOM.GeneralDataParams)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                            oGenralParameter.SetProperty("DocEntry", oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx);
                            oDocGeneralData = oDocGeneralService.GetByParams(oGenralParameter);
                            oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");

                            double CantidadA = 0;
                            string CantidadAP = "";

                            double CantidadS = 0;
                            string CantidadSOL = "";
                        
                            oItem = oForm.Items.Item("GDet");
                            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                           
                            for (int COL = 0; COL < oGrid.Rows.Count; COL++)
                            {
                                CantidadAP = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value);
                                CantidadAP = CantidadAP.Replace(" ", "");
                                CantidadAP = CantidadAP.Replace("*", ",");
                                CantidadAP = CantidadAP.Replace(".", ",");
                                CantidadA = Convert.ToDouble(CantidadAP);
                                oDocLineGeneralData = oDocLinesCollection.Item(Convert.ToInt32(Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(COL).Value)) - 1);
                                if ((Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value).Replace(".", ",")) > Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value).Replace(".", ",")))
                  && Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value) == "PEDIDO SUGERIDO")
                                {
                                    SBO_Application.MessageBox("La cantidad a solicitar no puede ser mayor a la recomendada ", 1, "Ok", "", "");
                                    oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value = oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value;
                                }
                                oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value).Replace(".", ",")));
                                   // oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(CantidadA));
                                oDocLineGeneralData.SetProperty("U_ET", "SIN ENVIAR");
                                oDocLineGeneralData.SetProperty("U_GL", Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value));
                            }


                            oDocGeneralService.Update(oDocGeneralData);

                            if (oCompany.InTransaction)
                            {
                                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                                SBO_Application.MessageBox("Actualización terminada", 1, "Ok", "", "");

                            }

                        }
                        catch (Exception ex)
                        {
                            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                            MessageBox.Show(ex.ToString());
                        }
                        finally
                        {

                        }
                    }
                    else
                    {
                        oCompService = oCompany.GetCompanyService();
                        try
                        {
                           

                            oCompany.StartTransaction();

                            oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PEDIDO");
                            oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                            oDocGeneralData.SetProperty("U_FI",  System.DateTime.Now);
                            oDocGeneralData.SetProperty("U_HI",  System.DateTime.Now);
                            oDocGeneralData.SetProperty("U_LC", oForm.DataSources.UserDataSources.Item("Localidad").ValueEx); // Ubicacion del usuario
                            oDocGeneralData.SetProperty("U_US", oForm.DataSources.UserDataSources.Item("txtcodigou").ValueEx); //usuario sistema
                            oDocGeneralData.SetProperty("U_UN", oForm.DataSources.UserDataSources.Item("txtnombreu").ValueEx); // nombre del usuario
                            oDocGeneralData.SetProperty("U_GlosaG", oForm.DataSources.UserDataSources.Item("txtglosa").ValueEx); // nombre del usuario
                            oDocGeneralData.SetProperty("U_ST", "Sin Enviar");
                            oDocGeneralData.SetProperty("U_BD", oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx); // bodega
                            oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");

                            double CantidadG = 0;
                            double CantidadA = 0;
                            string CantidadGN = "";
                            string CantidadAP = "";
                           
                            
                            string Costo = "";

                            oItem = oForm.Items.Item("GDet");
                            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                           

                            for (int COL = 0; COL < oGrid.Rows.Count; COL++)
                            {
                               if (Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(COL).Value) != null)
                                {
                                    CantidadGN = Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value);
                                    CantidadAP = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value);
                                    if (CantidadAP == "")
                                    {
                                        CantidadAP = "0";
                                    }
                                    Costo = Convert.ToString(oGrid.DataTable.Columns.Item(10).Cells.Item(COL).Value);
                                    CantidadGN = CantidadGN.Replace(" ", "");
                                    CantidadGN = CantidadGN.Replace("*", ",");
                                    CantidadGN = CantidadGN.Replace(".", ",");
                                    CantidadG = Convert.ToDouble(CantidadGN);
                                    CantidadAP = CantidadAP.Replace(" ", "");
                                    CantidadAP = CantidadAP.Replace("*", ",");
                                    CantidadAP = CantidadAP.Replace(".", ",");
                                    CantidadA = Convert.ToDouble(CantidadAP);


                                    if (Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value) != "")
                                    {
                                        oDocLineGeneralData = oDocLinesCollection.Add();
                                        oDocLineGeneralData.SetProperty("U_PD", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_NP", Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_CA", Convert.ToDouble(CantidadG));
                                        oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(CantidadA));
                                        oDocLineGeneralData.SetProperty("U_ET", "Sin Enviar");
                                        oDocLineGeneralData.SetProperty("U_UM", Convert.ToString(oGrid.DataTable.Columns.Item(3).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_FM", Convert.ToString(oGrid.DataTable.Columns.Item(8).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_LineaP", Convert.ToString(oGrid.DataTable.Columns.Item(9).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_Seriable", Convert.ToString(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_CT", Convert.ToString(oGrid.DataTable.Columns.Item(10).Cells.Item(COL).Value));
                                        oDocLineGeneralData.SetProperty("U_GL", Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value));
                                    }
                                }
                            }

                            oDocGeneralService.Add(oDocGeneralData);

                            if (oCompany.InTransaction)
                            {
                                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                                SBO_Application.MessageBox("Proceso de terminado", 1, "Ok", "", "");
                                Opcion = "OTROS";
                                CARGARGRILLAAJUSTES();
                                LimpiarLineaManual();
                                LimpiaGDet();

                            }

                        }
                        catch (Exception ex)
                        {
                            SBO_Application.MessageBox("Error en la creacíon de la solicitud" + ex, 1, "Ok", "", "");
                            MessageBox.Show(ex.ToString());
                        }

                        finally
                        {
                        }

                    }
                }
                oForm.Items.Item("txttexto").Visible = false;
            }

        }


        if ((pVal.ColUID == "RowsHeader") & (pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "GAju") & (pVal.Before_Action == false))
        {
            try
            {
                ValoresPublicos.string_ESTADO = null;
                ValoresPublicos.string_SOLICITUDT = null;
                oForm.Freeze(true);
                oItem = oForm.Items.Item("GAju");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                for (int row = 0; row < oGrid.Rows.Count; row++)
                {
                    if (oGrid.Rows.IsSelected(row))
                    {
                        if (oGrid.GetDataTableRowIndex(pVal.Row) >= 0)
                        {
                            oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);
                            ValoresPublicos.string_ESTADO = Convert.ToString(oGrid.DataTable.Columns.Item(4).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);
                            oForm.DataSources.UserDataSources.Item("txtfecha").ValueEx = string.Format("{0:yyyyMMdd}", Convert.ToDateTime(Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value)));
                            oForm.DataSources.UserDataSources.Item("txthora").ValueEx = Convert.ToString(oGrid.DataTable.Columns.Item(3).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);
                            ValoresPublicos.string_SOLICITUDT = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);

                            switch (ValoresPublicos.string_ESTADO)
                            {
                                case "SIN ENVIAR":
                                    oForm.Items.Item("GDet").Enabled = true;
                                    oForm.Items.Item("btnupdate").Enabled = true;
                                    oForm.Items.Item("btngenerar").Enabled = true;
                                    oForm.Items.Item("btncrearl").Enabled = true;
                                    oForm.Items.Item("btnejecuta").Enabled = true;
                                    break;

                                default:
                                    oForm.Items.Item("GDet").Enabled = false;
                                    oForm.Items.Item("btnupdate").Enabled = false;
                                    oForm.Items.Item("btngenerar").Enabled = false;
                                    oForm.Items.Item("btncrearl").Enabled = false;
                                    oForm.Items.Item("btnejecuta").Enabled = false;
                                    break;
                            }
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }

            switch (ValoresPublicos.string_ESTADO)
            {
                case "SIN ENVIAR":
                    CargaGGdetAct();
                    break;

                /* default:
                     CargaGGdetAct();
                     bool BSOLICITUD = string.IsNullOrEmpty(Convert.ToString(ValoresPublicos.string_SOLICITUDT));
                     if (!BSOLICITUD)
                     {
                        
                         if (oFormTrans2 == null)
                         {
                             string temp_string_aux = "Transferencia.xml";
                             AddFormXMLAdicional(ref temp_string_aux);
                             oFormTrans2 = oFormTrans;
                             oFormTrans2.Visible = true;
                         }
                        
                     }
                     break;
             */
            }
            /*
            if ((SolicitudT != "0") && (SolicitudT != null) && (SolicitudT != ""))
            {
                AsignarRecordset();
                SQL = "EXEC SPA20_SOLICITUDANDTRANSFERENCIA " + SolicitudT;
                rss.DoQuery(SQL);

                if (!rss.EoF)
                {
                    if (oFormTrans2 == null)
                    {
                        string temp_string_aux = "Transferencia.xml";
                        AddFormXMLAdicional(ref temp_string_aux);
                        oFormTrans2 = oFormTrans;
                        oFormTrans2.Visible = true;
                    }
                }
                CerrarRecordSet();
            }
           */
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "FD001") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            switch (pVal.EventType)
            {
                case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                    oForm.PaneLevel = 1;
                    oForm.Freeze(true);
                    oForm.Freeze(false);
                    oForm.DataSources.UserDataSources.Item("OpBtnDS").Value = "Y";
                    oForm.DataSources.UserDataSources.Item("OpBtnDC").Value = "Y";
                    break;
                case SAPbouiCOM.BoEventTypes.et_FORM_RESIZE:
                    oForm.Freeze(true);
                    oForm.Freeze(false);
                    oForm.Update();
                    break;
                case SAPbouiCOM.BoEventTypes.et_FORM_CLOSE:
                    System.Windows.Forms.Application.Exit();
                    break;
            }
        }
        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "CBTRAS") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            oItem = oForm.Items.Item("CBTRAS");
            oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
            if (oCheckBox.Checked == true)
            {
                oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx = "N";
                oForm.DataSources.UserDataSources.Item("CBTRAS").ValueEx = "Y";
                oForm.DataSources.UserDataSources.Item("CBCAMBIO").ValueEx = "N";
                oForm.Items.Item("OB_PEDIDO").Visible = false;
                oForm.Items.Item("OB_FACTURA").Visible = false;




            }
            else
            { }
        }
        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "CBCAMBIO") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            oItem = oForm.Items.Item("CBCAMBIO");
            oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
            if (oCheckBox.Checked == true)
            {
                oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx = "N";
                oForm.DataSources.UserDataSources.Item("CBTRAS").ValueEx = "N";
                oForm.DataSources.UserDataSources.Item("CBCAMBIO").ValueEx = "Y";
                oForm.Items.Item("OB_PEDIDO").Visible = false;
                oForm.Items.Item("OB_FACTURA").Visible = false;
            }
            else
            { }
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "CBESPECIAL") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            oItem = oForm.Items.Item("CBESPECIAL");
            oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));
            if (oCheckBox.Checked == true)
            {
                oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx = "Y";
                oForm.DataSources.UserDataSources.Item("CBTRAS").ValueEx = "N";
                oForm.DataSources.UserDataSources.Item("CBCAMBIO").ValueEx = "N";
                oForm.Items.Item("OB_PEDIDO").Visible = true;
                oForm.Items.Item("OB_FACTURA").Visible = true;
        //      LimpiaG_DOCL();

            }
            else
            { }
        }


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "FD002") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            switch (pVal.EventType)
            {
                case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                    oForm.PaneLevel = 2;
                   
                    oForm.Freeze(true);
                    if (oForm.DataSources.UserDataSources.Item("CBESPECIAL").ValueEx == "Y")
                    {
                        oForm.Items.Item("OB_PEDIDO").Visible = true;
                        oForm.Items.Item("OB_FACTURA").Visible = true;
                    }
                   
                    oItem = oForm.Items.Item("OB_PEDIDO");
                    oOpC = ((SAPbouiCOM.OptionBtn)(oItem.Specific));
                    oOpC.Selected = true;
                    oOpC.ValOff = "N";
                    oOpC.ValOn = "Y";

                    oForm.DataSources.UserDataSources.Item("OpBtnDS").Value = "Y";
                    oForm.DataSources.UserDataSources.Item("OpBtnDC").Value = "Y";
   
                    oForm.Freeze(false);
                    break;
                case SAPbouiCOM.BoEventTypes.et_FORM_RESIZE:
                    oForm.Freeze(true);
                    oForm.Freeze(false);
                    oForm.Update();
                    break;
                case SAPbouiCOM.BoEventTypes.et_FORM_CLOSE:
                    System.Windows.Forms.Application.Exit();
                    break;
            }
        }


        if ((pVal.FormTypeEx == "Solicitud") & (pVal.ItemUID == "FD003") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            switch (pVal.EventType)
            {
                case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                    oForm.PaneLevel = 3;
                    oForm.Freeze(true);
                    oForm.Freeze(false);
                    break;
                case SAPbouiCOM.BoEventTypes.et_FORM_RESIZE:
                    oForm.Freeze(true);
                    oForm.Freeze(false);
                    oForm.Update();
                    break;
                case SAPbouiCOM.BoEventTypes.et_FORM_CLOSE:
                    System.Windows.Forms.Application.Exit();
                    break;
            }
        }



        if (( oForm.PaneLevel ==1)&(pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btnlimpiar") & (pVal.Before_Action == true))
        {

            Opcion = "OTROS";
            oForm.DataSources.UserDataSources.Item("txtglosam").ValueEx = null;
           
            oForm.Items.Item("btnejecuta").Enabled = true;



            try
            {
                oForm.Freeze(true);
                 CARGARGRILLAAJUSTES();
                LimpiaGDet();


            }
            catch (Exception ex)
            { oForm.Freeze(false); }

            finally
            {

                LimpiarLineaManual();
                oForm.Freeze(false);
            }
        }


        if ((oForm.PaneLevel == 2) & (pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "btnlimpiar") & (pVal.Before_Action == true))
        {

            try
            {
                oForm.Freeze(true);
                LimpiaGSOLH();
                CARGARESTRUCTURADEGSOLHCT();
            }
            catch (Exception ex)
            { oForm.Freeze(false); }

            finally
            {
                oForm.Freeze(false);
            }
        }

        /*
        if ((pVal.ItemUID == "btnexport") & (pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true))
        {
            oForm.Items.Item("txttexto").Visible = true;

            string Nombrearchivo = "GDet";
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            int F = oGrid.Rows.Count;
            int C = oGrid.Columns.Count;
            int R = 0;
            int Filas = F + 1;
            string[,] vector = new string[Convert.ToInt32(Filas), C];
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(0).Name);
            R++;


            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(1).Name);
            R++;
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(2).Name);
            R++;
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(3).Name);
            R++;
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(4).Name);
            R++;
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(5).Name);
            R++;
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(6).Name);
            R++;

            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(7).Name);
            R++;
            vector[0, R] = Convert.ToString(oGrid.DataTable.Columns.Item(8).Name);
            R++;

            int COLF = 1;
            for (int COL = 0; COL < F; COL++)
            {

                oForm.DataSources.UserDataSources.Item("txttexto").ValueEx = "Procesando la información Nro: " + Convert.ToString(COL);

                oForm.Items.Item("txttexto").ForeColor = ColorRojo;
                R = 0;

                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(3).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value);

                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value);
                R++;
                vector[COLF, R] = Convert.ToString(oGrid.DataTable.Columns.Item(8).Cells.Item(COL).Value);
                COLF++;
            }

            oForm.Items.Item("txttexto").ForeColor = ColorVerde;


            string Path = System.Windows.Forms.Application.StartupPath;
            DateTime fecha = DateTime.Now;
            Nombrearchivo = Convert.ToString(fecha);
            Nombrearchivo = Nombrearchivo.Replace("/", "");
            Nombrearchivo = Nombrearchivo.Replace(":", "");
            Nombrearchivo = Nombrearchivo.Replace(" ", "");
            Nombrearchivo = Nombrearchivo + ".txt";
            Path = "C:\\TMP\\" + Nombrearchivo;
            StreamWriter sw = new StreamWriter(Path);
            for (int i = 0; i <= Filas; i++)
            {
                string datos = null;
                for (int NVd = 0; NVd <= 9; NVd++)
                {
                    try
                    {
                        //    string nvalores = vector[i, NVd];
                        datos = datos + vector[i, NVd] + "\t";
                        //  datos = datos;

                    }
                    catch (Exception ex)
                    { }
                }
                sw.WriteLine(datos);
            }

            sw.Close();

            oForm.DataSources.UserDataSources.Item("txttexto").ValueEx = null;
           
            try
            {
                StreamWriter ar = new StreamWriter(@"C:\TMP\PathToExcelDoc.txt", false, Encoding.Unicode);
                ar.WriteLine(Path);
                ar.WriteLine("0");
                ar.Close();
                System.Diagnostics.Process.Start(@"C:\\TMP\\AutoOpen.XLS");
            }
            catch (Exception ex)
            { }
        }
        */
        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            oForm2 = null;
        }

        if ((pVal.FormTypeEx == "Solicitud") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oForm2 = oForm;
        }
    }

    private void ABRIROITM()
    {
        if (OITM == null)
            OITM = (SAPbobsCOM.Items)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems));
    }


    private void CERRAROITM()
    {
        if (OITM != null) //Liberamos el Recordset haya habido o no excepción
            System.Runtime.InteropServices.Marshal.ReleaseComObject(OITM);
        OITM = null;
    } 

    private void CARGARDOCUMENTOS()
    {
        try
        {
            oForm.Freeze(true);
            for (int i = 0; i < oDocumento.Lines.Count; i++)
            {
                oDocumento.Lines.SetCurrentLine(i);
                oItem = oForm.Items.Item("G_DOCL");
                oGrid1 = (SAPbouiCOM.Grid)oItem.Specific;
                if ((oDocumento.Lines.TreeType.ToString().Equals("iSalesTree")) || (oDocumento.Lines.RemainingOpenQuantity ==0))
                { }
                else
                {
                    oGrid1.DataTable.Rows.Add();
                    int ir = oGrid1.Rows.Count - 1;
                    oGrid1.DataTable.Columns.Item(0).Cells.Item(ir).Value = "Y";
                    oGrid1.DataTable.Columns.Item(1).Cells.Item(ir).Value = oGrid1.Rows.Count;
                    oGrid1.DataTable.Columns.Item(2).Cells.Item(ir).Value = oDocumento.Lines.ItemCode;
                    oGrid1.DataTable.Columns.Item(3).Cells.Item(ir).Value = oDocumento.Lines.ItemDescription;
                    oGrid1.DataTable.Columns.Item(4).Cells.Item(ir).Value = oDocumento.Lines.RemainingOpenQuantity;
                }
            }
            oGrid1.Columns.Item(4).Editable = false;
        }
        catch
        { }
        finally
        { oForm.Freeze(false); }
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

    private void LimpiaG_DOCL()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("G_DOCL").Enabled = true;
            oItem = oForm.Items.Item("G_DOCL");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.Clear();
        }
        catch
        { }
        finally
        { oForm.Freeze(false); }
    }


    private void LimpiaGSOLH()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("GSOLH").Enabled = true;
            oItem = oForm.Items.Item("GSOLH");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.Clear();
        }
        catch
        { }
        finally
        { oForm.Freeze(false); }
    }


    private void LimpiaGDOC()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("G_DOC").Enabled = true;
            oItem = oForm.Items.Item("G_DOC");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.Clear();
        }
        catch
        { }
        finally
        { oForm.Freeze(false); }
    }

    private void LimpiaGDet()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("GDet").Enabled = true;
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.Clear();
        }
        catch
        { }
        finally
        { oForm.Freeze(false); }
    }
    private void GenerarSolTransferencia()
    {
       
        Document = (SAPbobsCOM.StockTransfer)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInventoryTransferRequest);
        Document.FromWarehouse = oForm.DataSources.UserDataSources.Item("BodegaFrom").ValueEx;
        Document.CardCode = oForm.DataSources.UserDataSources.Item("Cliente").ValueEx;
        Document.ToWarehouse = oForm.DataSources.UserDataSources.Item("BodegaTo").ValueEx;
        Document.UserFields.Fields.Item("U_TipoCrea").Value = "Solicitud";
        Document.PriceList = -2;
        oItem = oForm.Items.Item("GDet");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
        int nrocolumna = oGrid.Rows.Count;

        for (int COL = 0; COL < nrocolumna; COL++)
        {

            if (Convert.ToDouble(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value) != 0)
            {
                Document.Lines.ItemCode = Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value);
                if ((Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value).Replace(".", ",")) > Convert.ToDouble(Convert.ToString(oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value).Replace(".", ",")))
                  && Convert.ToString(oGrid.DataTable.Columns.Item(7).Cells.Item(COL).Value) == "PEDIDO SUGERIDO")
                {
                    oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value = oGrid.DataTable.Columns.Item(6).Cells.Item(COL).Value;
                }
                
                Document.Lines.Quantity = Convert.ToDouble(oGrid.DataTable.Columns.Item(5).Cells.Item(COL).Value);
                Document.Lines.UnitPrice = Convert.ToDouble(oGrid.DataTable.Columns.Item(10).Cells.Item(COL).Value);
                Document.Lines.Price = Convert.ToDouble(oGrid.DataTable.Columns.Item(10).Cells.Item(COL).Value);
                Document.Lines.Add();
            }
        }
        NroSolicitud = 0;
        string sError = "";
        int iGraba = Document.Add();
        if (iGraba != 0)
        {
            oCompany.GetLastError(out iGraba, out sError);
            SBO_Application.MessageBox("Error" + sError, 1, "Aceptar", "", "");
            return;
        }
        else
        {
            string OBJcode = "";
            oCompany.GetNewObjectCode(out OBJcode);
            Document.GetByKey(Convert.ToInt32(OBJcode));
            oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx = Convert.ToString(Document.DocEntry);
        }
    }


    private void GENERARSOLICITUDESPECIAL()
    {
        Document = (SAPbobsCOM.StockTransfer)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInventoryTransferRequest);
        Document.FromWarehouse = oForm.DataSources.UserDataSources.Item("BodegaFrom").ValueEx;
        Document.CardCode = oForm.DataSources.UserDataSources.Item("Cliente").ValueEx;
        Document.ToWarehouse = oForm.DataSources.UserDataSources.Item("BodegaTo").ValueEx;
        Document.UserFields.Fields.Item("U_TipoCrea").Value = "Especial";
        Document.PriceList = -2;
        oItem = oForm.Items.Item("GSOLH");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
        int nrocolumna = oGrid.Rows.Count;

        for (int COL = 0; COL < nrocolumna; COL++)
        {

            if (Convert.ToDouble(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value) != 0)
            {
                Document.Lines.ItemCode = Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value);
                ABRIROITM();
                OITM.GetByKey(Document.Lines.ItemCode);
                Document.Lines.Quantity = Convert.ToDouble(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value);
                Document.Lines.UnitPrice = OITM.AvgStdPrice;
                Document.Lines.Price = OITM.AvgStdPrice;
                Document.Lines.Add();
                CERRAROITM();
            }
        }
        NroSolicitud = 0;
        string sError = "";
        int iGraba = Document.Add();
        if (iGraba != 0)
        {
            oCompany.GetLastError(out iGraba, out sError);
            SBO_Application.MessageBox("Error" + sError, 1, "Aceptar", "", "");
            return;
        }
        else
        {
            string OBJcode = "";
            oCompany.GetNewObjectCode(out OBJcode);
            Document.GetByKey(Convert.ToInt32(OBJcode));
            oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx = Convert.ToString(Document.DocEntry);
        }
    }


    private void CargaGGdetAct()
    {
        try
        {
            oForm.Freeze(true);
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.ExecuteQuery("EXEC SPA20_CARGADETALLEPEDIDODESUCURSAL " + oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx + "");
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            for (int COL = 0; COL < oGrid.Columns.Count; COL++)
            {
                oGrid.Columns.Item(COL).Editable = false;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                EdiColGrid.TitleObject.Sortable = true;

                if ((COL == 2))
                {
                    oGrid.Columns.Item(COL).Width = 168;
                }
                if ((COL == 3) || (COL == 4))
                {
                    oGrid.Columns.Item(COL).Width = 55;
                }
                if ((COL == 5) || (COL == 6))
                {
                    oGrid.Columns.Item(5).Width = 65;
                    oGrid.Columns.Item(5).Editable = true;
                    oGrid.Columns.Item(5).RightJustified = true;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                    EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                    oGrid.CommonSetting.SeparateLine(3, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                }
            }

            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        }
        catch (Exception ex)
        {
            oForm.Freeze(false);
            SBO_Application.MessageBox("Error en la ejecución de la consulta" + ex, 1, "Aceptar", "", "");
        }
        finally
        { oForm.Freeze(false); }
    }

    private void CargaGGdetActPedido()
    {
        try
        {
            oForm.Freeze(true);
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            string contenido_text = "EXEC SPA20_PROYECCIONDESPACHOSUCURSALESPRG '" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "'";
            oGrid.DataTable.ExecuteQuery("EXEC SPA20_PROYECCIONDESPACHOSUCURSALESPRG '" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "'");
          //  oGrid.DataTable.ExecuteQuery("EXEC SPA20_PROYECCIONDESPACHO42PARAM '" + oForm.DataSources.UserDataSources.Item("BodegaSol").ValueEx + "','9'");
            oItem = oForm.Items.Item("GDet");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
           
            for (int COL = 0; COL < oGrid.Columns.Count; COL++)
            {
                oGrid.Columns.Item(COL).Editable = false;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                EdiColGrid.TitleObject.Sortable = true;

                if ((COL == 2))
                {
                    oGrid.Columns.Item(COL).Width = 168;
                }
                if ((COL == 3) || (COL == 4))
                {
                    oGrid.Columns.Item(COL).Width = 55;
                }
                if ((COL == 5) || (COL == 6))
                {
                    oGrid.Columns.Item(5).Width = 65;
                    oGrid.Columns.Item(5).Editable = true;
                    oGrid.Columns.Item(5).RightJustified = true;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                    EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                    oGrid.CommonSetting.SeparateLine(3, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                }
            }

            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        }
        catch (Exception ex)
        {
            oForm.Freeze(false);
            SBO_Application.MessageBox("Error en la ejecución de la consulta" + ex, 1, "Aceptar", "", "");
        }
        finally
        { oForm.Freeze(false); }
    }



    private void CARGARGRILLAAJUSTES()
    {
        oForm.Items.Item("GAju").Enabled = false;
        oItem = oForm.Items.Item("GAju");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
        string xxxx = "EXEC SPA20_VISUALIZARSOLICITUDES '" + oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx + "','" + Opcion + "','" + oForm.DataSources.UserDataSources.Item("txtfechai").ValueEx + "','" + oForm.DataSources.UserDataSources.Item("txtfechaf").ValueEx + "'";
        oGrid.DataTable.ExecuteQuery("EXEC SPA20_VISUALIZARSOLICITUDES '" + oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx + "','" + Opcion + "','" + oForm.DataSources.UserDataSources.Item("txtfechai").ValueEx + "','" + oForm.DataSources.UserDataSources.Item("txtfechaf").ValueEx + "'");
        oItem = oForm.Items.Item("GAju");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

        for (int COL = 0; COL < oGrid.Columns.Count; COL++)
        {
            EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
            EdiColGrid.TitleObject.Sortable = true;
        }
        EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(5));
        EdiColGrid.LinkedObjectType = "1250000001";
        oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
    }





    private void LIMPIARINGRESOMANUAL()
    {
        oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx = null;
        oForm.DataSources.UserDataSources.Item("txtitemna").ValueEx = null;
        oForm.DataSources.UserDataSources.Item("txtudm").ValueEx = null;
        oForm.DataSources.UserDataSources.Item("txtserie").ValueEx = null;
        oForm.DataSources.UserDataSources.Item("txtqty").Value = null;
    }




    private void LimpiarLineaManual()
    {
      oForm.DataSources.UserDataSources.Item("txtnumero").ValueEx = null;
      oForm.DataSources.UserDataSources.Item("txtitemcod").ValueEx = null;
      oForm.DataSources.UserDataSources.Item("txtitemna").ValueEx = null;
      oForm.DataSources.UserDataSources.Item("txtudm").ValueEx = null;
      oForm.DataSources.UserDataSources.Item("txtserie").ValueEx = null;
      oForm.DataSources.UserDataSources.Item("txtqty").Value = null;
      oForm.DataSources.UserDataSources.Item("txtfecha").Value = string.Format("{0:yyyyMMdd}", DateTime.Now);
      oForm.DataSources.UserDataSources.Item("txtfechai").ValueEx = string.Format("{0:yyyyMMdd}", DateTime.Now);
      oForm.DataSources.UserDataSources.Item("txtfechaf").ValueEx = string.Format("{0:yyyyMMdd}", DateTime.Now);
      DateTime dt = new DateTime();
      oForm.DataSources.UserDataSources.Item("txthora").Value = String.Format("{0:t}", Convert.ToDateTime(DateTime.Now.Hour.ToString() + ":" + DateTime.Now.Minute.ToString()));
        oItem = oForm.Items.Item("PM");
        oCheckBox = ((SAPbouiCOM.CheckBox)(oItem.Specific));

        if (oCheckBox.Checked == true)
        {
            oCheckBox.Checked = false;
            oForm.Items.Item("btnejecuta").Enabled = true;
        }

     

       
        oForm.Items.Item("btnupdate").Enabled = true;
        oForm.Items.Item("btngenerar").Enabled = true;
        oForm.Items.Item("btncrearl").Enabled = true;

    }


    private void CARGADATOSINICIALES()
    { 
           AsignarRecordset();
                SQL = "EXEC SPA20_CARGADATOSINICIALES ";
               
                rss.DoQuery(SQL);
                if (!rss.EoF)
                {
                   ValoresPublicos.VALORBODEGAPPAL = Convert.ToString(rss.Fields.Item("BODEGAPRINCIPAL").Value);
                   ValoresPublicos.MAXIMOPERMITIDO = Convert.ToDouble(rss.Fields.Item("MAXIMOPERMITIDO").Value);
                }
                CerrarRecordSet();
    
    }


    private void CARGASOLICITUDESPECIALENTABLA()
    {

        oCompService = oCompany.GetCompanyService();
        try
        {
            oCompany.StartTransaction();
            oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PEDIDO");
            oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
            oDocGeneralData.SetProperty("U_FI", System.DateTime.Now);
            oDocGeneralData.SetProperty("U_HI", System.DateTime.Now);
            oDocGeneralData.SetProperty("U_LC", oForm.DataSources.UserDataSources.Item("Localidad").ValueEx); // Ubicacion del usuario
            oDocGeneralData.SetProperty("U_US", oForm.DataSources.UserDataSources.Item("txtcodigou").ValueEx); //usuario sistema
            oDocGeneralData.SetProperty("U_UN", oForm.DataSources.UserDataSources.Item("txtnombreu").ValueEx); // nombre del usuario
            oDocGeneralData.SetProperty("U_GlosaG", oForm.DataSources.UserDataSources.Item("txtglosa").ValueEx); // nombre del usuario
            oDocGeneralData.SetProperty("U_FA", System.DateTime.Now);
            oDocGeneralData.SetProperty("U_HA", System.DateTime.Now);
            oDocGeneralData.SetProperty("U_ST", "Enviado");
            oDocGeneralData.SetProperty("U_BD", oForm.DataSources.UserDataSources.Item("Bodegades").ValueEx); // bodega
            oDocGeneralData.SetProperty("U_NT", oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx);
            oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("PEDIDOD");

            double CantidadG = 0;
            double CantidadA = 0;
            string CantidadGN = "";
            string CantidadAP = "";

            oItem = oForm.Items.Item("GSOLH");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


            for (int COL = 0; COL < oGrid.Rows.Count; COL++)
            {
                try
                {
                    if (Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(COL).Value) != null)
                    {
                        CantidadGN = Convert.ToString(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value);
                        CantidadAP = Convert.ToString(oGrid.DataTable.Columns.Item(4).Cells.Item(COL).Value);
                        if (CantidadAP == "")
                        {
                            CantidadAP = "0";
                        }

                        CantidadGN = CantidadGN.Replace(" ", "");
                        CantidadGN = CantidadGN.Replace("*", ",");
                        CantidadGN = CantidadGN.Replace(".", ",");
                        CantidadG = Convert.ToDouble(CantidadGN);
                        CantidadAP = CantidadAP.Replace(" ", "");
                        CantidadAP = CantidadAP.Replace("*", ",");
                        CantidadAP = CantidadAP.Replace(".", ",");
                        CantidadA = Convert.ToDouble(CantidadAP);
                        bool bproducto = string.IsNullOrEmpty(Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value));
                        bool blinea = string.IsNullOrEmpty(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(COL).Value));

                        if ((!bproducto) && (!blinea))
                        {
                            oDocLineGeneralData = oDocLinesCollection.Add();
                            oDocLineGeneralData.SetProperty("U_PD", Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(COL).Value));
                            oDocLineGeneralData.SetProperty("U_NP", Convert.ToString(oGrid.DataTable.Columns.Item(3).Cells.Item(COL).Value));
                            oDocLineGeneralData.SetProperty("U_CA", Convert.ToDouble(CantidadG));
                            oDocLineGeneralData.SetProperty("U_AP", Convert.ToDouble(CantidadA));
                            oDocLineGeneralData.SetProperty("U_ET", "Enviado");
                        }
                    }
                }
                catch (Exception e)
                {
                    MessageBox.Show("Posible error, en el producto o linea"+e.ToString());
                }
            }

            oDocGeneralService.Add(oDocGeneralData);

            if (oCompany.InTransaction)
            {
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                SBO_Application.MessageBox("Proceso de terminado", 1, "Ok", "", "");

                CargaInicial();

                oForm.DataSources.UserDataSources.Item("txtglosaM").ValueEx = "Se ha Generado la solicitud de transferencia Nro" + oForm.DataSources.UserDataSources.Item("NROSOLTRA").ValueEx;

                LimpiaGSOLH();
            }

        }
        catch (Exception ex)
        {
            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
            MessageBox.Show(ex.ToString());
        }


    }
    private void CARGARESTRUCTURADEGDOCLCT()
    {
        try
        {
            oForm.Freeze(true);
            oItem = oForm.Items.Item("G_DOCL");
            oGrid1 = (SAPbouiCOM.Grid)oItem.Specific;
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("MARCA", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 1);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("LINEA", SAPbouiCOM.BoFieldsType.ft_Integer, 1);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("PRODUCTO", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 50);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("DESCRIPCION", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 100);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("CANTIDAD", SAPbouiCOM.BoFieldsType.ft_Quantity, 20);
            oGrid1.DataTable = oForm.DataSources.DataTables.Item("DT_Docl");
            oGrid1.Columns.Item(0).Editable = true;
            oGrid1.Columns.Item(1).Editable = false;
            oGrid1.Columns.Item(2).Editable = false;
            oGrid1.Columns.Item(3).Editable = false;
            oGrid1.Columns.Item(4).Width = 78;
            oGrid1.Columns.Item(4).Editable = true;
            oGrid1.Columns.Item(4).RightJustified = true;

            oGrid1.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oGrid1.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
        }
        catch { oForm.Freeze(false); }
        finally
        { oForm.Freeze(false); }

        
    }


    private void CARGARESTRUCTURADEGSOLHCT()
    {
        try
        {
            oForm.Freeze(true);
            oItem = oForm.Items.Item("GSOLH");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("MARCA", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 1);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("LINEA", SAPbouiCOM.BoFieldsType.ft_Integer, 1);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("PRODUCTO", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 50);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("DESCRIPCION", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 100);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("CANTIDAD", SAPbouiCOM.BoFieldsType.ft_Quantity, 20);
            oGrid.DataTable = oForm.DataSources.DataTables.Item("DT_SOLGH");
            oGrid.Columns.Item(0).Editable = true;
            oGrid.Columns.Item(1).Editable = false;
            oGrid.Columns.Item(2).Editable = false;
            oGrid.Columns.Item(3).Editable = false;
            oGrid.Columns.Item(4).Width = 78;
            oGrid.Columns.Item(4).Editable = true;
            oGrid.Columns.Item(4).RightJustified = true;
            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oGrid.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
        }
        catch { oForm.Freeze(false); }
        finally
        { oForm.Freeze(false); }

    }

    private void CARGARESTRUCTURADEGDOCL()
    {

        try
        {
            oForm.Freeze(true);
            oItem = oForm.Items.Item("G_DOCL");
            oGrid1 = (SAPbouiCOM.Grid)oItem.Specific;
            oForm.DataSources.DataTables.Add("DT_Docl");
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("MARCA", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 1);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("LINEA", SAPbouiCOM.BoFieldsType.ft_Integer, 1);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("PRODUCTO", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 50);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("DESCRIPCION", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 100);
            oForm.DataSources.DataTables.Item("DT_Docl").Columns.Add("CANTIDAD", SAPbouiCOM.BoFieldsType.ft_Quantity, 20);
            oGrid1.DataTable = oForm.DataSources.DataTables.Item("DT_Docl");
            oGrid1.Columns.Item(0).Editable = true;
            oGrid1.Columns.Item(1).Editable = false;
            oGrid1.Columns.Item(2).Editable = false;
            oGrid1.Columns.Item(3).Editable = false;
            oGrid1.Columns.Item(4).Width = 78;
            oGrid1.Columns.Item(4).Editable = true;
            oGrid1.Columns.Item(4).RightJustified = true;

            oGrid1.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oGrid1.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
        }
        catch { oForm.Freeze(false); }
        finally
        { oForm.Freeze(false); }


        try
        {
            oForm.Freeze(true);
            oItem = oForm.Items.Item("GSOLH");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;
            oForm.DataSources.DataTables.Add("DT_SOLGH");
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("MARCA", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 1);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("LINEA", SAPbouiCOM.BoFieldsType.ft_Integer, 1);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("PRODUCTO", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 50);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("DESCRIPCION", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric, 100);
            oForm.DataSources.DataTables.Item("DT_SOLGH").Columns.Add("CANTIDAD", SAPbouiCOM.BoFieldsType.ft_Quantity, 20);
            oGrid.DataTable = oForm.DataSources.DataTables.Item("DT_SOLGH");
            oGrid.Columns.Item(0).Editable = true;
            oGrid.Columns.Item(1).Editable = false;
            oGrid.Columns.Item(2).Editable = false;
            oGrid.Columns.Item(3).Editable = false;
            oGrid.Columns.Item(4).Editable = true;
            oGrid.Columns.Item(4).Width = 78;
            oGrid.Columns.Item(4).RightJustified = true;

            oGrid1.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oGrid1.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
        }
        catch { oForm.Freeze(false); }
        finally
        { oForm.Freeze(false); }
    }


    private void CargaInicial()
    {

        Opcion = "OTROS";

        try
        {
            oForm.Freeze(true);
            CARGARGRILLAAJUSTES();
        }
        catch (Exception ex)
        { oForm.Freeze(false); }
        finally
        { oForm.Freeze(false); }

    }
    private void LimpiarL()
    {
        try
        {
            oForm.Freeze(true);
            LimpiaGDet();
        }
        catch (Exception ex)
        {
            oForm.Freeze(false);
        }
        finally
        {

            LimpiarLineaManual();
            oForm.Freeze(false);
        }

    }


    private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {
        oForm = SBO_Application.Forms.ActiveForm;
        BubbleEvent = true;
        try
        {
            oForm.Freeze(true);
            if ((pVal.BeforeAction == true) && (ValoresPublicos.VALORGRILLA == "G_DOCL") && (pVal.MenuUID == "1293"))
            {
                XmlDocument docpaso = new XmlDocument();
                oItem = oForm.Items.Item("G_DOCL");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docpaso.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));

                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docpaso.OuterXml);

                oItem = oForm.Items.Item("G_DOCL");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                oGrid.DataTable.Rows.Remove(oGrid.GetDataTableRowIndex(ValoresPublicos.NELIMINA));
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                XmlDocument docnew = new XmlDocument();
                oItem = oForm.Items.Item("G_DOCL");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docnew.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));
                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docnew.OuterXml);


                oForm.Items.Item("G_DOCL").Refresh();
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                oGrid.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                oForm.Items.Item("G_DOCL").Refresh();

                SBO_Application.Menus.Item("1293").Enabled = false;
            }

            if ((pVal.BeforeAction == false) && (ValoresPublicos.VALORGRILLA == "G_DOCL") && (pVal.MenuUID == "1293"))
            {

                XmlDocument docpasonew = new XmlDocument();
                oItem = oForm.Items.Item("G_DOCL");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docpasonew.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));
                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docpasonew.OuterXml);
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                SBO_Application.Menus.Item("1293").Enabled = true;

            }

            if ((pVal.BeforeAction == true) && (ValoresPublicos.VALORGRILLA == "GSOLH") && (pVal.MenuUID == "1293"))
            {
                XmlDocument docpaso = new XmlDocument();
                oItem = oForm.Items.Item("GSOLH");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docpaso.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));

                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docpaso.OuterXml);

                oItem = oForm.Items.Item("GSOLH");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                oGrid.DataTable.Rows.Remove(oGrid.GetDataTableRowIndex(ValoresPublicos.NELIMINA));
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                XmlDocument docnew = new XmlDocument();
                oItem = oForm.Items.Item("GSOLH");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docnew.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));
                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docnew.OuterXml);


                oForm.Items.Item("GSOLH").Refresh();
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                oGrid.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                oForm.Items.Item("GSOLH").Refresh();

                SBO_Application.Menus.Item("1293").Enabled = false;
            }

            if ((pVal.BeforeAction == false) && (ValoresPublicos.VALORGRILLA == "GSOLH") && (pVal.MenuUID == "1293"))
            {

                XmlDocument docpasonew = new XmlDocument();
                oItem = oForm.Items.Item("GSOLH");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docpasonew.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));
                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docpasonew.OuterXml);
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                SBO_Application.Menus.Item("1293").Enabled = true;

            }


            if ((pVal.BeforeAction == true) && (ValoresPublicos.VALORGRILLA == "GDet") && (pVal.MenuUID == "1293"))
            {
                XmlDocument docpaso = new XmlDocument();
                oItem = oForm.Items.Item("GDet");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docpaso.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));

                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docpaso.OuterXml);

                oItem = oForm.Items.Item("GDet");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                oGrid.DataTable.Rows.Remove(oGrid.GetDataTableRowIndex(ValoresPublicos.NELIMINA));
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                XmlDocument docnew = new XmlDocument();
                oItem = oForm.Items.Item("GDet");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docnew.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));
                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docnew.OuterXml);


                oForm.Items.Item("GDet").Refresh();
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                oGrid.Columns.Item(0).Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                oForm.Items.Item("GDet").Refresh();

                SBO_Application.Menus.Item("1293").Enabled = false;
            }


            if ((pVal.BeforeAction == false) && (ValoresPublicos.VALORGRILLA == "GDet") && (pVal.MenuUID == "1293"))
            {

                XmlDocument docpasonew = new XmlDocument();
                oItem = oForm.Items.Item("GDet");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                docpasonew.LoadXml(oGrid.DataTable.SerializeAsXML(BoDataTableXmlSelect.dxs_DataOnly));
                oGrid.DataTable.LoadSerializedXML(BoDataTableXmlSelect.dxs_DataOnly, docpasonew.OuterXml);
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                SBO_Application.Menus.Item("1293").Enabled = true;

            }
        }
        catch (Exception ex)
        {
            oForm.Freeze(false);
        }
        finally
        {
            oForm.Freeze(false);
        }
       

        if (UsuarioC == null)
        {
            SAPbouiCOM.StaticText oStatic;
            oForm = SBO_Application.Forms.GetForm("169", 0);
            oStatic = (SAPbouiCOM.StaticText)oForm.Items.Item("8").Specific;
            UsuarioN = oStatic.Caption;
            UsuarioC = oCompany.UserName;
            oForm = null;
        }

        if ((pVal.MenuUID == "Abastecimiento") & (pVal.BeforeAction == true))
        {
            string temp_string = "Solicitud.xml";
            AddFormXML(ref temp_string);
            /*
            oForm2 = oForm;
            oForm2.Visible = true;
             * */
        }

    }







    private void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
    {
        switch (EventType)
        {
            case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                System.Environment.Exit(0);
                break;
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("Microsoft.Usage", "CA2202:Do not dispose objects multiple times")]

    public class WindowWrapper : System.Windows.Forms.IWin32Window
    {

        private IntPtr _hwnd;

        public WindowWrapper(IntPtr handle)
        {
            _hwnd = handle;
        }

        public System.IntPtr Handle
        {
            get { return _hwnd; }
        }

    }


    public AddingMenuItems()
        : base()
    {

        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }

        SetFilters();
        AddMenuItems();


//        SBO_Application.RightClickEvent += new SAPbouiCOM._IApplicationEvents_RightClickEventEventHandler(SBO_Application_RightClickEvent);     
        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);

    }
}

