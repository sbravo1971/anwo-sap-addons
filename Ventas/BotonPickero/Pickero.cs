using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

class AddingMenuItems
{
    #region variables publicas
    //Publicas
    public SAPbouiCOM.EventFilters oFilters, oFiltersserie;
    public SAPbouiCOM.EventFilter oFilter, oFilterserie;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.IUserFields ouserf;
    public SAPbobsCOM.UserTablesMD OTabla;

    public SAPbobsCOM.CompanyService oCompService;


    public System.Windows.Forms.PrintDialog PrintDialog1 = null;
    public string cflUID, cflUID2 = null, cflUID4 = null, cflUID22 = null;
    public string codTabla, codTabla2 = null, codTabla4 = null;

    #endregion
    [DllImport("user32.dll")]
    #region variables privadas
    private static extern IntPtr GetForegroundWindow();
    //Privadas
    private SAPbouiCOM.UserDataSources uds;
    private SAPbouiCOM.UserDataSource cuser;

    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.PictureBox oPic = null;
    private SAPbouiCOM.Form oForm, oForm2, oForm3, oForm4, oForm5, ExisteFSN;
    private SAPbouiCOM.Item oItem = null, oItemAux = null;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.StaticText oStaticText = null;
    private SAPbouiCOM.UserDataSource userDS;
    private SAPbouiCOM.PaneComboBox oPanelBox;
    private SAPbouiCOM.LinkedButton olink;
    private SAPbouiCOM.ComboBox oComboBox = null;
    private SAPbouiCOM.DBDataSource oDBDataSource;
   

    public SAPbobsCOM.GeneralService oDocGeneralService;
    public SAPbobsCOM.GeneralData oDocGeneralData;
    public SAPbobsCOM.GeneralDataCollection oDocLinesCollection;
    public SAPbobsCOM.GeneralData oDocLineGeneralData;
    public SAPbobsCOM.GeneralDataParams oGenralParameter;
    
    public SAPbobsCOM.GeneralServiceDataInterfaces GeneralServiceDataInterfaces;

    //   private SAPbouiCOM.iu

    public System.Timers.Timer aTimer = new System.Timers.Timer();
    public System.Timers.Timer aTimer_RD = new System.Timers.Timer();
    public string strimagen = null;
    #endregion
    string valor = "";
    string valorP = "";




    private void Disconnect()
    {
        int ret;
        string errStr;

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
            SBO_Application.MessageBox("Ocurrió una falla al conectar DI API, reinicie SAP y vuelva a intentarlo", 1, "Ok", "", "");
            return false;
        }
    }



    #region menuentrada
    private void AddMenuItems()
    {

        SAPbouiCOM.Menus oMenus = null;
        SAPbouiCOM.MenuItem oMenuItem = null;

        int i = 0; // to be used as counter
        int lAddAfter = 0;
        string sXML = null;

        oMenus = SBO_Application.Menus;

        SAPbouiCOM.MenuCreationParams oCreationPackage = null;
        oCreationPackage = ((SAPbouiCOM.MenuCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)));
        string sPath = null;

        sPath = Application.StartupPath;

        try
        {

            oMenuItem = SBO_Application.Menus.Item("2048"); // moudles'
            sPath = Application.StartupPath;

            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
            oCreationPackage.UniqueID = "Mnu_Logistica";
            oCreationPackage.String = "Modulo de Logistica";
            oCreationPackage.Enabled = true;
            oCreationPackage.Position = 0;
            oMenus = oMenuItem.SubMenus;

            oMenus.AddEx(oCreationPackage);

            oMenuItem = SBO_Application.Menus.Item("Mnu_Logistica");
            oMenus = oMenuItem.SubMenus;

            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
            oCreationPackage.UniqueID = "Pickeador";
            oCreationPackage.String = "Asignación de pickero";
            oMenus.AddEx(oCreationPackage);
          string Path = System.Windows.Forms.Application.StartupPath;
            System.Text.StringBuilder imagen = new System.Text.StringBuilder();
            imagen.Append(Path + "\\logo_anwo-color.bmp");
            strimagen = imagen.ToString();
          

        }
        catch (Exception er)
        {
            //     SBO_Application.MessageBox("Importaciones  Anwo S.A.", 1, "Ok", "", "");
        }
    }



    #endregion
    #region llamada al formulario
    private void AddFormXML(ref string formulario)
    {


        if (oForm2 != null)
        {
            //   oForm2.Close();
        }
        if (oForm4 != null)
        {
            //   oForm4.Close();
        }

        if (oForm5 != null)
        {
            //     oForm5.Close();
        }


        string Path = System.Windows.Forms.Application.StartupPath;
        //    Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
        string xmlData;
        System.Xml.XmlDocument oXML = null;
        oXML = new System.Xml.XmlDocument();
        //oXML.Load(Path + formulario);
        oXML.Load(Path + "\\" + formulario);
        xmlData = oXML.InnerXml.ToString();
        SAPbouiCOM.FormCreationParams oCreationPackage1 = null;
        oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));

        oCreationPackage1.XmlData = xmlData;
        oForm = SBO_Application.Forms.AddEx(oCreationPackage1);


        string sDepto = null;

        if (formulario == "Pickeador.xml")
        {

            oForm = oForm;
            oForm.Visible = true;

            oForm.Items.Item("4").FontSize = 16;
            oForm.Items.Item("4").ForeColor = 70600;
            oForm.Items.Item("6").FontSize = 16;
            oForm.Items.Item("6").ForeColor = 70600;
            oForm.Items.Item("6").Enabled = false;

            oItem = oForm.Items.Item("1000001");
            oPic = ((SAPbouiCOM.PictureBox)(oItem.Specific));
            oPic.Picture = strimagen;

            oForm.DataSources.UserDataSources.Add("4", SAPbouiCOM.BoDataType.dt_LONG_NUMBER, 10);
            oItem = oForm.Items.Item("4");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "4");
            oForm.DataSources.UserDataSources.Add("6", SAPbouiCOM.BoDataType.dt_LONG_NUMBER, 3);
            oItem = oForm.Items.Item("6");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "6");



            oItem = oForm.Items.Item("4");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.Active = true;
        }

    }
    #endregion

    private void SetFilters()
    {
        oFilters = new SAPbouiCOM.EventFilters();
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MENU_CLICK);
        oFilter.AddEx("Pickeador");


        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_COLLAPSE_PRESSED);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_COMBO_SELECT);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_LOST_FOCUS);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_GOT_FOCUS);
        oFilter.AddEx("Pickeador");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_KEY_DOWN);
        oFilter.AddEx("Pickeador");
        SBO_Application.SetFilter(oFilters);

    }






    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);



        if ((pVal.FormTypeEx == "Pickeador") & (pVal.Before_Action == true) & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN))
        {


            if ((pVal.ItemUID == "4"))
            {
                if ((pVal.CharPressed == 9))
                //(pVal.CharPressed == 13) ||
                {


                    oItem = oForm.Items.Item("4");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    valor = oEditText.Value;
                    SAPbobsCOM.Recordset rss_OV = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                    string sSQL_OV = "SELECT  docentry FROM ORDR  WHERE Docnum ='" + valor + "' and docdate >= '20100101'";
                    try
                    {

                        rss_OV.DoQuery(sSQL_OV);
                    }

                    catch (Exception ex)
                    {
                        SBO_Application.MessageBox("Número de la orden Invalido,Debe ser numerico", 1, "Ok", "", "");
                        oItem = oForm.Items.Item("4");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        oEditText.Value = "";
                        return;

                    }

                    if (rss_OV.EoF)
                    {
                        SBO_Application.MessageBox("Número de la orden Invalido,", 1, "Ok", "", "");
                        oItem = oForm.Items.Item("4");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        oEditText.Value = "";
                        return;
                    }


                    SAPbobsCOM.Recordset rss_OV2 = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                    string sSQL_OV2 = "SELECT  docentry FROM ORDR  WHERE  Docnum ='" + valor + "' and docdate >= '20100101' and docstatus = 'O'";
                    rss_OV.DoQuery(sSQL_OV2);

                    if (rss_OV.EoF)
                    {
                        SBO_Application.MessageBox("Numero de la orden de venta esta cerrada", 1, "Ok", "", "");
                        oItem = oForm.Items.Item("4");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        oEditText.Value = "";
                        return;
                    }


                    /*       SAPbobsCOM.Recordset rss_OV3 = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                    string sSQL_OV3 = "SELECT  docentry FROM ORDR  WHERE Docnum ='" + valor + "' and u_pickero is null and docdate >= '20100101'";
                    rss_OV3.DoQuery(sSQL_OV3);

                    if (rss_OV3.EoF)
                    {
                        SBO_Application.MessageBox("Numero de la orden ya fue asignada", 1, "Ok", "", "");
                        oItem = oForm.Items.Item("4");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        oEditText.Value = "";
                        return;
                    }
                    */
                    oForm.Items.Item("4").Click(0);
                    oForm.Items.Item("6").Enabled = true;
                    /*    oItem = oForm.Items.Item("6");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        oEditText.Active = true;
                        */
                }
            }

            if ((pVal.ItemUID == "6"))
            {

                if ((pVal.CharPressed == 9))
                //(pVal.CharPressed == 13) ||
                {




                    if ((pVal.CharPressed == 9))
                    //(pVal.CharPressed == 13) ||
                    {

                        oItem = oForm.Items.Item("6");
                        oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                        valorP = oEditText.Value;

                        SAPbobsCOM.Recordset rss_Numero = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                        string sSQL_Consulta_Numero = "SELECT  docentry FROM ORDR  WHERE Docnum ='" + valor + "' and docdate >= '20100101'";

                        try
                        {
                            rss_Numero.DoQuery(sSQL_Consulta_Numero);

                        }

                        catch (Exception ex)
                        {
                            SBO_Application.MessageBox("Número de la orden Invalido,Debe ser numerico", 1, "Ok", "", "");
                            oItem = oForm.Items.Item("6");
                            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                            oEditText.Value = "";
                            return;
                        }
                        
                        int Docentry = Convert.ToInt32(rss_Numero.Fields.Item("Docentry").Value);
                        SAPbobsCOM.Recordset rss_Update = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
                        string sSQL_Update = "Update ordr set U_Pickero ='" + valorP + "' WHERE Docnum ='" + valor + "' and docdate >= '20100101'";
                        try
                        {

                            rss_Update.DoQuery(sSQL_Update);
                        }

                        catch (Exception ex)
                        {
                            SBO_Application.MessageBox("Número de la orden Invalido,Debe ser numerico", 1, "Ok", "", "");
                            oItem = oForm.Items.Item("6");
                            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                            oEditText.Value = "";
                            return;

                        }
                    }
                
                    oItem = oForm.Items.Item("4");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.Value = "";

                    oItem = oForm.Items.Item("6");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.Value = "";

                    oItem = oForm.Items.Item("4");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.Active = true;

                    oForm.Items.Item("6").Enabled = false;

                }
            }
        }








        if ((pVal.FormTypeEx == "Pickeador") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {

            oForm2 = null;
        }

        if ((pVal.FormTypeEx == "Pickeador") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oForm2 = oForm;
        }




        if ((pVal.FormTypeEx == "Pickeador") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {

            ExisteFSN = null;
            oForm2 = null;
        }

        if ((pVal.FormTypeEx == "Pickeador") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oForm2 = oForm;
        }



    }

    private void LimpiapantallaGeneral()
    {





    }



    private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {


        BubbleEvent = true;


        if ((pVal.MenuUID == "Pickeador") & (pVal.BeforeAction == true))
        {
            string temp_string = "Pickeador.xml";
            AddFormXML(ref temp_string);

            oForm2 = oForm;
            oForm2.Visible = true;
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

        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
    }
}
