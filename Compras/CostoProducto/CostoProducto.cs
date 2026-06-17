
using System;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using System.Data;

class AddingMenuItems
{
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm;
    private SAPbouiCOM.Form oFormPR = null;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.MessagesServiceDataInterfaces oMensaje;
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;
    public SAPbouiCOM.Button oBtn = null;

    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.Item oItemAux = null;
    private SAPbouiCOM.Item oItem = null;
    public string CostoP = null;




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
            SBO_Application.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", "");
            return false;
        }
    }

    private void SetFilters()
    {
        oFilters = new SAPbouiCOM.EventFilters();
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
        oFilter.AddEx("150");
        oFilter.AddEx("CostoP");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("150");
        oFilter.AddEx("CostoP");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("CostoP");
        //------------------------------------------

        SBO_Application.SetFilter(oFilters);

    }



    private void Disconnect()
    {

        int ret;
        string errStr;

        if (oCompany.Connected)
        {
            oCompany.Disconnect();
        }

    }

    private void AddFormXML(ref string formulario)
    {
        System.Xml.XmlDocument oXML = new System.Xml.XmlDocument();
        oXML.Load(System.Windows.Forms.Application.StartupPath + "\\" + formulario);
        SAPbouiCOM.FormCreationParams oCreationPackage1  = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
        oCreationPackage1.XmlData = oXML.InnerXml.ToString();
        oForm = SBO_Application.Forms.AddEx(oCreationPackage1);
        if (formulario == "CostoP.xml")
        {

        }

        oForm.Visible = true;
    }


   /* private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
      
    }
    */
    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);


        if ((pVal.FormTypeEx == "CostoP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true))
        {
            if (pVal.ItemUID == "Ingresar")
            {
                oItem = oForm.Items.Item("CostoP");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                string Monto = oEditText.String;

                SAPbobsCOM.IItems oitems = ((SAPbobsCOM.IItems)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)));
                oitems.GetByKey(CostoP);
                oitems.AvgStdPrice = (Convert.ToDouble(Monto));
                int iGraba = oitems.Update();
                if (iGraba != 0)
                {
                    string sError = "";
                    oCompany.GetLastError(out iGraba, out sError);
                }

                oFormPR = null;
                oForm.Close();
            }
        }

        if ((pVal.FormTypeEx == "150") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {

            SAPbouiCOM.FormCreationParams CP1 = null;
            SAPbouiCOM.StaticText oStat1 = null;
            SAPbouiCOM.Button oBtn1 = null;
            SAPbouiCOM.OptionBtn oOpt1 = null;
            oItemAux = oForm.Items.Item("2");
            SAPbouiCOM.Button oBtnx = null;
            oItem = oForm.Items.Add("btnCol", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            oItem.Left = oItemAux.Left + 80;
            oItem.Top = oItemAux.Top;
            oItem.Width = oItemAux.Width;
            oItem.Height = oItemAux.Height;
            oBtn = ((SAPbouiCOM.Button)(oItem.Specific));
            oBtn.Caption = "Costo Inicial";
            oBtn1 = ((SAPbouiCOM.Button)(oItem.Specific));
            oBtn1.Caption = "Costo Inicial";
        }


        if ((pVal.FormTypeEx == "150") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true))
        {

            if ((pVal.FormTypeEx == "150") & (pVal.ItemUID == "btnCol"))
            {
                SAPbouiCOM.Button oBtn = null;
                oItem = oForm.Items.Item("1");
                oBtn = ((SAPbouiCOM.Button)(oItem.Specific));
                string sVerificaBoton = oBtn.Caption;


                //Si el boton es actualizar insertar datos
                if ((sVerificaBoton != "Crear"))
                {

                    if (oFormPR != null)
                    {
                        oFormPR = null;
                        oFormPR.Close();
                    }
                    oItem = oForm.Items.Item("5");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    CostoP = oEditText.String.Trim();
                    string sSQL_Prod = "SELECT sum(OITW.Onhand) AS Stock FROM OITW WITH (nolock)  WHERE OITW.ItemCode =  '" + CostoP + "' Group By OITW.ItemCode";
                    SAPbobsCOM.Recordset RS_Producto = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));

                    RS_Producto.DoQuery(sSQL_Prod);
                    if (!RS_Producto.EoF)
                    {
                        string sValor = Convert.ToString(RS_Producto.Fields.Item("Stock").Value);

                        if (sValor == "0")
                        {
                            string temp_string4 = "CostoP.xml";
                            AddFormXML(ref temp_string4);
                        }
                    }
                }

            }
        }
    }

   


   

    public AddingMenuItems()
        : base()
    {
        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed connecting to the company's Data Base", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }
        SetFilters();
    //    SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
    }

    private void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
    {

        switch (EventType)
        {
            case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                Disconnect();
                System.Environment.Exit(0);
                break;
        }
    }

}