
using System;
using System.Windows.Forms;
//using System.Drawing.Printing;
//using System.Drawing;
using System.Collections;
using System.ComponentModel;
using System.Threading;
//using System.Timers;
using System.Globalization;
//using System.Data;

class ResetFolioGuia
{
    public SAPbouiCOM.Button BOTON = null;
    public string SQL = null;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.Documents oDoc;
    public SAPbobsCOM.Recordset rss = null;
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm;
    private SAPbouiCOM.Item oItemAux = null;
    private SAPbouiCOM.EventFilters oFilters;
    private SAPbouiCOM.EventFilter oFilter;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.Item oItem = null;


    //----------------------------------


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
        oFilter.AddEx("140");
      
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("140");
    
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("140");
      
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

   
    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);

      
        if ((pVal.FormTypeEx == "140") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oForm.DataSources.UserDataSources.Add("208", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
            oForm.DataSources.UserDataSources.Add("4", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
            oForm.DataSources.UserDataSources.Add("8", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
            oForm.DataSources.UserDataSources.Add("DOCENTRY", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
            oItemAux = oForm.Items.Item("2");
            oItem = oForm.Items.Add("btnCol", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            oItem.Left = oItemAux.Left + 80;
            oItem.Top = oItemAux.Top;
            oItem.Width = oItemAux.Width + 50;
            oItem.Height = oItemAux.Height;
            BOTON = ((SAPbouiCOM.Button)(oItem.Specific));
            BOTON.Caption = "Elimina Folio";
            oItem = oForm.Items.Item("208");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oForm.DataSources.UserDataSources.Item("208").ValueEx = oEditText.Value;


            oItem = oForm.Items.Item("4");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oForm.DataSources.UserDataSources.Item("4").ValueEx = oEditText.Value;


            oItem = oForm.Items.Item("8");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oForm.DataSources.UserDataSources.Item("8").ValueEx = oEditText.Value;



            if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("208").ValueEx))
            {
                oForm.Items.Item("btnCol").Enabled = false;
            }
            else
            { oForm.Items.Item("btnCol").Enabled = true; }
        }

      
      

        if ((pVal.FormTypeEx == "140") & (pVal.ItemUID == "btnCol") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true))
        {

            oItem = oForm.Items.Item("208");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oForm.DataSources.UserDataSources.Item("208").ValueEx = oEditText.Value;
            if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("208").Value))
            {
                oForm.Items.Item("btnCol").Enabled = false;
            }
            else
            {
                oItem = oForm.Items.Item("4");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oForm.DataSources.UserDataSources.Item("4").ValueEx = oEditText.Value;

                oItem = oForm.Items.Item("8");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oForm.DataSources.UserDataSources.Item("8").ValueEx = oEditText.Value;
                oForm.Items.Item("btnCol").Enabled = false;
                BUSCARDOCUMENTO();
                 oDoc = ((SAPbobsCOM.Documents)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes)));
                 if (oDoc.GetByKey(Convert.ToInt32(oForm.DataSources.UserDataSources.Item("DOCENTRY").ValueEx)))
                 {

                   // oDoc.FolioPrefixString = null;
                    //oDoc.FolioNumber = 0;
                   
                    if (oDoc.Update() != 0)
                     {
                         MessageBox.Show(oCompany.GetLastErrorDescription());
                         oForm.Items.Item("btnCol").Enabled = true;
                     }
                 }
            }
            oForm.Refresh(); 
        }
    }

    private void BUSCARDOCUMENTO()
    {
        try
        {
            AsignarRecordset();

            SQL = "EXEC  SPA11_CONSULTAGUIADESPACHO " + oForm.DataSources.UserDataSources.Item("8").ValueEx + ",'" + oForm.DataSources.UserDataSources.Item("4").ValueEx + "'";
            rss.DoQuery(SQL);
            while (!rss.EoF)
            {
                oForm.DataSources.UserDataSources.Item("DOCENTRY").ValueEx = Convert.ToString(rss.Fields.Item("DOCENTRY").Value);
                rss.MoveNext();
            }
        }
        catch (Exception ex)
        {
            CerrarRecordSet();
        }
        finally
        { CerrarRecordSet(); }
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





    public ResetFolioGuia()
        : base()
    {


        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed connecting to the company's Data Base", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }
        SetFilters();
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