
using System;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using System.Threading;
using System.Timers;
using System.Globalization;
//using System.Data;

class CalculoTrans
{

    private SAPbouiCOM.PictureBox oPictureBox = null;
    public string imagendepantalla = null;
    public SAPbouiCOM.EditTextColumn EdiColGrid = null;
    public string s_Mensaje;
    public string sSec = null;
    public int Fila = 0;
    public SAPbouiCOM.Button oBtn = null;
    //
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm;
    private SAPbouiCOM.Form oFormPR = null;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.UserTable OTabla;
    public SAPbobsCOM.MessagesServiceDataInterfaces oMensaje;
    public SAPbobsCOM.MessageHeader oMensajeC;
    //public SAPbobsCOM.MessageHeaders oMensaje;
    public SAPbobsCOM.Company oCompanytmp;
    public SAPbobsCOM.Documents Document;
    public SAPbobsCOM.Document_Lines oLine;
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;
    private SAPbobsCOM.Recordset rss, rss1 = null;
    public string SQL = null;
    private SAPbouiCOM.Grid oGrid;
    public string sNCheque = null;
    public string sNomCheque = null;
    public string sRutCheque = null;

    public string sBanco = null;
    public string sEndoso = null;
    public string sCliente = null;
    public string sImporte = null;
    public string sTMoneda = null;


    public string sVerificaDato = null;
    public string sVerFecha = null;
    public string sVerificaDato1 = null;
    public string sSecuencia = null;

    private SAPbouiCOM.Item oItem = null;
    private SAPbouiCOM.Cell oCell;
    private SAPbouiCOM.Matrix oMatrix;
    private SAPbouiCOM.Columns oColumns;
    private SAPbouiCOM.Item oItemAux = null;
    private SAPbouiCOM.Column oColumn = null;
    private SAPbouiCOM.EditText oEditText = null;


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
        oFilter.AddEx("139");
       
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("139");
      
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("139");
    
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD);
        oFilter.AddEx("139");
      
     
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE);
        oFilter.AddEx("139");
      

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

       


        string Path = System.Windows.Forms.Application.StartupPath;
        // Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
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

      


    }




    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);

        //*******************HISTORIAL PRORROGA*********************************************************************************************************
      

        if ((pVal.FormTypeEx == "139") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {

            SAPbouiCOM.FormCreationParams CP1 = null;
            SAPbouiCOM.StaticText oStat1 = null;
            SAPbouiCOM.Button oBtn1 = null;
            SAPbouiCOM.OptionBtn oOpt1 = null;
            /*
            oItem = oForm.Items.Item("52");
            oMatrix = ((SAPbouiCOM.Matrix)(oItem.Specific));
            //lRow=pVal.Row;
            oColumns = oMatrix.Columns;
            oColumn = oColumns.Item("5");
            oMatrix.Columns.Item(5).TitleObject.Caption = "N de Prorroga..";
            oMatrix.Columns.Item(5).RightJustified = true;
            oMatrix.Columns.Item(5).ForeColor = 241060014;
            */
            //oCell=oColumn.Cells.Item(lRow);

            oForm.DataSources.UserDataSources.Add("txtvalor", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);

            oItemAux = oForm.Items.Item("86");

            SAPbouiCOM.StaticText oEstatic= null;
            oItem = oForm.Items.Add("lbltitulo", SAPbouiCOM.BoFormItemTypes.it_STATIC);
            oItem.Left = oItemAux.Left;
            oItem.Top = oItemAux.Top+20;
            oItem.Width = oItemAux.Width + 50;
            oItem.Height = oItemAux.Height;
            oEstatic = ((SAPbouiCOM.StaticText)(oItem.Specific));
            oEstatic.Caption = "Calculo de transportes";

            oItemAux = oForm.Items.Item("46");

            SAPbouiCOM.EditText oEditText = null;
            oItem = oForm.Items.Add("txtvalor", SAPbouiCOM.BoFormItemTypes.it_EDIT);
            oItem.Left = oItemAux.Left;
            oItem.Top = oItemAux.Top + 20;
            oItem.Width = oItemAux.Width;
            oItem.Height = oItemAux.Height;
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "txtvalor");
           
            oForm.DataSources.UserDataSources.Item("txtvalor").ValueEx = " Sin datos";


            oItemAux = oForm.Items.Item("2");

            SAPbouiCOM.Button oBtnx = null;
            oItem = oForm.Items.Add("btnCol", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            oItem.Left = oItemAux.Left + 80;
            oItem.Top = oItemAux.Top;
            oItem.Width = oItemAux.Width + 50;
            oItem.Height = oItemAux.Height;
            oBtn = ((SAPbouiCOM.Button)(oItem.Specific));
            oBtn.Caption = "Calcular datos";
          
           

        }

        if ((pVal.FormTypeEx == "139") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE) & (pVal.BeforeAction == true))
        {
            oItem = oForm.Items.Item("38");
            oMatrix = ((SAPbouiCOM.Matrix)(oItem.Specific));
            oColumns = oMatrix.Columns;
            int filas = oMatrix.RowCount;
            if (filas != 0)
            {
                for (int FIL = 0; FIL < filas; FIL++)
                {
                    oColumn = oColumns.Item("1");
                    oCell = oColumn.Cells.Item(FIL + 1);
                    oEditText = ((SAPbouiCOM.EditText)(oCell.Specific));
               //     sSec = oEditText.Value;
                    oForm.DataSources.UserDataSources.Item("txtvalor").ValueEx = Convert.ToString(filas) + " Vehiculo";
                }
            }
        }


        if ((pVal.ItemUID == "btnCol") & (pVal.FormTypeEx == "139") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == false))
        {
            oItem = oForm.Items.Item("38");
            oMatrix = ((SAPbouiCOM.Matrix)(oItem.Specific));
            oColumns = oMatrix.Columns;
           if (oMatrix.RowCount != 1)
            {
                for (int FIL = 1; FIL < oMatrix.RowCount; FIL++)
                {
                    oColumn = oColumns.Item("1");
                    oCell = oColumn.Cells.Item(FIL);
                    oEditText = ((SAPbouiCOM.EditText)(oCell.Specific));
                    //     sSec = oEditText.Value;
                    oForm.DataSources.UserDataSources.Item("txtvalor").ValueEx = Convert.ToString(FIL) + " Vehiculo";
                }
            }
        }



        if ((pVal.FormTypeEx == "139") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD) & (pVal.BeforeAction == true))
        {
            oItem = oForm.Items.Item("38");
            oMatrix = ((SAPbouiCOM.Matrix)(oItem.Specific));
            oColumns = oMatrix.Columns;
            int filas = oMatrix.RowCount;
            if (filas != 0)
            {
                for (int FIL = 0; FIL < filas; FIL++)
                {
                    oColumn = oColumns.Item("1");
                    oCell = oColumn.Cells.Item(FIL + 1);
                    oEditText = ((SAPbouiCOM.EditText)(oCell.Specific));
                    //     sSec = oEditText.Value;
                    oForm.DataSources.UserDataSources.Item("txtvalor").ValueEx = Convert.ToString(filas) + " Vehiculo";
                }
            }
        }




      

       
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





    public CalculoTrans()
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