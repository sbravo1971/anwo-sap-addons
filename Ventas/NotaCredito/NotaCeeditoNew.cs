using System;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing;
using System.Collections;
using System.ComponentModel;

class AddingMenuItems
{
    private SAPbouiCOM.Item oItem = null;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.Button oButton;
    private SAPbouiCOM.ButtonCombo oButtonCombo = null;
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm;
    private SAPbobsCOM.Recordset rss = null;

    public SAPbobsCOM.Company oCompany;
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;

    public string SQL = null;
    public string sDiscPorc;
    public string sDiscTotal;
    public string psCardCode;
 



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
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("179");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_COMBO_SELECT);
        oFilter.AddEx("179");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_VALIDATE);
        oFilter.AddEx("179");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_PRINT);
        oFilter.AddEx("179");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("179");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_RESIZE);
        oFilter.AddEx("179");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED);
        oFilter.AddEx("179");
        SBO_Application.SetFilter(oFilters);
    }



    private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;

    }

    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;

        // *************************************************************************
        //  BubbleEvent sets the behavior of SAP Business One.
        //  False means that the application will not continue processing this event.
        // *************************************************************************
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);

       


        if ((pVal.FormTypeEx == "179") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);
            oItem = oForm.Items.Item("4");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            psCardCode = oEditText.String;

            try
            {
                AsignarRecordset();
                SQL = "EXEC SPA16_UPDATE_CERRAR_FACTURAS '" + this.psCardCode + "'";
                rss.DoQuery(SQL);
                if (!rss.EoF)
                {

                }
            }
            catch
            {
                CerrarRecordSet();
            }
            finally
            { CerrarRecordSet(); }

        }


        if ((pVal.FormTypeEx == "179") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_VALIDATE) & (pVal.BeforeAction == true))
        {
            if (pVal.ItemUID == "4")
            {
                string ValCardCode = psCardCode;
                oItem = oForm.Items.Item("4");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                psCardCode = oEditText.Value;
                if (ValCardCode != psCardCode)
                {
                    if (ValCardCode != null)
                    {
                        psCardCode = ValCardCode;

                        try
                        {
                            AsignarRecordset();
                            SQL = "EXEC SPA16_UPDATE_CERRAR_FACTURAS '" + this.psCardCode + "'";
                            rss.DoQuery(SQL);
                            if (!rss.EoF)
                            {

                            }
                        }
                        catch
                        {
                            CerrarRecordSet();
                        }
                        finally
                        { CerrarRecordSet(); }
                    }
                }
            }

        }
        //*******************Nota credito**************************************************************************************
        if ((pVal.FormTypeEx == "179") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT))
        {
            oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);


            if ((pVal.ItemUID == "1") & (pVal.BeforeAction == true))
            {
                oItem = oForm.Items.Item("4");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                psCardCode = oEditText.String;
                oItem = oForm.Items.Item("1");
                oButtonCombo = ((SAPbouiCOM.ButtonCombo)(oItem.Specific));
                if (oButtonCombo.Caption == "C")
                {
                    try
                    {
                        AsignarRecordset();
                        SQL = "EXEC SPA16_UPDATE_CERRAR_FACTURAS '" + this.psCardCode + "'";
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {

                        }
                    }
                    catch
                    {
                        CerrarRecordSet();
                    }
                    finally
                    { CerrarRecordSet(); }
                    oForm.Close();
                }
            }

            if ((pVal.ItemUID == "10000330") & (pVal.BeforeAction == true))
            {
                oItem = oForm.Items.Item("4");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                psCardCode = oEditText.String;
                oItem = oForm.Items.Item("24");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                sDiscPorc = oEditText.Value;
                oItem = oForm.Items.Item("42");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                sDiscTotal = oEditText.Value;
                try
                {
                    AsignarRecordset();
                    SQL = "EXEC SPA16_UPDATE_ABRIR_FACTURAS '" + this.psCardCode + "'";
                    rss.DoQuery(SQL);
                    if (!rss.EoF)
                    {
                        
                    }
                }
                catch
                {
                    CerrarRecordSet();
                }
                finally
                { CerrarRecordSet(); }

                oItem = oForm.Items.Item("24");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.Value = sDiscPorc;

            }
        }


        if ((pVal.FormTypeEx == "179") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true))
        {
         
            if (pVal.ItemUID == "2")
            {
                try
                {
                    AsignarRecordset();
                    SQL = "EXEC SPA16_UPDATE_CERRAR_FACTURAS '" + this.psCardCode + "'";
                    rss.DoQuery(SQL);
                    if (!rss.EoF)
                    {

                    }
                }
                catch
                {
                    CerrarRecordSet();
                }
                finally
                { CerrarRecordSet(); }
                oForm.Close();
            }
        }


       
        
        //**************************************FIN NOTA CREDITO****************************************************************************
    }


    public AddingMenuItems()
        : base()
    {

        //*************************************************************
        // set SBO_Application with an initialized application object
        //*************************************************************


        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed connecting to the company's Data Base", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }

        SetFilters();
        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
       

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

    private void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
    {

        switch (EventType)
        {
            case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                System.Environment.Exit(0);
                break;
        }
    }

}
