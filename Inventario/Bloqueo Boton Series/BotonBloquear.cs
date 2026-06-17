using System;
using SAPbouiCOM;
using SAPbobsCOM;


class AddBotonBloquear
{
    private Application SBO_Application;
    private SAPbobsCOM.Company oCompany;  // <- Aquí indicamos explícitamente SAPbobsCOM
    private EventFilters oFilters;

    public AddBotonBloquear()
    {
        if (!Conectar())
        {
            SBO_Application.MessageBox("Error al conectar con la base de datos de la empresa", 1, "OK", "", "");
            System.Environment.Exit(0);
        }

        SetFilters();

        // Registrar los eventos
        SBO_Application.ItemEvent += new _IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new _IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
    }

    private bool Conectar()
    {
        try
        {
            SboGuiApi SboGuiApi = new SboGuiApi();
            string sConnectionString = Environment.GetCommandLineArgs().GetValue(1).ToString();
            SboGuiApi.Connect(sConnectionString);
            SBO_Application = SboGuiApi.GetApplication(-1);

            oCompany = (SAPbobsCOM.Company)SBO_Application.Company.GetDICompany();
            return true;
        }
        catch (Exception ex)
        {
            System.Windows.Forms.MessageBox.Show($"Error de conexión: {ex.Message}");
            return false;
        }
    }

    private void SetFilters()
    {
        oFilters = new EventFilters();

        EventFilter oFilterLoad = oFilters.Add(BoEventTypes.et_FORM_LOAD);
        oFilterLoad.AddEx("25");

        EventFilter oFilterClick = oFilters.Add(BoEventTypes.et_CLICK);
        oFilterClick.AddEx("25");

        EventFilter oFilterClose = oFilters.Add(BoEventTypes.et_FORM_CLOSE);
        oFilterClose.AddEx("25");

        SBO_Application.SetFilter(oFilters);
    }

    private void SBO_Application_ItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;

        if (pVal.FormTypeEx == "25")
        {
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && pVal.BeforeAction)
            {
                try
                {
                    Form oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);
                    oForm.Items.Item("4").Enabled = false;
                    oForm.Items.Item("4").Visible = false;
                }
                catch (Exception ex)
                {
                    SBO_Application.MessageBox($"Error al bloquear el botón: {ex.Message}", 1, "OK", "", "");
                }
            }
        }
    }

    private void SBO_Application_AppEvent(BoAppEventTypes EventType)
    {
        if (EventType == BoAppEventTypes.aet_ShutDown)
        {
            Disconnect();
            System.Environment.Exit(0);
        }
    }

    private void Disconnect()
    {
        if (oCompany != null && oCompany.Connected)
        {
            oCompany.Disconnect();
        }
    }
}
