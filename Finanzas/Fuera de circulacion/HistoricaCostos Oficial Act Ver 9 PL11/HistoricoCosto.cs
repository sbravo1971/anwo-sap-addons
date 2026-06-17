using System;
using System.Windows.Forms;
using System.Drawing;
using System.Collections;
using System.ComponentModel;


class HistoricoCostoSAP
{
    public string SQL, SQL1, Empresa = null;
    private SAPbobsCOM.Recordset rss, rss1 = null;
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm, oFormCosto;
    public SAPbobsCOM.Company oCompany;
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;
    private SAPbouiCOM.Item oItem = null;
    private SAPbouiCOM.Item oItemAux = null;
    private SAPbouiCOM.Button oButon = null;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.Column oColumn = null;
    private SAPbouiCOM.Columns oColumns;
    private SAPbouiCOM.Grid oGrid;
    public string s_Mensaje;
    public string Fecha = null;
    public string ItemCode = null;
    public string UltCosto = null;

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


    private void Disconnect()
    {

        int ret;
        string errStr;

        if (oCompany.Connected)
        {
            oCompany.Disconnect();
        }

    }

    private void SetFilters()
    {
        oFilters = new SAPbouiCOM.EventFilters();
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
        oFilter.AddEx("Costos");
        oFilter.AddEx("150");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("150");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("150");
        oFilter.AddEx("Costos");
        SBO_Application.SetFilter(oFilters);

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


    private void AddFormXML(ref string formulario)
    {

        if (formulario == "Costos.xml")
        {
            if (oFormCosto != null)
            {
                oFormCosto.Close();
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

        if (formulario == "Costos.xml")
        {
            try
            {
                oForm = oForm;
                oForm.Visible = true;
                oForm.Freeze(true);


               
                    UltCosto = null;
                    Fecha = null;

                    try
                    {
                        AsignarRecordset();
                        SQL = "EXEC SPA13_COSTOSHISTORICOSULTIMOCOSTO '" + ItemCode + "'";

                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            rss.MoveFirst();
                            Fecha = Convert.ToString(rss.Fields.Item("FECHA").Value);
                            UltCosto = Convert.ToString(rss.Fields.Item("COSTO").Value);
                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }

                    finally
                    { CerrarRecordSet(); }

                    bool btxtFecha = string.IsNullOrEmpty(Fecha.Trim());
                    bool btxtUltCosto = string.IsNullOrEmpty(UltCosto.Trim());
                    if ((btxtFecha) && (btxtUltCosto))
                    {
                        UltCosto = "0";
                        Fecha = "00/00/0000";
                    }



                    oItem = oForm.Items.Item("FechEdit");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.String = Fecha.Substring(0, 10);

                    oItem = oForm.Items.Item("ValEdit");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.String = UltCosto;


                    try
                    {
                        oForm.Items.Item("GDETALLE").AffectsFormMode = true;
                        oForm.Items.Item("GDETALLE").Enabled = false;
                        oItem = oForm.Items.Item("GDETALLE");
                        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


                        oGrid.DataTable.ExecuteQuery("EXEC SPA13_COSTOSHISTORICOSDATOSPRODUCTO '" + ItemCode + "'");
                        oItem = oForm.Items.Item("GDETALLE");
                        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                        oGrid.Columns.Item(0).Width = 100;
                        oGrid.Columns.Item(1).Width = 90;
                        oGrid.Columns.Item(2).Width = 90;
                        oGrid.Columns.Item(3).Width = 120;
                        oGrid.Columns.Item(0).Editable = false;
                        oGrid.Columns.Item(1).Editable = false;
                        oGrid.Columns.Item(2).Editable = false;
                        oGrid.Columns.Item(3).Editable = false;
                        oGrid.Columns.Item(0).TitleObject.Caption = "Articulo";
                        oGrid.Columns.Item(1).TitleObject.Caption = "Costo Pesos";
                        oGrid.Columns.Item(2).TitleObject.Caption = "Costo US";
                        oGrid.Columns.Item(3).TitleObject.Caption = "Fecha Ult. Costo";
                    }

                    catch (Exception ex)
                    {
                        oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                        oForm.Freeze(false);
                    }

                    finally
                    {
                    }
                    oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                    oFormCosto = oForm;
                    oForm.Freeze(false);
                
            }

            catch
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }
        }
    }


    private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
    }

    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;

        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);

        if ((pVal.FormTypeEx == "Costos") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.Before_Action == true))
        {
            oFormCosto = null;
            
        }

      


        if ((pVal.FormTypeEx == "Costos") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oFormCosto = oForm;

        }
        if ((pVal.FormTypeEx == "150") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            SAPbouiCOM.Button oStat = null;
            oItemAux = oForm.Items.Item("2");
            oItem = oForm.Items.Add("Val_UC", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            oItem.Left = oItemAux.Left + oItemAux.Width + 2;
            oItem.Top = oItemAux.Top;
            oItem.Width = oItemAux.Width;
            oItem.Height = oItemAux.Height;

            oStat = ((SAPbouiCOM.Button)(oItem.Specific));
            oStat.Caption = "Costos";
        }



        if ((pVal.FormTypeEx == "150") & (pVal.ItemUID == "Val_UC") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true))
        {
           
                oItem = oForm.Items.Item("5");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                ItemCode = oEditText.String;
                if (ItemCode != "")
                {
                    string temp_string1 = "Costos.xml";
                    AddFormXML(ref temp_string1);
                }
        }
      
    }




    public HistoricoCostoSAP()
        : base()
    {
        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed connecting to the company's Data Base", 1, "Ok", "", "");
            System.Environment.Exit(0);
        }
        SetFilters();
        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
        if (s_Mensaje == "Ingreso")
        {
            SBO_Application.MessageBox("Verifiquemos si", 1, "Ok", "", "");
        }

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

