using System;
using System.Runtime.InteropServices;
using System.Drawing;
namespace Anwo.DeudaCliente
{
    class DeudaClienteSAP
    {
        private SAPbouiCOM.Application SBO_Application;
        private SAPbobsCOM.Company oCompany;
        private SAPbouiCOM.Form oForm, oForm2, oFormAdicional, oFormAdicional2;
        private SAPbouiCOM.ComboBox oComboBox = null;
        private SAPbouiCOM.EditText oEditText = null;
        private SAPbouiCOM.Grid oGrid;
        private SAPbouiCOM.EventFilters oFilters;
        private SAPbouiCOM.EventFilter oFilter;
        private SAPbouiCOM.EditTextColumn EdiColGrid = null;
        private SAPbobsCOM.Recordset rss = null;
        private SAPbouiCOM.Item oItem = null;
        private SAPbouiCOM.ProgressBar oProgBar;

        public int ColorBeige = 0;
        public int ColorVerde = 0;
        public int ColorRojo = 0;
        public int ColorAzul = 0;
       
        public string SQL = null;
        public string FechaCorte = null;
        public string ClienteC = null;
        public int ColumnaGrilla = 0;
        public string UsuarioC = null;
        public string Tabla = null;
        public string TituloGrilla = null;
        public string CodigoSN = null;
        public string DSocio = null;
        public string DescripcionSN = null;
        public string TipoMenu = null;
        public string ProcesoSql = null;
        public string TSocio = null;

        private void SetApplication()
        {
            var sboGuiApi = new SAPbouiCOM.SboGuiApi();
            string sConnectionString = Environment.GetCommandLineArgs().GetValue(1).ToString();
            sboGuiApi.Connect(sConnectionString);
            SBO_Application = sboGuiApi.GetApplication(-1);
        }

        private bool Conectar()
        {
            try
            {
                SetApplication();
                oCompany = (SAPbobsCOM.Company)SBO_Application.Company.GetDICompany();
                return true;
            }
            catch
            {
                // OJO: si SBO_Application no quedó listo, esto podría fallar.
                try { SBO_Application?.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", ""); } catch { }
                return false;
            }
        }

        #region menuentrada


        private void AddMenuItems()
        {
            _ = SBO_Application.Menus;
            SAPbouiCOM.MenuCreationParams oCreationPackage = (SAPbouiCOM.MenuCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams);
            try
            {
                string Path = System.Windows.Forms.Application.StartupPath;
                SAPbouiCOM.MenuItem oMenuItem = SBO_Application.Menus.Item("43535");
               
                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
                oCreationPackage.UniqueID = "Mnu_DeudaCliente";
                oCreationPackage.String = "Informe deuda cliente";
                oCreationPackage.Enabled = true;
                oCreationPackage.Position = oMenuItem.SubMenus.Count + 1;
                SAPbouiCOM.Menus oMenus = oMenuItem.SubMenus;
                oMenus.AddEx(oCreationPackage);
                oMenuItem = SBO_Application.Menus.Item("Mnu_DeudaCliente");
                oMenus = oMenuItem.SubMenus;
                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                oCreationPackage.UniqueID = "DeudaCliente";
                oCreationPackage.String = "Informe deuda cliente";
                oMenus.AddEx(oCreationPackage);



            }
            catch
            {
                //     SBO_Application.MessageBox(ex + "Add.on Cargado con exito", 1, "Ok", "", "");
            }

        }
        
        #endregion
        #region llamada al formulario
        private void AddFormXML(ref string formulario)
        {
            if (formulario == "DeudaCliente.xml")
            {
                if (oForm2 == null)
                {
                }
                else
                {
                    oForm2.Close();
                }

            }

            string Path = System.Windows.Forms.Application.StartupPath;
            //      Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
            string xmlData;
            System.Xml.XmlDocument oXML = new System.Xml.XmlDocument();
            //oXML.Load(Path + formulario);
            oXML.Load(Path + "\\" + formulario);
            xmlData = oXML.InnerXml.ToString();
            SAPbouiCOM.FormCreationParams oCreationPackage1 = (SAPbouiCOM.FormCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams);


            oCreationPackage1.XmlData = xmlData;

            oForm = SBO_Application.Forms.AddEx(oCreationPackage1);

            if (formulario == "DeudaCliente.xml")
            {
                oForm = oForm;
                oForm.Freeze(true);
                try
                {
                    ColorBeige = Color.Beige.R | (Color.Beige.G << 8) | (Color.Beige.B << 16);
                    ColorRojo = Color.Red.R | (Color.Red.G << 8) | (Color.Red.B << 16);
                    ColorVerde = Color.LimeGreen.R | (Color.LimeGreen.G << 8) | (Color.LimeGreen.B << 16);
                    ColorAzul = Color.Azure.R | (Color.Azure.G << 18) | (Color.Azure.B << 16);
                    oForm.DataSources.UserDataSources.Add("FechaC", SAPbouiCOM.BoDataType.dt_DATE, 20);
                    oForm.DataSources.UserDataSources.Add("TSocio", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 10);
                    oForm.DataSources.UserDataSources.Add("CEJECUTIVO", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                    oForm.DataSources.UserDataSources.Add("Texto", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                    oForm.DataSources.UserDataSources.Add("Cliente", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 254);
                    oForm.DataSources.UserDataSources.Add("ClienteN", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 254);
                    AsignarRecordset();
                    oItem = oForm.Items.Item("TSocio");
                    oComboBox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                    oComboBox.DataBind.SetBound(true, "", "TSocio");
                    oComboBox.ValidValues.Add("", "");
                    SQL = "EXEC SBO_DEUDASN_SP_TIPOSOCIONEGOCIO";
                    rss.DoQuery(SQL);
                    while (!rss.EoF)
                    {
                        oComboBox.ValidValues.Add(Convert.ToString(rss.Fields.Item("Tipo Cliente").Value), Convert.ToString(rss.Fields.Item("Descripción").Value));
                        rss.MoveNext();
                    }
                    CerrarRecordSet();


                    AsignarRecordset();
                    oItem = oForm.Items.Item("CEJECUTIVO");
                    oComboBox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                    oComboBox.DataBind.SetBound(true, "", "CEJECUTIVO");
                    oComboBox.ValidValues.Add("", "");
                    SQL = "EXEC SBO_DEUDASN_SP_EJECUTIVOCOBRANZA";
                    rss.DoQuery(SQL);
                    while (!rss.EoF)
                    {
                        oComboBox.ValidValues.Add(Convert.ToString(rss.Fields.Item("Descripción").Value), Convert.ToString(rss.Fields.Item("Ejecutivo de cobranza").Value));
                        rss.MoveNext();
                    }
                    CerrarRecordSet();


                    oItem = oForm.Items.Item("Texto");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "Texto");



                    oItem = oForm.Items.Item("FechaC");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "FechaC");

                    oForm.Items.Item("Texto").Visible = false;


                    UsuarioC = oCompany.UserName;
                    Tabla = "Temp" + UsuarioC;

                    SAPbouiCOM.ChooseFromListCollection cflCollection = oForm.ChooseFromLists;
                    SAPbouiCOM.ChooseFromListCreationParams cflParams = (SAPbouiCOM.ChooseFromListCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                    cflParams.MultiSelection = false;
                    cflParams.ObjectType = "2";
                    cflParams.UniqueID = "Cliente";
                    SAPbouiCOM.ChooseFromList cfl = cflCollection.Add(cflParams);
                    SAPbouiCOM.Conditions oConditions = cfl.GetConditions();
                    SAPbouiCOM.Condition oCond = oConditions.Add();
                    oCond.Alias = "CardType";
                    oCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    oCond.CondVal = "C";
                    cfl.SetConditions(oConditions);


                    oItem = oForm.Items.Item("Cliente");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "Cliente");
                    oEditText.ChooseFromListUID = "Cliente";
                    oEditText.ChooseFromListAlias = "CardCode";

                    oItem = oForm.Items.Item("ClienteN");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "ClienteN");
                    //     ;
                }
                catch (Exception ex)
                { oForm.Freeze(false); }
                finally
                { oForm.Freeze(false); }



            }
        }
        #endregion

        private void AddFormXMLAdicional(ref string formulario)
        {
            if (formulario == "Adicional.xml")
            {
                if (oFormAdicional2 != null)
                {
                    oFormAdicional2.Close();
                    string Path = System.Windows.Forms.Application.StartupPath;
                    //      Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
                    string xmlData;
                    System.Xml.XmlDocument oXML = new System.Xml.XmlDocument();
                    //oXML.Load(Path + formulario);
                    oXML.Load(Path + "\\" + formulario);
                    xmlData = oXML.InnerXml.ToString();
                    SAPbouiCOM.FormCreationParams oCreationPackage1 = null;
                    oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
                    oCreationPackage1.XmlData = xmlData;
                    oFormAdicional = SBO_Application.Forms.AddEx(oCreationPackage1);
                }
                else
                {

                    string Path = System.Windows.Forms.Application.StartupPath;
                    //      Path = Path.Remove(Path.Length - 9, 9);// {COMENTARIAR AL HACER INSTALADOR}
                    string xmlData;
                    System.Xml.XmlDocument oXML = new System.Xml.XmlDocument();
                    //oXML.Load(Path + formulario);
                    oXML.Load(Path + "\\" + formulario);
                    xmlData = oXML.InnerXml.ToString();
                    SAPbouiCOM.FormCreationParams oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
                    oCreationPackage1.XmlData = xmlData;
                    oFormAdicional = SBO_Application.Forms.AddEx(oCreationPackage1);
                }

            }






            if (formulario == "Adicional.xml")
            {
                oFormAdicional = oFormAdicional;
                oFormAdicional.Freeze(true);
                try
                {

                    oFormAdicional.DataSources.UserDataSources.Add("SocioN", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 200);
                    oFormAdicional.DataSources.UserDataSources.Add("Menu", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 254);

                    oFormAdicional.Items.Item("SocioN").FontSize = 16;
                    oItem = oFormAdicional.Items.Item("SocioN");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "SocioN");
                    oFormAdicional.DataSources.UserDataSources.Item("SocioN").ValueEx = CodigoSN + " - " + DescripcionSN;


                    oFormAdicional.Items.Item("Menu").FontSize = 16;
                    oItem = oFormAdicional.Items.Item("Menu");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "Menu");
                    oFormAdicional.DataSources.UserDataSources.Item("SocioN").ValueEx = TituloGrilla;


                    oForm.Items.Item("Adicional").Enabled = false;
                    oItem = oForm.Items.Item("Adicional");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    oGrid.DataTable.ExecuteQuery("" + ProcesoSql + " '" + FechaCorte + "','" + CodigoSN + "','" + TipoMenu + "','" + Tabla + "'");
                    oItem = oForm.Items.Item("Adicional");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    for (int COL = 0; COL < oGrid.Columns.Count; COL++)
                    {
                        if (COL == 6)
                        {
                            oGrid.Columns.Item(COL).RightJustified = true;
                            EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                            EdiColGrid.TitleObject.Sortable = true;
                            EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                            oGrid.CommonSetting.SeparateLine(3, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                        }
                    }

                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "13";

                    oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                }
                catch (Exception ex)
                { oFormAdicional.Freeze(false); }
                finally
                { oFormAdicional.Freeze(false); }

            }

        }





        private void SetFilters()
        {
            oFilters = new SAPbouiCOM.EventFilters();
            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MENU_CLICK);
            oFilter.AddEx("DeudaCliente");


            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST);
            oFilter.AddEx("DeudaCliente");
            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED);
            oFilter.AddEx("DeudaCliente");
            oFilter.AddEx("Adicional");
            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
            oFilter.AddEx("DeudaCliente");
            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_COMBO_SELECT);
            oFilter.AddEx("DeudaCliente");
            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
            oFilter.AddEx("DeudaCliente");
            oFilter.AddEx("Adicional");
            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
            oFilter.AddEx("DeudaCliente");
            oFilter.AddEx("Adicional");
            SBO_Application.SetFilter(oFilters);

        }


        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.BoEventTypes EventEnum = pVal.EventType;
            oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);



            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST) & (pVal.ItemUID == "Cliente") & (pVal.BeforeAction == false))
            {
                try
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
                        try
                        {
                            oForm.DataSources.UserDataSources.Item("ClienteN").ValueEx = System.Convert.ToString(oDataTable.GetValue(1, 0));
                            oForm.DataSources.UserDataSources.Item("Cliente").ValueEx = System.Convert.ToString(oDataTable.GetValue(0, 0));
                        }
                        catch (Exception ex)
                        {
                        }
                    }
                }
                catch
                { }
                finally
                {

                }
            }

            if ((pVal.FormTypeEx == "Adicional") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED) & (pVal.ColUID == "Nro Interno"))
            {
                // string valor = oGrid.DataTable.Columns.Item("Adicional").Cells.Item(pVal.Row).Value;

                oItem = oForm.Items.Item("Adicional");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                string tipo = Convert.ToString(oGrid.DataTable.Columns.Item(5).Cells.Item(pVal.Row).Value);
                string Numero = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(pVal.Row).Value);
                if (tipo == "14")
                {
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "14";
                    /*
                         SBO_Application.ActivateMenuItem("2055");
                         oForm = SBO_Application.Forms.GetForm("179", -1);
                         oForm.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE;
                         oItem = oForm.Items.Item("8");
                         oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                         oEditText.Value = Numero;
                         oForm.Items.Item("1").Click(0);
                     * */
                }
                if (tipo == "24")
                {
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "24";
                }
                if (tipo == "30")
                {
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "30";
                }

                if (tipo == "46")
                {
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "46";
                }

                if (tipo == "13")
                {
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "13";
                }
            }


            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT) & (pVal.ItemUID == "TSocio"))
            {
                oItem = oForm.Items.Item("TSocio");
                oComboBox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                TSocio = oComboBox.Value;
                DSocio = oComboBox.Selected.Description;
            }

            if ((pVal.Row != -1) & (pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "GDeuda") & (pVal.Before_Action == true))
            {
                ColumnaGrilla = pVal.Row;
                TituloGrilla = pVal.ColUID;


                oItem = oForm.Items.Item("GDeuda");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

                for (int row = 0; row < oGrid.Rows.Count; row++)
                {
                    bool Activo = oGrid.Rows.IsSelected(row);
                    if (Activo)
                    {
                        int posicion = oGrid.GetDataTableRowIndex(pVal.Row);
                        row = 999999999;
                        if (posicion >= 0)
                        { ColumnaGrilla = posicion; }
                    }
                }
                AsignarRecordset();

                rss.DoQuery("EXEC SBO_DEUDASN_SP_Menu_Informe_Deuda '" + TituloGrilla + "'");
                if (!rss.EoF)
                {
                    TipoMenu = Convert.ToString(rss.Fields.Item("Tipo").Value);
                    ProcesoSql = Convert.ToString(rss.Fields.Item("Proceso").Value);
                    oItem = oForm.Items.Item("GDeuda");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    CodigoSN = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(ColumnaGrilla).Value);
                    DescripcionSN = Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(ColumnaGrilla).Value);

                    string temp_string_aux = "Adicional.xml";
                    AddFormXMLAdicional(ref temp_string_aux);
                    oFormAdicional2 = oFormAdicional;
                    oFormAdicional2.Visible = true;
                }
                CerrarRecordSet();
            }

            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "Limpiar") & (pVal.Before_Action == true))
            {

                oForm.DataSources.UserDataSources.Item("TSocio").ValueEx = null;
                oForm.DataSources.UserDataSources.Item("FechaC").ValueEx = null;
                oForm.DataSources.UserDataSources.Item("Cliente").ValueEx = null;
                oForm.DataSources.UserDataSources.Item("ClienteN").ValueEx = null;
                oForm.DataSources.UserDataSources.Item("CEJECUTIVO").ValueEx = null;
                oItem = oForm.Items.Item("GDeuda");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                oGrid.DataTable.Clear();


            }

            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "Ejecutar") & (pVal.Before_Action == true))
            {

                oForm.Items.Item("Texto").Visible = true;
                oForm.DataSources.UserDataSources.Item("Texto").ValueEx = "Generando la consulta al servidor,puede durar unos minutos....";

                if ((oForm.DataSources.UserDataSources.Item("TSocio").ValueEx.Equals(null)) & (oForm.DataSources.UserDataSources.Item("Cliente").ValueEx.Equals("")))
                {
                    SBO_Application.MessageBox("Debe asignar un tipo de socio de negocio", 1, "Ok", "", "");
                    return;
                }


                FechaCorte = oForm.DataSources.UserDataSources.Item("FechaC").ValueEx;

                if ((oForm.DataSources.UserDataSources.Item("CEJECUTIVO").ValueEx.Equals(null)) & (oForm.DataSources.UserDataSources.Item("Cliente").ValueEx.Equals("")))
                {
                    SBO_Application.MessageBox("Debe seleccionar opcion en Ejecutivo", 1, "Aceptar", "", "");
                    return;
                }

                if ((oForm.DataSources.UserDataSources.Item("FechaC").ValueEx.Equals(null)) || (oForm.DataSources.UserDataSources.Item("FechaC").ValueEx.Equals("")))
                {
                    SBO_Application.MessageBox("Debe asignar una fecha de corte", 1, "Aceptar", "", "");
                    return;
                }

                try
                {




                    oForm.Freeze(true);
                    oForm.Items.Item("GDeuda").Enabled = false;
                    oItem = oForm.Items.Item("GDeuda");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


                    switch (DSocio)
                    {
                        case "Todos":
                            DSocio = "1";
                            break;
                        default:
                            DSocio = "2";
                            break;

                    }

                    if (oForm.DataSources.UserDataSources.Item("Cliente").ValueEx != "")
                    {
                        DSocio = "0";
                    }
                    string XXX = "EXEC	SBO_DEUDASN_SP_DeudaCH03 '" + oForm.DataSources.UserDataSources.Item("FechaC").ValueEx + "'" + ",'" + Tabla + "'" + ",'" + oForm.DataSources.UserDataSources.Item("Cliente").ValueEx + "'" + "," + DSocio + ",'" + oForm.DataSources.UserDataSources.Item("CEJECUTIVO").ValueEx + "'";
                    oGrid.DataTable.ExecuteQuery("EXEC	SBO_DEUDASN_SP_DeudaCH03 '" + oForm.DataSources.UserDataSources.Item("FechaC").ValueEx + "'" + ",'" + Tabla + "'" + ",'" + oForm.DataSources.UserDataSources.Item("Cliente").ValueEx + "'" + "," + DSocio + ",'" + oForm.DataSources.UserDataSources.Item("CEJECUTIVO").ValueEx + "'");
                    oItem = oForm.Items.Item("GDeuda");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    oProgBar = SBO_Application.StatusBar.CreateProgressBar("Generando la consulta al servidor,puede durar unos minutos....", oGrid.Columns.Count, false);

                    for (int COL = 0; COL < oGrid.Columns.Count; COL++)
                    {
                        oProgBar.Value = COL;

                        try
                        {
                            if (COL == 0)
                            {
                                oGrid.Columns.Item(COL).Width = 80;
                            }

                            if ((COL >= 2) && (COL <= 25))
                            {
                                oGrid.Columns.Item(COL).RightJustified = true;
                            }
                            if ((COL >= 27) && (COL <= 29))
                            {
                                oGrid.Columns.Item(COL).RightJustified = true;
                            }
                            oGrid.Columns.Item(COL).Editable = false;
                            EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                            EdiColGrid.TitleObject.Sortable = true;
                            EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                            oGrid.CommonSetting.SeparateLine(3, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);

                        }
                        catch (Exception ex)
                        { }
                    }
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.LinkedObjectType = "2";

                    oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                }
                catch (Exception ex)
                {
                    SBO_Application.MessageBox(ex + "Error en la Carga de la deuda", 1, "Ok", "", "");
                    oForm.Freeze(false);
                }
                finally
                {
                    oForm.Freeze(false);
                    oForm.DataSources.UserDataSources.Item("Texto").ValueEx = null;
                    oForm.Items.Item("Texto").Visible = false;
                }
                oProgBar.Value = 2;
                oProgBar.Stop();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
            }



            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "Limpiar") & (pVal.Before_Action == true))
            {
                try
                {
                    oForm.Freeze(true);
                    oItem = oForm.Items.Item("GDeuda");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    oGrid.DataTable.Clear();
                    oForm.DataSources.UserDataSources.Item("FechaC").ValueEx = null;
                    oForm.Freeze(false);
                }
                catch 
                { }

            }

            if ((pVal.FormTypeEx == "Adicional") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
            {
                oFormAdicional2 = null;
            }

            if ((pVal.FormTypeEx == "Adicional") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
            {
                oFormAdicional2 = oFormAdicional;


            }

            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
            {
                oForm2 = null;
            }

            if ((pVal.FormTypeEx == "DeudaCliente") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
            {
                oForm2 = oForm;
            }
        }



        private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {


            BubbleEvent = true;


            if ((pVal.MenuUID == "DeudaCliente") & (pVal.BeforeAction == true))
            {
                string temp_string = "DeudaCliente.xml";
                AddFormXML(ref temp_string);

                oForm2 = oForm;
                oForm2.Visible = true;
            }

        }


        private void CerrarRecordSet()
        {
            if (rss != null) //Liberamos el Recordset haya habido o no excepción
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rss);
        }

        private void AsignarRecordset()
        {
            rss = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
            SQL = null;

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


        public DeudaClienteSAP()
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
}

