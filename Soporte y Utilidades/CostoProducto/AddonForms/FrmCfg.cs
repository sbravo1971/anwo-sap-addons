using Utiles;
using SAPbouiCOM;
using SAPbobsCOM;
using System;
using System.Xml;
using System.Net;
using System.Linq;


namespace CostoProducto.AddonForms
{
   
    internal static class FrmCfg
    {
        public static SAPbouiCOM.Item oItem = null;
        public static SAPbouiCOM.ComboBox oComboBox = null;

        public const string sqlQuery = @" SELECT T0.""DocEntry"" AS ""DOCENTRY"", T0.""ObjType"" AS ""OBJETO"", T1.""USER_CODE"" AS ""USUARIO"" 
                                          FROM ""ORDR"" T0 INNER JOIN 
                                               ""OUSR"" T1 ON T0.""UserSign"" = T1.""USERID"",
                                               ""@IVS_CFG"" T2 
                                          WHERE T2.""U_17_1"" = 'Y' AND T0.""U_IVS_DOCKEY"" IS NULL AND T0.""DocStatus"" = 'O'

                                          UNION ALL

                                          SELECT T0.""DocEntry"" AS ""DOCENTRY"", T0.""ObjType"" AS ""OBJETO"", T1.""USER_CODE"" AS ""USUARIO"" 
                                          FROM ""OINV"" T0 INNER JOIN 
                                               ""OUSR"" T1 ON T0.""UserSign"" = T1.""USERID"",
                                               ""@IVS_CFG"" T2 
                                         WHERE  T2.""U_17_2"" = 'Y' AND T0.""U_IVS_DOCKEY"" IS NULL AND T0.""isIns"" = 'Y';";
        private static class FormDesign
        {

            public static SAPbouiCOM.EditText oEdit = null;
            public const string FormMenu = "wms.01";
            public const string FormType = "cfg";
            public const string BttOK = "1";
            public const string BttVer = "Item_17";
            public const string BttCan = "Item_18";
            public const string BttCancel = "2";
            public const string TxtUsr = "3";
            public const string TxtPwd = "4";
            public const string TxtUrl = "5";
            public const string BttTestCn = "6";
            public const string Chk17_1 = "17_1";
            public const string Chk17_2 = "17_2";
            public const string Chk17_3 = "17_3";
            public const string Chk125_1 = "125_1";
            public const string Chk125_3 = "125_3";
            public const string Chk202_1 = "202_1";
            public const string Chk202_3 = "202_3";
            public const string Chk22_1 = "22_1";
            public const string Chk22_2 = "22_2";
            public const string Chk234_1 = "234_1";
            public const string Item_14 = "14";
            public const string Item_33 = "33";
            public const string Item_24 = "Item_24";
            public const string Item_23 = "Item_22";
            public const string Item_25 = "Item_25";
            public const string Item_8 = "8";
            public const string Item_11 = "11";
            public const string Combo0 = "Item_0";
            public const string Item_0 = "0";
            public const string Combo35 = "Item_35";
            public const string Item_35 = "35";
            public const string Item_21 = "21";
            public const string Item_28 = "28";
            public const string Item_29 = "29";
            public const string Item_37 = "37";
            public const string Item_38 = "38";
            public const string Item_39 = "39";
            public const string Item_40 = "40";
        }
       

        internal static void FormLoad(ref MenuEvent oMenuEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
        bBubbleEvent = true;
        if (oMenuEvent.MenuUID == FormDesign.FormMenu && !oMenuEvent.BeforeAction)
        {
            try
            {
                CreateAndLoadForm(sbo_application,  sbo_company);
            }
            catch (Exception e)
            {
                sbo_application.MessageBox(e.Message);
            }
        }
    }

    private static void CreateAndLoadForm(SAPbouiCOM.Application sbo_application, SAPbobsCOM.Company sbo_company)
    {
        var formCreationPackage = (FormCreationParams)sbo_application.CreateObject(BoCreatableObjectType.cot_FormCreationParams);
        formCreationPackage.UniqueID = Tools.Random().ToString();
        formCreationPackage.XmlData = GetFormXmlData();

        var oForm = sbo_application.Forms.AddEx(formCreationPackage);
        LoadFormData(oForm, sbo_company, sbo_application);
        CustomizeFormItems(oForm);
        oForm.Visible = true;
    }

    private static string GetFormXmlData()
    {
        var contenidoArchivo = Properties.Resources.ResourceManager.GetString(FormDesign.FormType);
        var xmlFormulario = new XmlDocument();
        xmlFormulario.LoadXml(contenidoArchivo);
        return xmlFormulario.InnerXml;
    }

        private static void LoadFormData(Form oForm, SAPbobsCOM.Company sbo_company,SAPbouiCOM.Application sbo_application)
        {


            var oUDT = sbo_company.UserTables.Item("IVS_CFG");
            if (oUDT.GetByKey("1"))
            {
                SetUserDataSource(oForm, FormDesign.TxtUsr, oUDT, "U_UserName");
                SetUserDataSource(oForm, FormDesign.TxtPwd, oUDT, "U_Password", decode: true);
                SetUserDataSource(oForm, FormDesign.TxtUrl, oUDT, "U_Url");
                SetUserDataSource(oForm, FormDesign.Chk17_1, oUDT, "U_17_1");
                SetUserDataSource(oForm, FormDesign.Chk17_2, oUDT, "U_17_2");
                SetUserDataSource(oForm, FormDesign.Chk17_3, oUDT, "U_17_3");
                SetUserDataSource(oForm, FormDesign.Chk125_1, oUDT, "U_125_1");
                SetUserDataSource(oForm, FormDesign.Chk125_3, oUDT, "U_125_3");
                SetUserDataSource(oForm, FormDesign.Chk202_1, oUDT, "U_202_1");
                SetUserDataSource(oForm, FormDesign.Chk202_3, oUDT, "U_202_3");
                SetUserDataSource(oForm, FormDesign.Chk22_1, oUDT, "U_22_1");
                SetUserDataSource(oForm, FormDesign.Chk22_2, oUDT, "U_22_2");
                SetUserDataSource(oForm, FormDesign.Chk234_1, oUDT, "U_234_1");
                SetUserDataSource(oForm, FormDesign.Item_14, oUDT, "U_IvsValFac");
                SetUserDataSource(oForm, FormDesign.Item_33, oUDT, "U_IvsTipCal");
                SetUserDataSource(oForm, FormDesign.Item_8, oUDT, "U_IvsUniSys");
                SetUserDataSource(oForm, FormDesign.Item_11, oUDT, "U_IvsUniCli");
                SetUserDataSource(oForm, FormDesign.Item_0, oUDT, "U_IvsForCon");
                SetUserDataSource(oForm, FormDesign.Item_35, oUDT, "U_IvsTipCli");
                SetUserDataSource(oForm, FormDesign.Item_21, oUDT, "U_IvsConStd");
                SetUserDataSource(oForm, FormDesign.Item_28, oUDT, "U_IvsConPer");
                SetUserDataSource(oForm, FormDesign.Item_29, oUDT, "U_IvsUsaSuc");
                SetUserDataSource(oForm, FormDesign.Item_37, oUDT, "U_IvsNomEmp");
                SetUserDataSource(oForm, FormDesign.Item_38, oUDT, "U_IvsTipSap");
                SetUserDataSource(oForm, FormDesign.Item_39, oUDT, "U_IvsVerSap");
                SetUserDataSource(oForm, FormDesign.Item_40, oUDT, "U_IvsC01Sap");



                try
                {
                    // Handle first combo box
                    var comboBox = (ComboBox)oForm.Items.Item("Item_0").Specific;
                    string selectedValue = comboBox.Selected?.Value;  // Use safe navigation operator



                    if (string.IsNullOrEmpty(selectedValue) || selectedValue == "0")
                    {
                        ActivateFieldsType0(oForm);
                        DeactivateFieldsType1(oForm);
                    }
                    else if (selectedValue == "1")
                    {
                        ActivateFieldsType1(oForm);
                        DeactivateFieldsType0(oForm);
                    }

                    comboBox = (ComboBox)oForm.Items.Item("Item_35").Specific;
                    selectedValue = comboBox.Selected?.Value;  // Operador de navegación segura

                    // Asegúrate de que comboBox.Selected no sea null antes de proceder
                    if (comboBox.Selected != null)
                    {
                        ProcessComboBoxSelection(comboBox, oForm);
         //               DeactivateFieldsType350(oForm);
              //          DeactivateFieldsType351(oForm);
                    }
                    else
                    {
                        Console.WriteLine("El elemento seleccionado en Item_35 es null.");
                    }




                    if (sbo_company.Connected)
                    {
                        // Obtener el nombre de la empresa
                        string companyName = sbo_company.CompanyName;
                        oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_37}").ValueEx = sbo_company.CompanyName;
                        // Obtener la versión de SAP
                        int sapVersion = sbo_company.Version;
                        oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_39}").ValueEx = sapVersion.ToString();
                        // Formatear la información
                        CompanyService companyService = sbo_company.GetCompanyService();
                        AdminInfo adminInfo = companyService.GetAdminInfo();
                        bool branchesEnabled = adminInfo.EnableBranches == BoYesNoEnum.tYES;
                        // Verificar si la opción de sucursales está habilitada
                        comboBox = (ComboBox)oForm.Items.Item("Item_29").Specific;
                        comboBox.Select(branchesEnabled ? "1" : "0", BoSearchKey.psk_ByValue);
                        oForm.Items.Item("Item_29").Enabled = true;
                        SAPbobsCOM.BoDataServerTypes dbServerType = sbo_company.DbServerType;
                        // Evaluar el tipo de servidor de base de datos
                        string databaseType;
                        switch (dbServerType)
                        {
                            case BoDataServerTypes.dst_HANADB:
                                databaseType = "SAP HANA";
                                break;
                            default:
                                databaseType = "SAP SQL ";
                                break;
                        }
                        oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_38}").ValueEx = databaseType;
                    }
                    else
                    {
                        Console.WriteLine("No se pudo conectar a la empresa.");
                    }




                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error handling combo boxes: " + ex.Message);
                }



            }
            else
            {
                ResetUserDataSources(oForm);
            }

            SAPbouiCOM.Item oItem = oForm.Items.Item("Item_23");
            SAPbouiCOM.Folder oFolder = (SAPbouiCOM.Folder)oItem.Specific;
            // Seleccionamos el primer Folder por defecto
            oFolder.Select();

            



        }


        private static void ActivateFieldsType350(Form oForm)
        {
            oForm.Items.Item("Item_21").Enabled = true;

            if (string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx))
            {
                oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx = sqlQuery;
            }
            // Add more items to activate as needed
        }

        // Function to deactivate fields for type 0
        private static void DeactivateFieldsType350(Form oForm)
        {
            if (oForm.Items.Item("Item_21").Enabled)
            {
               
                oItem = oForm.Items.Item("Item_28");
                SAPbouiCOM.EditText   oEdit = (SAPbouiCOM.EditText)(oItem.Specific);
                oEdit.Active = true;

                oForm.Items.Item("Item_21").Enabled = false;

              
            }
            //oForm.Items.Item("Item_21").Enabled = false;
            // Add more items to deactivate as needed
        }

        // Function to activate fields for type 1
        private static void ActivateFieldsType351(Form oForm)
        {

            oForm.Items.Item("Item_28").Enabled = true;
            // Add more items to activate as needed
        }

        // Function to deactivate fields for type 1
        private static void DeactivateFieldsType351(Form oForm)
        {
            oItem = oForm.Items.Item("Item_21");
            SAPbouiCOM.EditText oEdit = (SAPbouiCOM.EditText)(oItem.Specific);
            oEdit.Active = true;

             oForm.Items.Item("Item_28").Enabled = false;
            // Add more items to deactivate as needed
        }



        private static void ActivateFieldsType0(Form oForm)
        {
            oForm.Items.Item("Item_8").Enabled = true;
            oForm.Items.Item("Item_11").Enabled = true;
            oForm.Items.Item("Item_14").Enabled = true;
            oForm.Items.Item("Item_33").Enabled = true;
            // Add more items to activate as needed
        }

        // Function to deactivate fields for type 0
        private static void DeactivateFieldsType0(Form oForm)
        {
            oForm.Items.Item("Item_8").Enabled = false;
            oForm.Items.Item("Item_11").Enabled = false;
            oForm.Items.Item("Item_14").Enabled = false;
            oForm.Items.Item("Item_33").Enabled = false;
            // Add more items to deactivate as needed
        }

        // Function to activate fields for type 1
        private static void ActivateFieldsType1(Form oForm)
        {
         
            oForm.Items.Item("Item_33").Enabled = false;
            // Add more items to activate as needed
        }

        // Function to deactivate fields for type 1
        private static void DeactivateFieldsType1(Form oForm)
        {
            oForm.Items.Item("Item_33").Enabled = false;
            // Add more items to deactivate as needed
        }


        private static void SetUserDataSource(Form oForm, string dataSourceId, UserTable oUDT, string udtField, bool decode = false)
        {
            var value = oUDT.UserFields.Fields.Item(udtField).Value.ToString();
            oForm.DataSources.UserDataSources.Item($"UD_{dataSourceId}").ValueEx = decode ? Tools.Base64Decode(value) : value;
        }

        private static void ResetUserDataSources(Form oForm)
        {
            var fields = new[]
            {
                    FormDesign.TxtUsr, FormDesign.TxtPwd, FormDesign.TxtUrl,
                    FormDesign.Chk17_1, FormDesign.Chk17_2, FormDesign.Chk17_3,
                    FormDesign.Chk125_1, FormDesign.Chk125_3, FormDesign.Chk202_1,
                    FormDesign.Chk202_3, FormDesign.Chk22_1, FormDesign.Chk22_2,
                    FormDesign.Chk234_1, FormDesign.Item_14,FormDesign.Item_33,
                    FormDesign.Item_8, FormDesign.Item_11,FormDesign.Item_0,FormDesign.Combo0,
                    FormDesign.Combo35,FormDesign.Item_28,FormDesign.Item_21,FormDesign.Item_35,
                    FormDesign.Item_23,FormDesign.Item_24,FormDesign.Item_25,FormDesign.Item_29,FormDesign.Item_37,
                    FormDesign.Item_38,FormDesign.Item_39,FormDesign.Item_40,
               };

            foreach (var field in fields)
            {
                oForm.DataSources.UserDataSources.Item($"UD_{field}").ValueEx = field.StartsWith("Chk") ? "N" : "";
            }
        }

    private static void CustomizeFormItems(Form oForm)
    {
        var items = new (string ItemId, int Width, int Height, int FontSize)[]
        {
        ("3", 100, 20, 12), ("4", 100, 20, 12), ("5", 400, 19, 12),
        ("Item_0", 150, 19, 12),
        ("Item_6", 150, 19, 12), ("Item_10", 150, 19, 12),("17_1", 150, 19, 12),("17_2", 150, 19, 12),
        ("Item_14", 66, 19, 12), ("Item_8", 100, 19, 12),("202_1", 150, 19, 12),
        ("Item_11", 100, 19, 12), ("17_30", 150, 19, 12),("125_1", 150, 19, 12),("234_1", 150, 19, 12),
        ("17_3", 100, 19, 12), ("125_3", 100, 19, 12), ("22_1", 150, 19, 12), ("22_2", 150, 19, 12),
        ("202_3", 100, 19, 12),("Item_33", 150, 19, 12),("Item_30", 150, 19, 12),("Item_35", 150, 19, 12),
        ("Item_29", 70, 19, 12),("Item_37", 150, 19, 12),("Item_38", 80, 19, 12),("Item_39", 80, 19, 12),
        ("Item_40", 80, 19, 12),};

        foreach (var (itemId, width, height, fontSize) in items)
        {
            CustomizeItem(oForm, itemId, width, height, fontSize);
        }
    }

        private static void CustomizeItem(Form oForm, string itemId, int width, int height, int fontSize)
        {
            try
            {
                var oItem = oForm.Items.Item(itemId);
                oItem.Width = width;
                oItem.Height = height;
                oItem.FontSize = fontSize;

            }
            catch
            {

            }
        }


        internal static void ItemEventHandler(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            switch (oItemEvent.ItemUID)
            {
                case FormDesign.BttTestCn:
                    BttTestCn(formUID, ref oItemEvent, out bBubbleEvent, ref sbo_application);
                    break;

                case FormDesign.BttOK:
                    BttOK(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;

                case FormDesign.BttVer:
                    BttVer(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;
                case FormDesign.BttCan:
                    BttCan(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;
                case FormDesign.Item_24:
                    Item_24(formUID, ref oItemEvent, out bBubbleEvent, ref sbo_application);
                    break;

                case FormDesign.Item_23:
                    Item_23(formUID, ref oItemEvent, out bBubbleEvent, ref sbo_application);
                    break;
                case FormDesign.Item_25:
                    Item_25(formUID, ref oItemEvent, out bBubbleEvent, ref sbo_application);
                    break;
                case FormDesign.Combo0:
                    Combo0(formUID, ref oItemEvent, out bBubbleEvent, ref sbo_application);
                    break;
                case FormDesign.Combo35:
                    Combo35(formUID, ref oItemEvent, out bBubbleEvent, ref sbo_application);
                    break;
            }


          

        }

        

        internal static void FormDataEventHandler(out bool bBubbleEvent)
        {
            bBubbleEvent = true;
        }

        private static void BttTestCn(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    var usr = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx;
                    var pwd = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx;

                    if (string.IsNullOrEmpty(usr) || string.IsNullOrEmpty(pwd) || string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx))
                    {
                        sbo_application.MessageBox("URL, Usuario y contraseña son obligatorios");
                        bBubbleEvent = false;
                        return;
                    }
                }


               

            }

            if (!oItemEvent.BeforeAction)
            {
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    var usr = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx;
                    var pwd = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx;
                    var url = $"{oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx}/api/invas/rest/usuario/loginWS";

                    var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
                    var response = Tools.RequestHttp(url, RestSharp.Method.POST, Login, "", out _);
                    dynamic LoginToken = response.DeserializeJsonToDynamic();

                    if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
                    {
                        _ = sbo_application.MessageBox("Conectado con exito");
                    }
                    else
                    {
                        sbo_application.MessageBox($"Error al loguearse: {LoginToken.mensaje.ToString()}");
                    }
                }
            }
        }

        private static void Combo0(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                if ((oItemEvent.EventType == BoEventTypes.et_COMBO_SELECT) & (oItemEvent.ItemUID == "Item_0"))
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    try
                    {
                        oForm.Freeze(true);

                        oItem = oForm.Items.Item("Item_0");
                        oComboBox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                        string TSocio = oComboBox.Value;
                        string DSocio = oComboBox.Selected.Description;


                        switch (oComboBox.Value)
                        {
                            case "0":
                                oForm.Items.Item("Item_8").Enabled = false;
                                oForm.Items.Item("Item_11").Enabled = false;
                                oForm.Items.Item("Item_14").Enabled = false;
                                oForm.Items.Item("Item_33").Enabled = true;
                                oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_8}").ValueEx = "N";
                                oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_11}").ValueEx = "N";
                                oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_14}").ValueEx = "0";
                                break;

                            case "1":
                                oForm.Items.Item("Item_8").Enabled = true;
                                oForm.Items.Item("Item_11").Enabled = true;
                                oForm.Items.Item("Item_14").Enabled = true;
                                oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_33}").ValueEx = "N";
                                oForm.Items.Item("Item_33").Enabled = false;
                                break;

                        }




                    }

                    catch
                    { oForm.Freeze(false); }
                    finally
                    {
                        oForm.Freeze(false);
                    }
         //           sbo_application.MessageBox("Entro al ciclo del combo", 1, "Ok", "", "");
                }
            }
        }


       private static void Combo35(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction && oItemEvent.EventType == BoEventTypes.et_COMBO_SELECT && oItemEvent.ItemUID == "Item_35")
            {
                SAPbouiCOM.Form oForm = sbo_application.Forms.Item(formUID);
                try
                {
                    oForm.Freeze(true);
                    SAPbouiCOM.Item item = oForm.Items.Item("Item_35");
                    SAPbouiCOM.ComboBox comboBox = (SAPbouiCOM.ComboBox)item.Specific;

                    // Procesar según el valor seleccionado en el ComboBox
                    ProcessComboBoxSelection(comboBox, oForm);
                }
                catch (Exception ex)
                {
                    sbo_application.MessageBox($"Error al procesar el combo: {ex.Message}");
                }
                finally
                {
                    oForm.Freeze(false);
                }
            }
        }


        private static void ProcessComboBoxSelection(SAPbouiCOM.ComboBox comboBox, SAPbouiCOM.Form oForm)
        {
            string selectedValue = comboBox.Value;
            bool isValueEmpty = string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx);
            string dataSourceValue = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx;
            // Desactivar ítems comunes
            oForm.Items.Item("Item_28").Enabled = false;
            oForm.Items.Item("Item_21").Enabled = false;

            // Restablecer o actualizar fuentes de datos según el caso
            switch (selectedValue)
            {
                case "0":
                    oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx = isValueEmpty ? sqlQuery : dataSourceValue;
                    break;
                default:
                    oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx = "";
                    break;
            }
        }


        private static void Item_24(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                if ((oItemEvent.EventType == BoEventTypes.et_ITEM_PRESSED) & (oItemEvent.ItemUID == "Item_24"))
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    try
                    {
                        oForm.Freeze(true);

                        /*  oForm.Width = 650;
                       oForm.Height = 450;
                       oForm.Left = 80;
                     */
                        switch (oItemEvent.EventType)
                        {
                            case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                                oForm.PaneLevel = 2;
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
                    catch
                    { oForm.Freeze(false); }
                    finally
                    {
                        oForm.Freeze(false);
                    }
                }
            }
        }


        private static void Item_25(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                if ((oItemEvent.EventType == BoEventTypes.et_ITEM_PRESSED) & (oItemEvent.ItemUID == "Item_25"))
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    try
                    {
                        oForm.Freeze(true);

                        /*  oForm.Width = 650;
                     oForm.Height = 450;
                     oForm.Left = 80;
                   */
                        switch (oItemEvent.EventType)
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
                    catch (Exception ex)
                    { oForm.Freeze(false); Console.Write(ex); }
                    finally
                    {
                        oForm.Freeze(false);
                    }
                }
            }
        }




        private static void Item_23(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                if ((oItemEvent.EventType == BoEventTypes.et_ITEM_PRESSED) & (oItemEvent.ItemUID == "Item_23"))
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    try
                    {
                        oForm.Freeze(true);

                      /*  oForm.Width = 650;
                        oForm.Height = 450;
                        oForm.Left = 80;
                      */
                        switch (oItemEvent.EventType)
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
                    catch (Exception ex)
                    { oForm.Freeze(false); Console.Write(ex); }
                    finally
                    {
                        oForm.Freeze(false);
                    }
                }
            }
        }



     
        private static void BttOK(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;

            if (oItemEvent.EventType != BoEventTypes.et_CLICK) return;

            var oForm = sbo_application.Forms.Item(formUID);

            if (oItemEvent.BeforeAction)
            {
                if (!ValidateMandatoryFields(oForm))
                {
                    sbo_application.MessageBox("URL, Usuario y contraseña son obligatorios");
                    bBubbleEvent = false;
                    return;
                }
            }
            else if (oForm.Mode == BoFormMode.fm_UPDATE_MODE)
            {
                ProcessFormUpdate(oForm, sbo_company, sbo_application);
            }
        }


        private static void BttVer(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;

            if (oItemEvent.EventType != BoEventTypes.et_CLICK) return;

            var oForm = sbo_application.Forms.Item(formUID);

         
            if (oItemEvent.EventType == BoEventTypes.et_CLICK && !oItemEvent.BeforeAction)
            {

                var comboBox = (ComboBox)oForm.Items.Item("Item_35").Specific;
                string selectedValue = comboBox.Selected?.Value;  // Use safe navigation operator
                if (string.IsNullOrEmpty(selectedValue) || selectedValue == "0")
                {
                    ActivateFieldsType350(oForm);
                }
                else if (selectedValue == "1")
                {
                    ActivateFieldsType351(oForm);
                }


                SAPbouiCOM.Item oItem = oForm.Items.Item("Item_17");
                SAPbouiCOM.Button oButton = (SAPbouiCOM.Button)oItem.Specific;

                // Cambiar el texto del botón
                if (oButton.Caption == "Ver")
                {
                    oButton.Caption = "Actualizar";
                }
                else
                {
                    ProcessFormUpdateConsultas(oForm, sbo_company, sbo_application);

                    oButton.Caption = "Ver";

                    if (string.IsNullOrEmpty(selectedValue) || selectedValue == "0")
                    {
                         DeactivateFieldsType350(oForm);
                    }
                    else if (selectedValue == "1")
                    {
                        DeactivateFieldsType351(oForm);
                    }
                }
            }
        }


        private static void BttCan(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;

            if (oItemEvent.EventType != BoEventTypes.et_CLICK) return;

            var oForm = sbo_application.Forms.Item(formUID);

          
            if (oItemEvent.EventType == BoEventTypes.et_CLICK && !oItemEvent.BeforeAction)
            {
                SAPbouiCOM.Item oItem = oForm.Items.Item("Item_17");
                SAPbouiCOM.Button oButton = (SAPbouiCOM.Button)oItem.Specific;
                // Cambiar el texto del botón
                if (oButton.Caption == "Actualizar")
                {
                    oButton.Caption = "Ver";

                    var comboBox = (ComboBox)oForm.Items.Item("Item_35").Specific;
                    string selectedValue = comboBox.Selected?.Value;  // Use safe navigation operator
                    if (string.IsNullOrEmpty(selectedValue) || selectedValue == "0")
                    {
                        DeactivateFieldsType350(oForm);
                    }
                    else if (selectedValue == "1")
                    {
                        DeactivateFieldsType351(oForm);
                    }
                }
              
            }
        }



        private static bool ValidateMandatoryFields(Form oForm)
        {
            return !(string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx) ||
                     string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx) ||
                     string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx));
        }



        private static void ProcessFormUpdateConsultas(Form oForm, SAPbobsCOM.Company sbo_company, Application sbo_application)
        {
            try
            {
                UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                bool exists = oUDT.GetByKey("1");

                SetUpUDTFieldsConsultas(oForm, ref oUDT);

                int result = exists ? oUDT.Update() : oUDT.Add();
                HandleUDTResult(result, sbo_company, sbo_application);
            }
            catch (Exception ex)
            {
                sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }

        private static void ProcessFormUpdate(Form oForm, SAPbobsCOM.Company sbo_company, Application sbo_application)
        {
            try
            {
                UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                bool exists = oUDT.GetByKey("1");

                SetUpUDTFields(oForm, ref oUDT);

                int result = exists ? oUDT.Update() : oUDT.Add();
                HandleUDTResult(result, sbo_company, sbo_application);
            }
            catch (Exception ex)
            {
                sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }



        private static void SetUpUDTFieldsConsultas(Form oForm, ref UserTable oUDT)
        {
            oUDT.UserFields.Fields.Item("U_IvsConStd").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsConPer").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_28}").ValueEx;
        }

        private static void SetUpUDTFields(Form oForm, ref UserTable oUDT)
        {
            oUDT.UserFields.Fields.Item("U_UserName").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx;
            oUDT.UserFields.Fields.Item("U_Url").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx;
            oUDT.UserFields.Fields.Item("U_Password").Value = Tools.Base64Encode(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx);
            oUDT.UserFields.Fields.Item("U_17_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_1}").ValueEx;
            oUDT.UserFields.Fields.Item("U_17_2").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_2}").ValueEx;
            oUDT.UserFields.Fields.Item("U_17_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_3}").ValueEx;
            oUDT.UserFields.Fields.Item("U_125_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk125_1}").ValueEx;
            oUDT.UserFields.Fields.Item("U_125_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk125_3}").ValueEx;
            oUDT.UserFields.Fields.Item("U_202_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk202_1}").ValueEx;
            oUDT.UserFields.Fields.Item("U_202_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk202_3}").ValueEx;
            oUDT.UserFields.Fields.Item("U_22_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk22_1}").ValueEx;
            oUDT.UserFields.Fields.Item("U_22_2").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk22_2}").ValueEx;
            oUDT.UserFields.Fields.Item("U_234_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk234_1}").ValueEx;
           
            oUDT.UserFields.Fields.Item("U_IvsValFac").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_14}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsTipCal").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_33}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsUniSys").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_8}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsUniCli").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_11}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsForCon").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_0}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsTipCli").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_35}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsConStd").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_21}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsConPer").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_28}").ValueEx;

     
            oUDT.UserFields.Fields.Item("U_IvsUsaSuc").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_29}").Value;
            oUDT.UserFields.Fields.Item("U_IvsNomEmp").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_37}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsTipSap").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_38}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsVerSap").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_39}").ValueEx;
            oUDT.UserFields.Fields.Item("U_IvsC01Sap").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_40}").ValueEx;
        }

        private static void HandleUDTResult(int result, SAPbobsCOM.Company sbo_company, Application sbo_application)
        {
            if (result != 0)
            {
                sbo_application.StatusBar.SetText(sbo_company.GetLastErrorDescription(), BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
            else
            {
                sbo_application.StatusBar.SetText("Operacion finalizada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
            }
        }







        /*
        

        private static void BttOK(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    var usr = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx;
                    var pwd = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx;

                    if (string.IsNullOrEmpty(usr) || string.IsNullOrEmpty(pwd) || string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx))
                    {
                        sbo_application.MessageBox("URL, Usuario y contraseña son obligatorios");
                        bBubbleEvent = false;
                        return;
                    }
                }
            }

            if (!oItemEvent.BeforeAction)
            {
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    
                    if (oForm.Mode == BoFormMode.fm_UPDATE_MODE)
                    {
                        try
                        {
                            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                            if (oUDT.GetByKey("1"))
                            {
                                oUDT.UserFields.Fields.Item("U_UserName").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Url").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Password").Value = Tools.Base64Encode(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx);
                                oUDT.UserFields.Fields.Item("U_17_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_17_2").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_2}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_17_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_3}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_125_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk125_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_125_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk125_3}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_202_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk202_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_202_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk202_3}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_22_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk22_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_22_2").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk22_2}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_234_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk234_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Valstd").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_14}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Uni_Equ").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_33}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Unidad_invas").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_8}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Unidad_Cliente").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_11}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_TipoEqui").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_0}").ValueEx;
                                if (oUDT.Update() != 0)
                                {
                                    sbo_application.StatusBar.SetText(sbo_company.GetLastErrorDescription(), BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                                }
                                else
                                {
                                    sbo_application.StatusBar.SetText("Operacion finalizada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                                }
                            }
                            else
                            {
                                oUDT.Code = "1";
                                oUDT.Name = "Default";
                                oUDT.UserFields.Fields.Item("U_UserName").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUsr}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Url").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtUrl}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Password").Value = Tools.Base64Encode(oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtPwd}").ValueEx);
                                oUDT.UserFields.Fields.Item("U_17_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_17_2").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_2}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_17_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk17_3}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_125_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk125_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_125_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk125_3}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_202_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk202_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_202_3").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk202_3}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_22_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk22_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_22_2").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk22_2}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_234_1").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Chk234_1}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Valstd").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_14}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Uni_Equ").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_33}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Unidad_invas").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_8}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_Unidad_Cliente").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_11}").ValueEx;
                                oUDT.UserFields.Fields.Item("U_TipoEqui").Value = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.Item_0}").ValueEx;

                                if (oUDT.Add() != 0)
                                {
                                    sbo_application.StatusBar.SetText(sbo_company.GetLastErrorDescription(), BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                                }
                                else
                                {
                                    sbo_application.StatusBar.SetText("Operacion finalizada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                                }
                            }
                           
                        }
                        catch (Exception ex)
                        {
                            sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        }
                    }
                }
            }
        }
        */
    }
}
