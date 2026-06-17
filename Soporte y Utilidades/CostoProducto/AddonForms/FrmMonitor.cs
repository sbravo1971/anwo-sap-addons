using Utiles;
using SAPbouiCOM;
using SAPbobsCOM;
using System;
using System.Collections.Generic;
using System.Text;
using System.Xml;
using System.Data;
using System.IO;
using System.Net;
using System.Xml.Linq;

namespace CostoProducto.AddonForms
{
    internal static class FrmMonitor
    {
        private static class FormDesign
        {
            public const string FormMenu = "wms.02";
            public const string FormType = "mon";
            public const string BttOK = "1";
            public const string BttCancel = "2";
            public const string BttSend = "3";
            public const string BttRef = "4";
            public const string GrdLog = "5";
            public const string CmbStatus = "6";
            public const string TxtDesde = "7";
            public const string TxtHasta = "8";
        }

        internal static void FormLoad(ref MenuEvent oMenuEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            if (oMenuEvent.MenuUID == FormDesign.FormMenu)
            {
                FormCreationParams FormCreationPackage;
                SAPbouiCOM.Form oForm = null;

                if (!oMenuEvent.BeforeAction)
                {
                    FormCreationPackage = (FormCreationParams)sbo_application.CreateObject(BoCreatableObjectType.cot_FormCreationParams);
                    try
                    {
                        string contenidoArchivo = Properties.Resources.ResourceManager.GetString(FormDesign.FormType);
                        string date = DateTime.Now.ToString("yyyyMMdd");
                        string time = DateTime.Now.ToString("hh:mm");

                        XmlDocument xmlFormulario = new XmlDocument();
                        xmlFormulario.LoadXml(contenidoArchivo);

                        FormCreationPackage.XmlData = xmlFormulario.InnerXml;
                        FormCreationPackage.UniqueID = Tools.Random().ToString();
                        oForm = sbo_application.Forms.AddEx(FormCreationPackage);

                        oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtDesde}").ValueEx = date;
                        oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtHasta}").ValueEx = date;
                        oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.CmbStatus}").ValueEx = "S";

                        ((Button)oForm.Items.Item("4").Specific).Item.Click(BoCellClickType.ct_Regular);

                        oForm.Visible = true;
                        oForm.State = BoFormStateEnum.fs_Maximized;
                    }
                    catch (Exception e)
                    {
                        sbo_application.MessageBox(e.Message);
                    }
                }
            }
        }

        internal static void ItemEventHandler(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            switch (oItemEvent.ItemUID)
            {
                case FormDesign.BttRef:
                    btnRefresh(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;
            }
        }

        private static void btnRefresh(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;

            if (oItemEvent.BeforeAction)
            {

            }

            if (!oItemEvent.BeforeAction)
            {
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    var from = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtDesde}").ValueEx;
                    var to = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtHasta}").ValueEx;
                    var st = oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.CmbStatus}").ValueEx;

                    oForm.Freeze(true);
                    try
                    {
                        var sql = @$"
SELECT
    T0.""DocEntry"" ""Correlativo"",
    T0.""Creator"" ""Usuario"",
    T0.""CreateDate"" ""Fecha"",
    T0.""CreateTime"" ""Hora"",
    T0.""U_ObjType"" ""ObjetoSAP"",
    T0.""U_DocKey"" ""Clave"",
    case T0.""U_Status"" when 'S' then 'Enviado' when 'E' then 'Error' else 'Nuevo' end  ""Estado"",
    T0.""U_Message"" ""Mensaje"",
    case T0.""U_Direction"" when 'S2W' then 'SAP >> WMS' when 'W2S' then 'WMS >> SAP' end ""Sentido"",
    T0.""U_JsonOrg"" ""Esquema origen"",
    T0.""U_JsonDest"" ""Esquema destino""

FROM ""@IVS_MONITOR""  T0
WHERE T0.""CreateDate"" between '{from}' and '{to}' and T0.""U_Status"" = '{st}'
";

                        var gridOV = oForm.Items.Item("5").Specific as Grid;
                        gridOV.DataTable.Clear();
                        gridOV.DataTable.ExecuteQuery(sql);

                        for (int i = 0; i < gridOV.Columns.Count; i++)
                        {
                            gridOV.Columns.Item(i).Editable = false;
                            gridOV.Columns.Item(i).TitleObject.Sortable = true;
                        }

                        gridOV.AutoResizeColumns();
                    }
                    catch (Exception e) { sbo_application.MessageBox(e.Message); }
                    finally
                    {
                        oForm.Freeze(false);
                    }
                }
            }
        }

        private static string ProcessRecord(int DocKey, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            string url = "";
            object json = null;
            var usr = "interfaz";
            var pwd = "interfaz$$%#";
            var aut = "authorization:Bearer eyJhbGciOiJIUzI1NiJ9.eyJpZCI6NDQsIm5vbWJyZSI6ImludGVyZmF6U0FQIiwiZW1haWwiOiJmZWxpcGUubG95b2xhckBnbXguY29tIn0.2UweRWdqicvpnsO8T8i3Z44jZrBw9PepnrXSyxbTu_Y;";

            var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
            var response = Tools.RequestHttp("https://atikaqa.impruvex.com/api/invas/rest/usuario/loginWS", RestSharp.Method.POST, Login, "", out HttpStatusCode st);
            dynamic LoginToken = response.DeserializeJsonToDynamic();

            if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
            {
                aut = $"authorization:Bearer {LoginToken.token}";
                try
                {
                    SAPbobsCOM.GeneralService oGeneralService = null;
                    SAPbobsCOM.GeneralData oGeneralData = null;
                    SAPbobsCOM.GeneralDataParams oGeneralParams = null;
                    SAPbobsCOM.CompanyService oCompanyService = null;

                    oCompanyService = sbo_company.GetCompanyService();
                    oGeneralService = oCompanyService.GetGeneralService("IVS_MONITOR");

                    oGeneralParams = ((SAPbobsCOM.GeneralDataParams)(oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)));
                    oGeneralParams.SetProperty("DocEntry", DocKey);
                    oGeneralData = oGeneralService.GetByParams(oGeneralParams);

                    var obj = oGeneralData.GetProperty("U_ObjType").ToString();

                    if (obj == "4")
                    {
                        url = "https://atikaqa.impruvex.com/api/invas/rest/producto/crear";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.SkuMaster>();
                    }

                    if (obj == "17")
                    {
                        url = "https://atikaqa.impruvex.com/api/invas/rest/os/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "1250000001")
                    {
                        url = "https://atikaqa.impruvex.com/api/invas/rest/os/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "22")
                    {
                        url = "https://atikaqa.impruvex.com/api/invas/rest/oc/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OcMaster>();
                    }

                    response = Tools.RequestHttp(url, RestSharp.Method.POST, json, aut, out st);
                    dynamic cab = response.DeserializeJsonToDynamic();

                    if (!Tools.IsPropertyExist(cab, "error"))
                    {
                        sbo_application.StatusBar.SetText("Transaccion enviada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        oGeneralData.SetProperty("U_Status", "S");
                        oGeneralData.SetProperty("U_Message", response);
                    }
                    else
                    {
                        sbo_application.StatusBar.SetText($"Error al enviar transaccion: {cab.mensaje}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        oGeneralData.SetProperty("U_Status", "E");
                        oGeneralData.SetProperty("U_Message", response);
                    }

                    oGeneralService.Update(oGeneralData);
                    return response;

                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short);
                    return "";
                }
            }

            return LoginToken.mensaje;
        }
    }
}
