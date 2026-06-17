using Utiles;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Dynamic;
using System.Xml;
using System.Xml.Linq;


namespace InvasWMS.B1Forms
{
    internal static class Frm4
    {
        private static class FormDesign
        {
            public const string FormType = "150";
            public const string Table = "OITM";
            public const string BttOk = "1";
            public const string BttCancel = "2";
        }

        internal static void FormDataEventHandler(ref BusinessObjectInfo oBusinessObjectInfo, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oBusinessObjectInfo.BeforeAction)
            {

            }

            if (!oBusinessObjectInfo.BeforeAction && oBusinessObjectInfo.ActionSuccess)
            {
                if (oBusinessObjectInfo.FormTypeEx == FormDesign.FormType)
                {
                    if (oBusinessObjectInfo.EventType == BoEventTypes.et_FORM_DATA_ADD || oBusinessObjectInfo.EventType == BoEventTypes.et_FORM_DATA_UPDATE)
                    {
                        SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                        if (oUDT.GetByKey("1"))
                        {
                            try
                            {
                                var response = "";
                                var exists = false;
                                GeneralService oGeneralService = null;
                                GeneralData oGeneralData = null;
                                GeneralDataParams oGeneralParams = null;
                                CompanyService oCompanyService = null;

                                oCompanyService = sbo_company.GetCompanyService();
                                oGeneralService = oCompanyService.GetGeneralService("IVS_MONITOR");

                                var x = XDocument.Parse(oBusinessObjectInfo.ObjectKey);
                                oGeneralData = (GeneralData)oGeneralService.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralData);
                                oGeneralData.SetProperty("U_ObjType", oBusinessObjectInfo.Type);
                                oGeneralData.SetProperty("U_Direction", "S2W");
                                oGeneralData.SetProperty("U_JsonOrg", "N/A");
                                oGeneralData.SetProperty("U_Status", "N");

                                var it = sbo_company.GetBusinessObject(BoObjectTypes.oItems) as SAPbobsCOM.Items;
                                oGeneralData.SetProperty("U_DocKey", x.Element("ItemParams").Element("ItemCode").Value);

                                if (it.GetByKey(x.Element("ItemParams").Element("ItemCode").Value))
                                {
                                    dynamic getSku = new ExpandoObject();
                                    getSku.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                                    getSku.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                                    getSku.codigoSku = it.ItemCode;

                                    exists = ClsEnvio.GetRecord(getSku, oBusinessObjectInfo.Type, sbo_company, ref sbo_application);
                                    
                                    UserObjects.SkuMaster item = new UserObjects.SkuMaster
                                    {
                                        Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                        Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                        Sku = new UserObjects.Sku
                                        {
                                            Codigo = it.ItemCode,
                                            Nombre = it.ItemName,
                                            Descripcion = it.ForeignName,
                                            SolicitaLote = it.ManageBatchNumbers == BoYesNoEnum.tYES ? 1 : 0,
                                            ManejaFechaVencimiento = it.UserFields.Fields.Item("U_IVS_FchVencLote").Value.ToString() == "Y" ? 1 : 0,
                                            CodichkSolicitaFechaVencimiento = it.UserFields.Fields.Item("U_IVS_FchVencLote").Value.ToString() == "Y" ? 1 : 0,
                                            PesoNeto = it.SalesUnitWeight > 0.00 ? it.SalesUnitWeight : 0.00,
                                            ChkControlarPeso = it.SalesUnitWeight > 0.00 ? 1 : 0,
                                        }
                                    };

                                    oGeneralData.SetProperty("U_JsonDest", item.SerializeJson());

                                    oGeneralParams = oGeneralService.Add(oGeneralData);
                                    sbo_application.StatusBar.SetText("Registro guardado con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);

                                    if (exists)
                                    { 
                                        response = ClsEnvio.PatchRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                    }

                                    if (!exists)
                                    {
                                        response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                    }
                                }
                                else
                                {
                                    sbo_application.StatusBar.SetText($"Error al obtener item: {sbo_company.GetLastErrorDescription()}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                                    oGeneralData.SetProperty("U_Status", "E");
                                    oGeneralData.SetProperty("U_Message", sbo_company.GetLastErrorDescription());
                                    oGeneralParams = oGeneralService.Add(oGeneralData);
                                    return;
                                }
                            }
                            catch (Exception e) { sbo_application.MessageBox(e.Message); }
                        }
                    }
                }
            }
        }
    }
}
