using Utiles;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Dynamic;
using System.Xml;
using System.Xml.Linq;


namespace CostoProducto.B1Forms
{
    internal static class Frm234
    {
        private static class FormDesign
        {
            public const string FormType = "234234567";
            public const string Table = "ORRR";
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
                            if (oUDT.UserFields.Fields.Item("U_234_1").Value.ToString() == "N") return;

                            try
                            {
                                var response = "";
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

                                var doc = sbo_company.GetBusinessObject(BoObjectTypes.oReturnRequest) as Documents;
                                var DocEntry = x.Element("DocumentParams").Element("DocEntry").Value;
                                oGeneralData.SetProperty("U_DocKey", DocEntry);

                                var rs = sbo_company.GetBusinessObject(BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                                var sql = $"select count(*) from \"@IVS_MONITOR\" where \"U_Status\" = 'S' and \"U_ObjType\" = '{oBusinessObjectInfo.Type}' and \"U_DocKey\" = '{DocEntry}'";
                                rs.DoQuery(sql);

                                if (int.Parse(rs.Fields.Item(0).Value.ToString()) > 0) return;

                                var envio = sbo_application.MessageBox("Documento no ha sido enviado, ¿Desea enviar el documento al WMS?", 2, "Si", "No");
                                if (envio == 2) return;

                                if (doc.GetByKey(int.Parse(DocEntry)))
                                {
                                    var lines = new List<UserObjects.DetailAsn>();
                                    for (int i = 0; i < doc.Lines.Count; i++)
                                    {
                                        doc.Lines.SetCurrentLine(i);
                                        lines.Add(new UserObjects.DetailAsn
                                        {
                                            Sku = doc.Lines.ItemCode,
                                            IdLpn = "",
                                            

                                            UndEnv = (int)Math.Ceiling(doc.Lines.PackageQuantity),
                                          //  UndEnv = (int)Math.Ceiling(doc.Lines.InventoryQuantity / doc.Lines.UnitsOfMeasurment),
                                       //     UndEnv = (int)doc.Lines.InventoryQuantity
                                        });
                                    }

                                    UserObjects.AsnMaster hd = new UserObjects.AsnMaster
                                    {
                                        Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                        Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                        Header = new UserObjects.HeaderAsn
                                        {
                                            IdASN = $"234-{doc.DocNum}",
                                            Sitio = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", doc.Lines.WarehouseCode, "WMS"),
                                            Proveedor = doc.CardCode,
                                            TipoASN = doc.UserFields.Fields.Item("U_IVS_TIPOASN").Value.ToString(),
                                            Detail = lines
                                        }
                                    };

                                    try
                                    {
                                        oGeneralData.SetProperty("U_JsonDest", hd.SerializeJson());
                                        oGeneralParams = oGeneralService.Add(oGeneralData);
                                        response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                    }
                                    catch (Exception e)
                                    {
                                        sbo_application.StatusBar.SetText(e.Message);
                                    }
                                }
                                else
                                {
                                    sbo_application.StatusBar.SetText($"Error al obtener doc: {sbo_company.GetLastErrorDescription()}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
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
