using Utiles;
using Newtonsoft.Json.Serialization;
using SAPbobsCOM;
using SAPbouiCOM;
using System.Linq;
using System;
using System.Collections.Generic;
using System.Dynamic;
using System.Xml;
using System.Xml.Linq;


namespace CostoProducto.B1Forms
{
    internal static class Frm17
    {
        private static class FormDesign
        {
            public const string FormType = "139";
            public const string Table = "ORDR";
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
                            if (oUDT.UserFields.Fields.Item("U_17_1").Value.ToString() == "N") return;                                 
                            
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

                                var doc = sbo_company.GetBusinessObject(BoObjectTypes.oOrders) as Documents;
                                var DocEntry = x.Element("DocumentParams").Element("DocEntry").Value;
                                oGeneralData.SetProperty("U_DocKey", DocEntry);

                                var rs = sbo_company.GetBusinessObject(BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                                var sql = $"select count(*) from \"@IVS_MONITOR\" where \"U_Status\" = 'S' and \"U_ObjType\" = '{oBusinessObjectInfo.Type}' and \"U_DocKey\" = '{DocEntry}'";
                                rs.DoQuery(sql);

                                if (doc.GetByKey(int.Parse(DocEntry)))
                                {
                                    /*Genera el objeto de las lineas */
                                    var lines = new List<UserObjects.DetailOs>();
                                    for (int i = 0; i < doc.Lines.Count; i++)
                                    {
                                        doc.Lines.SetCurrentLine(i);





                                        if (doc.Lines?.BatchNumbers != null && doc.Lines.BatchNumbers.Count > 0)
                                        //   if (doc.Lines.BatchNumbers.Count > 0)
                                        {
                                            for (int ii = 0; ii < doc.Lines.BatchNumbers.Count; ii++)
                                            {
                                                doc.Lines.BatchNumbers.SetCurrentLine(ii);
                                                if (!string.IsNullOrEmpty(doc.Lines.BatchNumbers.BatchNumber))
                                                {
                                                    /* entra cuando se ha asignado un lote previamente*/
                                                    lines.Add(new UserObjects.DetailOs
                                                    {
                                                        Producto = doc.Lines.ItemCode,
                                                        UnidadesOrdenadas = (int)Math.Ceiling(doc.Lines.PackageQuantity),
                                                        //  UnidadesOrdenadas = (int)Math.Ceiling(doc.Lines.BatchNumbers.Quantity / doc.Lines.UnitsOfMeasurment),
                                                        //  UnidadesOrdenadas = (int)(int)(doc.Lines.BatchNumbers.Quantity * doc.Lines.UnitsOfMeasurment),
                                                        Lote = doc.Lines.BatchNumbers.BatchNumber
                                                    });
                                                }
                                                else
                                                {
                                                    lines.Add(new UserObjects.DetailOs
                                                    {
                                                        Producto = doc.Lines.ItemCode,
                                                        UnidadesOrdenadas = (int)Math.Ceiling(doc.Lines.PackageQuantity)
                                                        //   UnidadesOrdenadas = (int)Math.Ceiling(doc.Lines.BatchNumbers.Quantity / doc.Lines.UnitsOfMeasurment),
                                                        //    UnidadesOrdenadas = (int)doc.Lines.InventoryQuantity
                                                    });
                                                }
                                            }
                                        }
                                    }

                                    dynamic getOs = new ExpandoObject();
                                    getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                                    getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                                    getOs.listaOS = new[] { new { idOs = $"17-{doc.DocNum}" } };

                                    exists = ClsEnvio.GetRecord(getOs, oBusinessObjectInfo.Type, sbo_company, ref sbo_application);

                                    UserObjects.OsMaster hd = new UserObjects.OsMaster
                                    {
                                        Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                        Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                        Header = new UserObjects.HeaderOs
                                        {
                                            IdOs = $"17-{doc.DocNum}",
                                            FechaPactada = doc.DocDueDate.ToString("yyyy-MM-dd").Replace("-", "/"),
                                            Cliente = doc.CardCode,
                                            NombreCliente = doc.CardName,
                                            DireccionCliente = $"{doc.AddressExtension.ShipToStreet} {doc.AddressExtension.ShipToStreetNo}",
                                            DireccionCliente2 = $"{doc.AddressExtension.ShipToCounty}, {doc.AddressExtension.ShipToCity}",
                                            Sitio = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", doc.Lines.WarehouseCode, "WMS"),
                                            TipoOs = doc.UserFields.Fields.Item("U_IVS_TIPOOS").Value.ToString(),
                                            Destino = doc.UserFields.Fields.Item("U_IVS_RUTA").Value.ToString(),
                                            AsignParcial = "1",
                                            Campo01 = doc.Comments,
                                            Campo02 = $"OV-{doc.DocNum}",
                                            Campo03 = doc.NumAtCard,
                                            Detail = lines
                                        }
                                    };

                                    oGeneralData.SetProperty("U_JsonDest", hd.SerializeJson());
                                    oGeneralParams = oGeneralService.Add(oGeneralData);

                                    if (exists)
                                    {
                                        response = ClsEnvio.PatchRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        /*SOLO SI LA TRANSACCION ES SATISFACTORIA SE ACTUALIZA EL N° DE ENVIO A INVAS DEL DOCUMENTO SAP */
                                        doc.UserFields.Fields.Item("U_IVS_DOCKEY").Value = response;
                                        doc.Update();
                                    }
                                    if (!exists)
                                    {
                                        var envio = sbo_application.MessageBox("Documento no ha sido enviado, ¿Desea enviar el documento al WMS?", 2, "Si", "No");
                                        if (envio == 2) return;
                                        response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        /*SOLO SI LA TRANSACCION ES SATISFACTORIA SE ACTUALIZA EL N° DE ENVIO A INVAS DEL DOCUMENTO SAP */
                                        doc.UserFields.Fields.Item("U_IVS_DOCKEY").Value = response;
                                        doc.Update();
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

        internal static void ItemEventHandler(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            switch (oItemEvent.ItemUID)
            {
                case "1":
                    BttOK(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;

                case "BttCancel":
                    BttCancel(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;
            }

            if (!!oItemEvent.BeforeAction && oItemEvent.EventType == BoEventTypes.et_FORM_LOAD)
            {
                var oForm = sbo_application.Forms.Item(formUID);

                if (!oForm.Title.Contains("Borrador"))
                {
                    var BttBase = oForm.Items.Item("10000330");
                    var BttDup = oForm.Items.Add("BttCancel", BoFormItemTypes.it_BUTTON);
                    BttDup.Left = BttBase.Left - 100;
                    BttDup.Width = 95;
                    BttDup.Top = BttBase.Top;
                    BttDup.LinkTo = "10000330";
                    ((Button)BttDup.Specific).Caption = "Cancelar OS WMS";
                }
            }
        }

        private static void BttOK(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                var oForm = sbo_application.Forms.Item(formUID);
                if (oItemEvent.EventType == BoEventTypes.et_CLICK && oForm.Mode == BoFormMode.fm_UPDATE_MODE)
                {
                    SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                    if (oUDT.GetByKey("1"))
                    {
                        try
                        {
                            var response = "";
                            dynamic getOs = new ExpandoObject();
                            getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                            getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                            getOs.listaOS = new[] { new { idOs = $"17-{oForm.DataSources.DBDataSources.Item("ORDR").GetValue("DocNum", 0)}" } };

                            response = ClsEnvio.CheckOsStatusRecord(getOs, "", sbo_company, ref sbo_application);
                            if (response != "CREADA")
                            {
                                bBubbleEvent = false;
                                sbo_application.MessageBox("No puede modificar la OS, verifique el estado en el WMS");
                                return;
                            }
                        }
                        catch (Exception ex) { sbo_application.MessageBox(ex.Message); }
                    }
                }
            }
        }

        private static void BttCancel(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                var oForm = sbo_application.Forms.Item(formUID);
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                    if (oUDT.GetByKey("1"))
                    {
                        try
                        {
                            var response = "";
                            dynamic getOs = new ExpandoObject();
                            getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                            getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                            getOs.listaOS = new[] { new { idOs = $"17-{oForm.DataSources.DBDataSources.Item("ORDR").GetValue("DocNum", 0)}" } };

                            response = ClsEnvio.CheckOsStatusRecord(getOs, "", sbo_company, ref sbo_application);
                            if (response != "CREADA")
                            {
                                bBubbleEvent = false;
                                sbo_application.MessageBox("No puede cancelar la OS, verifique el estado en el WMS");
                                return;
                            }
                        }
                        catch (Exception ex) { sbo_application.MessageBox(ex.Message); }
                    }
                }
            }

            if (!oItemEvent.BeforeAction)
            {
                var oForm = sbo_application.Forms.Item(formUID);
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
                    if (oUDT.GetByKey("1"))
                    {
                        try
                        {
                            var response = "";
                            dynamic getOs = new ExpandoObject();
                            getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                            getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                            getOs.idOs = $"17-{oForm.DataSources.DBDataSources.Item("ORDR").GetValue("DocNum", 0)}";

                            response = ClsEnvio.DeleteRecord(getOs, "17", sbo_company, ref sbo_application);
                        }
                        catch (Exception ex) { sbo_application.MessageBox(ex.Message); }
                    }
                }
            }
        }
    }
}
