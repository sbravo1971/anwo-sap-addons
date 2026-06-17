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
    internal static class Frm156   
    {
        private static class FormDesign
        {
            public const string FormType = "85";
            public const string Table = "OPLK";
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
                            if (oUDT.UserFields.Fields.Item("U_17_3").Value.ToString() == "N" &&
                                oUDT.UserFields.Fields.Item("U_125_3").Value.ToString() == "N" &&
                                oUDT.UserFields.Fields.Item("U_202_3").Value.ToString() == "N"
                                ) return;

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

                                var doc = sbo_company.GetBusinessObject(BoObjectTypes.oPickLists) as PickLists;
                                var DocEntry = x.Element("PickListParams").Element("Absoluteentry").Value;
                                oGeneralData.SetProperty("U_DocKey", DocEntry);

                                var rs = sbo_company.GetBusinessObject(BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                                var sql = $"select count(*) from \"@IVS_MONITOR\" where \"U_Status\" = 'S' and \"U_ObjType\" = '{oBusinessObjectInfo.Type}' and \"U_DocKey\" = '{DocEntry}'";
                                rs.DoQuery(sql);

                                if (doc.GetByKey(int.Parse(DocEntry)))
                                {
                                    rs = sbo_company.GetBusinessObject(BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                                    sql = $@"
select a.""AbsEntry"", a.""PickDate"", c.""CardCode"", c.""CardName"", e.""StreetS"", e.""CountyS"", e.""CityS"", d.""WhsCode"", c.""U_IVS_TIPOOS"", c.""U_IVS_RUTA"", a.""Remarks"", d.""ItemCode"", b.""RelQtty"", c.""DocNum"", b.""U_IVS_UBIREPO"", b.""PickEntry"", null, c.""NumAtCard""
from OPKL a
inner join PKL1 b on b.""AbsEntry""=a.""AbsEntry""
inner join ORDR c on c.""DocEntry""=b.""OrderEntry""
inner join RDR1 d on d.""DocEntry""=c.""DocEntry"" and d.""LineNum""=b.""OrderLine""
inner join RDR12 e on e.""DocEntry""=c.""DocEntry""
where a.""AbsEntry""={DocEntry} and a.""Status"" in ('Y','P','R') and b.""BaseObject""='17'
";
                                    rs.DoQuery(sql);

                                    if (rs.RecordCount > 0)
                                    {
                                        if (oUDT.UserFields.Fields.Item("U_17_3").Value.ToString() == "N") return;

                                        var lines = new List<UserObjects.DetailOs>();
                                        while (!rs.EoF)
                                        {
                                            lines.Add(new UserObjects.DetailOs
                                            {
                                                Producto = rs.Fields.Item(11).Value.ToString(),
                                                UnidadesOrdenadas = int.Parse(rs.Fields.Item(12).Value.ToString())
                                            });
                                            rs.MoveNext();
                                        }

                                        rs.MoveFirst();

                                        dynamic getOs = new ExpandoObject();
                                        getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                                        getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                                        getOs.listaOS = new[] { new { idOs = $"156-{rs.Fields.Item(0).Value}" } };

                                        exists = ClsEnvio.GetRecord(getOs, oBusinessObjectInfo.Type, sbo_company, ref sbo_application);

                                        UserObjects.OsMaster hd = new UserObjects.OsMaster
                                        {
                                            Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                            Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                            Header = new UserObjects.HeaderOs
                                            {
                                                IdOs = $"156-{rs.Fields.Item(0).Value}",
                                                FechaPactada = DateTime.Parse(rs.Fields.Item(1).Value.ToString()).ToString("yyyy-MM-dd").Replace("-", "/"),
                                                Cliente = rs.Fields.Item(2).Value.ToString(),
                                                NombreCliente = rs.Fields.Item(3).Value.ToString(),
                                                DireccionCliente = $"{rs.Fields.Item(4).Value}",
                                                DireccionCliente2 = $"{rs.Fields.Item(5).Value}, {rs.Fields.Item(6).Value}",
                                                Sitio = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", rs.Fields.Item(7).Value.ToString(), "WMS"),
                                                TipoOs = rs.Fields.Item(8).Value.ToString(),
                                                Destino = rs.Fields.Item(9).Value.ToString(),
                                                Campo01 = rs.Fields.Item(10).Value.ToString(),
                                                Campo02 = $"OV-{rs.Fields.Item(13).Value}",
                                                Campo03 = rs.Fields.Item(17).Value.ToString(),
                                                Detail = lines
                                            }
                                        };

                                        oGeneralData.SetProperty("U_JsonDest", hd.SerializeJson());
                                        oGeneralParams = oGeneralService.Add(oGeneralData);

                                        if (exists)
                                        {
                                            response = ClsEnvio.PatchRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                        if (!exists)
                                        {
                                            var envio = sbo_application.MessageBox("Documento no ha sido enviado, ¿Desea enviar el documento al WMS?", 2, "Si", "No");
                                            if (envio == 2) return;
                                            response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                    }

                                    sql = $@"
select a.""AbsEntry"", a.""PickDate"", c.""CardCode"", c.""CardName"", e.""StreetS"", e.""CountyS"", e.""CityS"", d.""WhsCode"", c.""U_IVS_TIPOOS"", c.""U_IVS_RUTA"", a.""Remarks"", d.""ItemCode"", b.""RelQtty"", c.""DocNum"", b.""U_IVS_UBIREPO"", b.""PickEntry"", null, c.""NumAtCard""
from OPKL a
inner join PKL1 b on b.""AbsEntry""=a.""AbsEntry""
inner join OINV c on c.""DocEntry""=b.""OrderEntry""
inner join INV1 d on d.""DocEntry""=c.""DocEntry"" and d.""LineNum""=b.""OrderLine""
inner join INV12 e on e.""DocEntry""=c.""DocEntry""
where a.""AbsEntry""={DocEntry} and a.""Status"" in ('Y','P','R') and b.""BaseObject""='13'
";
                                    rs.DoQuery(sql);

                                    if (rs.RecordCount > 0)
                                    {
                                        if (oUDT.UserFields.Fields.Item("U_17_3").Value.ToString() == "N") return;

                                        var lines = new List<UserObjects.DetailOs>();
                                        while (!rs.EoF)
                                        {
                                            lines.Add(new UserObjects.DetailOs
                                            {
                                                Producto = rs.Fields.Item(11).Value.ToString(),
                                                UnidadesOrdenadas = int.Parse(rs.Fields.Item(12).Value.ToString())
                                            });
                                            rs.MoveNext();
                                        }

                                        rs.MoveFirst();

                                        dynamic getOs = new ExpandoObject();
                                        getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                                        getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                                        getOs.listaOS = new[] { new { idOs = $"156-{rs.Fields.Item(0).Value}" } };

                                        exists = ClsEnvio.GetRecord(getOs, oBusinessObjectInfo.Type, sbo_company, ref sbo_application);

                                        UserObjects.OsMaster hd = new UserObjects.OsMaster
                                        {
                                            Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                            Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                            Header = new UserObjects.HeaderOs
                                            {
                                                IdOs = $"156-{rs.Fields.Item(0).Value}",
                                                FechaPactada = DateTime.Parse(rs.Fields.Item(1).Value.ToString()).ToString("yyyy-MM-dd").Replace("-", "/"),
                                                Cliente = rs.Fields.Item(2).Value.ToString(),
                                                NombreCliente = rs.Fields.Item(3).Value.ToString(),
                                                DireccionCliente = $"{rs.Fields.Item(4).Value}",
                                                DireccionCliente2 = $"{rs.Fields.Item(5).Value}, {rs.Fields.Item(6).Value}",
                                                Sitio = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", rs.Fields.Item(7).Value.ToString(), "WMS"),
                                                TipoOs = rs.Fields.Item(8).Value.ToString(),
                                                Destino = rs.Fields.Item(9).Value.ToString(),
                                                Campo01 = rs.Fields.Item(10).Value.ToString(),
                                                Campo02 = $"FV-{rs.Fields.Item(13).Value}",
                                                Campo03 = rs.Fields.Item(17).Value.ToString(),
                                                Detail = lines
                                            }
                                        };

                                        oGeneralData.SetProperty("U_JsonDest", hd.SerializeJson());
                                        oGeneralParams = oGeneralService.Add(oGeneralData);

                                        if (exists)
                                        {
                                            response = ClsEnvio.PatchRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                        if (!exists)
                                        {
                                            var envio = sbo_application.MessageBox("Documento no ha sido enviado, ¿Desea enviar el documento al WMS?", 2, "Si", "No");
                                            if (envio == 2) return;
                                            response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                    }

                                    sql = $@"
select a.""AbsEntry"", a.""PickDate"", c.""CardCode"", c.""CardName"", e.""Street"", e.""County"", e.""City"", d.""WhsCode"", c.""U_IVS_TIPOOS"", c.""U_IVS_RUTA"", a.""Remarks"", d.""ItemCode"", b.""RelQtty"", c.""DocNum"", b.""U_IVS_UBIREPO"", b.""PickEntry"", d.""FromWhsCod"", null
from OPKL a
inner join PKL1 b on b.""AbsEntry""=a.""AbsEntry""
inner join OWTQ c on c.""DocEntry""=b.""OrderEntry""
inner join WTQ1 d on d.""DocEntry""=c.""DocEntry"" and d.""LineNum""=b.""OrderLine""
inner join OWHS e on e.""WhsCode""=c.""ToWhsCode""
where a.""AbsEntry""={DocEntry} and a.""Status"" in ('Y','P','R') and b.""BaseObject""='1250000001'
";
                                    rs.DoQuery(sql);

                                    if (rs.RecordCount > 0)
                                    {
                                        if (oUDT.UserFields.Fields.Item("U_125_3").Value.ToString() == "N") return;

                                        var lines = new List<UserObjects.DetailOs>();
                                        while (!rs.EoF)
                                        {
                                            lines.Add(new UserObjects.DetailOs
                                            {
                                                Producto = rs.Fields.Item(11).Value.ToString(),
                                                UnidadesOrdenadas = int.Parse(rs.Fields.Item(12).Value.ToString())
                                            });
                                            rs.MoveNext();
                                        }

                                        rs.MoveFirst();

                                        dynamic getOs = new ExpandoObject();
                                        getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                                        getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                                        getOs.listaOS = new[] { new { idOs = $"156-{rs.Fields.Item(0).Value}" } };

                                        exists = ClsEnvio.GetRecord(getOs, oBusinessObjectInfo.Type, sbo_company, ref sbo_application);

                                        UserObjects.OsMaster hd = new UserObjects.OsMaster
                                        {
                                            Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                            Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                            Header = new UserObjects.HeaderOs
                                            {
                                                IdOs = $"156-{rs.Fields.Item(0).Value}",
                                                FechaPactada = DateTime.Parse(rs.Fields.Item(1).Value.ToString()).ToString("yyyy-MM-dd").Replace("-", "/"),
                                                Cliente = rs.Fields.Item(2).Value.ToString(),
                                                NombreCliente = rs.Fields.Item(3).Value.ToString(),
                                                DireccionCliente = $"{rs.Fields.Item(4).Value}",
                                                DireccionCliente2 = $"{rs.Fields.Item(5).Value}, {rs.Fields.Item(6).Value}",
                                                Sitio = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", rs.Fields.Item(16).Value.ToString(), "WMS"),
                                                SitioDestino = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", rs.Fields.Item(7).Value.ToString(), "WMS"),
                                                TipoOs = rs.Fields.Item(8).Value.ToString(),
                                                Destino = rs.Fields.Item(9).Value.ToString(),
                                                Campo01 = rs.Fields.Item(10).Value.ToString(),
                                                Campo02 = $"ST-{rs.Fields.Item(13).Value}",
                                                Detail = lines
                                            }
                                        };

                                        oGeneralData.SetProperty("U_JsonDest", hd.SerializeJson());
                                        oGeneralParams = oGeneralService.Add(oGeneralData);

                                        if (exists)
                                        {
                                            response = ClsEnvio.PatchRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                        if (!exists)
                                        {
                                            var envio = sbo_application.MessageBox("Documento no ha sido enviado, ¿Desea enviar el documento al WMS?", 2, "Si", "No");
                                            if (envio == 2) return;
                                            response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                    }

                                    sql = $@"
select a.""AbsEntry"", a.""PickDate"", c.""CardCode"", f.""CardName"", e.""Street"", e.""County"", e.""City"", c.""Warehouse"", a.""U_IVS_TIPOOS"", a.""U_IVS_RUTA"", a.""Remarks"", d.""ItemCode"", b.""RelQtty"", c.""DocNum"", b.""U_IVS_UBIREPO"", b.""PickEntry"", null, null
from OPKL a
inner join PKL1 b on b.""AbsEntry""=a.""AbsEntry""
inner join OWOR c on c.""DocEntry""=b.""OrderEntry""
inner join WOR1 d on d.""DocEntry""=c.""DocEntry"" and d.""LineNum""=b.""OrderLine""
inner join OWHS e on e.""WhsCode""=c.""Warehouse""
left join OCRD f on f.""CardCode""=c.""CardCode""
where a.""AbsEntry""={DocEntry} and a.""Status"" in ('Y','P','R') and b.""BaseObject""='202'
";
                                    rs.DoQuery(sql);

                                    if (rs.RecordCount > 0)
                                    {
                                        if (oUDT.UserFields.Fields.Item("U_202_3").Value.ToString() == "N") return;

                                        var lines = new List<UserObjects.DetailOs>();
                                        while (!rs.EoF)
                                        {
                                            lines.Add(new UserObjects.DetailOs
                                            {
                                                Producto = rs.Fields.Item(11).Value.ToString(),
                                                UnidadesOrdenadas = int.Parse(rs.Fields.Item(12).Value.ToString()),
                                                UbiRepo = rs.Fields.Item(14).Value.ToString()
                                            });
                                            rs.MoveNext();
                                        }

                                        rs.MoveFirst();

                                        dynamic getOs = new ExpandoObject();
                                        getOs.usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                                        getOs.password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode();
                                        getOs.listaOS = new[] { new { idOs = $"156-{rs.Fields.Item(0).Value}" } };

                                        exists = ClsEnvio.GetRecord(getOs, oBusinessObjectInfo.Type, sbo_company, ref sbo_application);

                                        UserObjects.OsMaster hd = new UserObjects.OsMaster
                                        {
                                            Usuario = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString(),
                                            Password = oUDT.UserFields.Fields.Item("U_Password").Value.ToString().Base64Decode(),
                                            Header = new UserObjects.HeaderOs
                                            {
                                                IdOs = $"156-{rs.Fields.Item(0).Value}",
                                                FechaPactada = DateTime.Parse(rs.Fields.Item(1).Value.ToString()).ToString("yyyy-MM-dd").Replace("-", "/"),
                                                Cliente = rs.Fields.Item(2).Value.ToString(),
                                                NombreCliente = rs.Fields.Item(3).Value.ToString(),
                                                DireccionCliente = $"{rs.Fields.Item(4).Value}",
                                                DireccionCliente2 = $"{rs.Fields.Item(5).Value}, {rs.Fields.Item(6).Value}",
                                                Sitio = ServiceLayer.GetEquivalencia(sbo_company, "Sitio", rs.Fields.Item(7).Value.ToString(), "WMS"),
                                                TipoOs = rs.Fields.Item(8).Value.ToString(),
                                                Destino = rs.Fields.Item(9).Value.ToString(),
                                                Campo01 = rs.Fields.Item(10).Value.ToString(),
                                                Campo02 = $"OF-{rs.Fields.Item(13).Value}",
                                                Detail = lines
                                            }
                                        };

                                        oGeneralData.SetProperty("U_JsonDest", hd.SerializeJson());
                                        oGeneralParams = oGeneralService.Add(oGeneralData);

                                        if (exists)
                                        {
                                            response = ClsEnvio.PatchRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
                                        if (!exists)
                                        {
                                            var envio = sbo_application.MessageBox("Documento no ha sido enviado, ¿Desea enviar el documento al WMS?", 2, "Si", "No");
                                            if (envio == 2) return;
                                            response = ClsEnvio.PostRecord(int.Parse(oGeneralParams.GetProperty("DocEntry").ToString()), sbo_company, ref sbo_application);
                                        }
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
                    var BttBase = oForm.Items.Item("56");
                    var BttDup = oForm.Items.Add("BttCancel", BoFormItemTypes.it_BUTTON);
                    BttDup.Left = BttBase.Left - 100;
                    BttDup.Width = 95;
                    BttDup.Top = BttBase.Top;
                    BttDup.LinkTo = "56";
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
                            getOs.listaOS = new[] { new { idOs = $"156-{oForm.DataSources.DBDataSources.Item("OPKL").GetValue("AbsEntry", 0)}" } };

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
                            getOs.listaOS = new[] { new { idOs = $"156-{oForm.DataSources.DBDataSources.Item("OPKL").GetValue("AbsEntry", 0)}" } };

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
                            getOs.idOs = $"156-{oForm.DataSources.DBDataSources.Item("OPKL").GetValue("AbsEntry", 0)}";

                            response = ClsEnvio.DeleteRecord(getOs, "156", sbo_company, ref sbo_application);
                        }
                        catch (Exception ex) { sbo_application.MessageBox(ex.Message); }
                    }
                }
            }
        }
    }
}
