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
    internal static class FrmEcuacion
    {
        private static class FormDesign
        {
            public const string FormMenu = "wms.07";
            public const string FormType = "ecu";
            public const string BttOK = "1";
            public const string BttCancel = "2";
            public const string GrdStock = "3";
            public const string TxtEcu = "4";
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
                    try
                    {
                        FormCreationPackage = (FormCreationParams)sbo_application.CreateObject(BoCreatableObjectType.cot_FormCreationParams);
                        string contenidoArchivo = Properties.Resources.ResourceManager.GetString(FormDesign.FormType);
                        string date = DateTime.Now.ToString("yyyyMMdd");
                        string time = DateTime.Now.ToString("hh:mm");

                        XmlDocument xmlFormulario = new XmlDocument();
                        xmlFormulario.LoadXml(contenidoArchivo);

                        FormCreationPackage.XmlData = xmlFormulario.InnerXml;
                        FormCreationPackage.UniqueID = Tools.Random().ToString();
                        oForm = sbo_application.Forms.AddEx(FormCreationPackage);
                        /*
                        SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item($"CFL_{FormDesign.TxtEcu}");
                        Conditions oCons = oCFL.GetConditions();
                        Condition oCon = oCon = oCons.Add();
                        oCon.Alias = "Status";
                        oCon.Operation = BoConditionOperation.co_EQUAL;
                        oCon.CondVal = "R";
                        oCFL.SetConditions(oCons);
                        */

                        oForm.Visible = true;
                    }
                    catch (Exception e) { sbo_application.MessageBox($"{e.Message}"); return; }
                }
            }
        }

        internal static void ItemEventHandler(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            switch (oItemEvent.ItemUID)
            {
                case FormDesign.TxtEcu:
                    TxtEcu(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;
            }
        }

      //  internal static void FormDataEventHandler(ref BusinessObjectInfo oBusinessObjectInfo, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        internal static void FormDataEventHandl(out bool bBubbleEvent)
        {
            bBubbleEvent = true;
        }

        private static void TxtEcu(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {

            }

            if (!oItemEvent.BeforeAction)
            {
                if (oItemEvent.EventType == BoEventTypes.et_CHOOSE_FROM_LIST)
                {
                    var oForm = sbo_application.Forms.Item(formUID);
                    IChooseFromListEvent oCFLEvent = (IChooseFromListEvent)(oItemEvent);
                    var oDT = oCFLEvent.SelectedObjects;

                    if (oDT != null)
                    {
                        try
                        {
                            var DocEntry = oDT.GetValue("DocEntry", 0).ToString();
                            oForm.DataSources.UserDataSources.Item($"UD_{FormDesign.TxtEcu}").ValueEx = DocEntry;
                            var Grid = oForm.Items.Item(FormDesign.GrdStock).Specific as Grid;
                            var sql = $"SELECT T1.\"ItemCode\" as \"Sku\", T1.\"ItemName\", T0.\"U_Sitio\", T2.\"WhsCode\", T0.\"U_Cantidad\"  \"Cantidad INVAS\", T0.\"U_CantidadSAP\" \"Cantidad SAP\", T0.\"U_Cantidad\"-T0.\"U_CantidadSAP\" \"Diferencia (WMS-SAP)\" FROM \"@IVS_DSTOCK\"  T0 INNER JOIN \"OITM\" T1 on T1.\"ItemCode\"=T0.\"U_ItemCode\" INNER JOIN \"OITW\" T2 on T2.\"ItemCode\" = T1.\"ItemCode\" INNER JOIN \"@IVS_CIAS\" T3 on T3.\"U_B1Value\"=T2.\"WhsCode\" and T3.\"U_InvasValue\"=T0.\"U_Sitio\" INNER JOIN \"@IVS_HSTOCK\" T4 on T4.\"DocEntry\"=T0.\"DocEntry\" WHERE T0.\"DocEntry\" ='{DocEntry}'";
                            Grid.DataTable.ExecuteQuery(sql);
                        }
                        catch  (Exception e){ sbo_application.MessageBox(e.Message); }
                    }
                }
            }
        }
    }
}
