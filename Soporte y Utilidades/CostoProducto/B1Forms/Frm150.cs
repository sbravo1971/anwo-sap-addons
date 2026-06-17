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
    internal static class Frm150
    {
        private static class FormDesign
        {
            public const string FormType = "150";
            public const string Table = "OITM";
            public const string BttCosto = "2";
        }
        internal static void ItemEventHandler(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            bBubbleEvent = true;
            switch (oItemEvent.ItemUID)
            {
                case "BttCosto":
                    BttCosto(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
                    break;
            }

            if (!!oItemEvent.BeforeAction && oItemEvent.EventType == BoEventTypes.et_FORM_LOAD)
            {
                var oForm = sbo_application.Forms.Item(formUID);

                if (!oForm.Title.Contains("Borrador"))
                {
                    var BttBase = oForm.Items.Item("2");
                    //   var BttDup = oForm.Items.Add("BttCancel", BoFormItemTypes.it_BUTTON);
                    var BttCosto = oForm.Items.Add("BttCosto", BoFormItemTypes.it_BUTTON);
                    BttCosto.Left = BttBase.Left + 100;
                    BttCosto.Width = 95;
                    BttCosto.Top = BttBase.Top;
                    BttCosto.LinkTo = "2";
                    ((Button)BttCosto.Specific).Caption = "Costo Inicial";
                }
            }
        }



        private static void BttCosto(string formUID, ref ItemEvent oItemEvent, out bool bBubbleEvent, SAPbobsCOM.Company sbo_company, ref Application sbo_application)
        {
            bBubbleEvent = true;
            if (oItemEvent.BeforeAction)
            {
                var oForm = sbo_application.Forms.Item(formUID);
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                        try
                        {
                        sbo_application.MessageBox("Ingrese el valor del costo del articulo");
                        }
                        catch (Exception ex) { sbo_application.MessageBox(ex.Message); }
                    
                }
            }

            if (!oItemEvent.BeforeAction)
            {
                var oForm = sbo_application.Forms.Item(formUID);
                if (oItemEvent.EventType == BoEventTypes.et_CLICK)
                {
                    try
                    {
                        sbo_application.MessageBox("Actualización realizada");
                    }
                    catch (Exception ex) { sbo_application.MessageBox(ex.Message); }
                    
                }
            }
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
                        
                            try
                            {
                             


                            }
                            catch (Exception e) { sbo_application.MessageBox(e.Message); }
                    }
                }
            }
        }
    }
}
