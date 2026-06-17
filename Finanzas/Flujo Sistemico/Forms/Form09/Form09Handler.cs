using PARARECA.Core;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;



namespace PARARECA.Forms.Form09
{
    public class Form09Handler(Application application, SAPbobsCOM.Company company) : IFormHandler
    {
        private readonly Application SBO_Application = application;
        private readonly SAPbobsCOM.Company _company = company;



        // Recordset
        private SAPbobsCOM.Recordset rss;

        // Estado
        private Form oForm;
        private bool _formLoadInitial = false;

        // Config visual
        private const int width = 60;
        private const int widthMTF9 = 100;
        private const int height = 16;
        private const int fontSize = 12;

         public bool rightJustified = true;

        private double deudavencida = 0;
        private readonly EditTextColumn EdiColGrid;

        //  public string[] itemIDs = { "ITMF901", "ITMF902", "ITMF903", "ITMF904", "ITMF905", "ITMF906" };
        //   public string[] itemIDsv = { "MTF901", "MTF902", "MTF903", "MTF904", "MTF905", "MTF906" };
#pragma warning disable IDE0300, IDE0305
        public static readonly int[] Codigos = { 901, 902, 903, 904, 905, 906 };
        public string[] itemIDs = Codigos.Select(n => $"ITMF{n}").ToArray();
        public string[] itemIDsv = Codigos.Select(n => $"MTF{n}").ToArray();

#pragma warning restore IDE0300, IDE0305

        // ================================================================
        // CONTROLADOR GENERAL DE EVENTOS
        // ================================================================

        public void OnItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            
            try
            {
                if (pVal.BeforeAction)
                {
                    return;
                }

                switch (pVal.EventType)
                {
                    case BoEventTypes.et_FORM_LOAD:
                        _formLoadInitial = false;
                        break;

                     case BoEventTypes.et_FORM_ACTIVATE:
                        if (!_formLoadInitial)
                        {
                            OnFormActivate(FormUID);
                        }
                            break;
 
                    case BoEventTypes.et_ITEM_PRESSED:
                        if (pVal.ItemUID == "BTNGCF9" || pVal.ItemUID == "BTNSALF9")
                        {
                            OnItemPressed(FormUID, ref pVal, ref BubbleEvent);
                        }
                        break;

                    case BoEventTypes.et_COMBO_SELECT:
                        ProcesarCambioCombo(FormUID, ref pVal);
                        break;

                    case BoEventTypes.et_FORM_CLOSE:
                        if (!pVal.BeforeAction)
                        {
                            _formLoadInitial = false;
                            oForm = null;
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText("❌ Form09 Error: " + ex.Message,
                    BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }

        // ================================================================
        // EVENTO CAMBIO COMBOBOX
        // ================================================================
        private void ProcesarCambioCombo(string FormUID, ref ItemEvent pVal)
        {
            try
            {
                if (oForm == null)
                    oForm ??= SBO_Application.Forms.Item(FormUID);


                ComboBox comboBox = (ComboBox)oForm.Items.Item(pVal.ItemUID).Specific;
                string selectedValue = comboBox.Selected.Value;

                // Obtener clave desde la grilla principal
                Grid grid = (Grid)oForm.Items.Item("G_DFF9").Specific;
                if (grid.DataTable.Rows.Count == 0)
                {
                    SBO_Application.StatusBar.SetText("⚠ La grilla está vacía",
                        BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                    return;
                }

                string keydata = grid.DataTable.GetValue(0, 0).ToString();

                UserTable oUserTable = _company.UserTables.Item("ZDISDEUCA");

                if (oUserTable.GetByKey(keydata))
                {
                    oUserTable.UserFields.Fields.Item("U_APLICAR").Value = selectedValue;

                    if (oUserTable.Update() == 0)
                    {
                        SBO_Application.StatusBar.SetText(
                            $"Actualizado registro N° {keydata}",
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                    }
                    else
                    {
                        SBO_Application.StatusBar.SetText(
                            _company.GetLastErrorDescription(),
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }

                Marshal.ReleaseComObject(oUserTable);
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "❌ Error Combo: " + ex.Message,
                    BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }

        // ================================================================
        // BOTONES DEL FORMULARIO
        // ================================================================
        private void OnItemPressed(string FormUID, ref ItemEvent pVal, ref bool BubbleEvent)
        {
            BubbleEvent = true;
            oForm = SBO_Application.Forms.Item(FormUID);

            switch (pVal.ItemUID)
            {
                case "BTNGCF9":
                    GuardarCambios();
                    break;

                case "BTNSALF9":
                    oForm.Close();
                    break;
            }
        }

        // ================================================================
        // GENERADOR DE KEY ALEATORIA
        // ================================================================
        public static string GenerateRandomKey(int length)
        {
            using var rng = new RNGCryptoServiceProvider();
            byte[] byteArray = new byte[length];
            rng.GetBytes(byteArray);

            StringBuilder sb = new(length);
            foreach (byte b in byteArray)
            {
                sb.Append((b % 62).ToString("X2"));
            }
            return sb.ToString();
        }

        // ================================================================
        // GUARDAR CAMBIOS COMPLETO
        // ================================================================
        private void GuardarCambios()
        {
            try
            {
                string newKey = GenerateRandomKey(4);

                UserTable oUserTable = _company.UserTables.Item("ZDISDEUCA");

                // Desactivar registro anterior
                Recordset oRS = (Recordset)_company.GetBusinessObject(BoObjectTypes.BoRecordset);
                oRS.DoQuery("SELECT Code FROM [@ZDISDEUCA] WHERE U_ACTIVO = 'S'");
                if (!oRS.EoF)
                {
                    string old = oRS.Fields.Item("Code").Value.ToString();
                    if (oUserTable.GetByKey(old))
                    {
                        oUserTable.UserFields.Fields.Item("U_ACTIVO").Value = "N";
                        oUserTable.Update();
                    }
                }
                Marshal.ReleaseComObject(oRS);

                // Nuevo registro
                oUserTable.Code = newKey;
                oUserTable.Name = newKey;

                oUserTable.UserFields.Fields.Item("U_CLAVE").Value = newKey;
                oUserTable.UserFields.Fields.Item("U_MES01").Value = oForm.DataSources.UserDataSources.Item("UD_01").ValueEx;
                oUserTable.UserFields.Fields.Item("U_MES02").Value = oForm.DataSources.UserDataSources.Item("UD_02").ValueEx;
                oUserTable.UserFields.Fields.Item("U_MES03").Value = oForm.DataSources.UserDataSources.Item("UD_03").ValueEx;
                oUserTable.UserFields.Fields.Item("U_MES04").Value = oForm.DataSources.UserDataSources.Item("UD_04").ValueEx;
                oUserTable.UserFields.Fields.Item("U_MES05").Value = oForm.DataSources.UserDataSources.Item("UD_05").ValueEx;
                oUserTable.UserFields.Fields.Item("U_MES06").Value = oForm.DataSources.UserDataSources.Item("UD_06").ValueEx;
                oUserTable.UserFields.Fields.Item("U_APLICAR").Value = oForm.DataSources.UserDataSources.Item("UD_16").ValueEx;
                oUserTable.UserFields.Fields.Item("U_ACTIVO").Value = "S";

                if (oUserTable.Add() != 0)
                {
                    throw new Exception(_company.GetLastErrorDescription());
                }

                SBO_Application.StatusBar.SetText("Registro guardado correctamente ✔",
                    BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);

                Marshal.ReleaseComObject(oUserTable);
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText("❌ Error Guardar: " + ex.Message,
                    BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }



       

        // ================================================================
        // FORM ACTIVATE
        // ================================================================
        private void OnFormActivate(string FormUID)
        {
            oForm = SBO_Application.Forms.Item(FormUID);
            
           

            if (_formLoadInitial)
            {
                return;
            }

            if (!TryGetItem(oForm, "G_DFF9", out Item oItem))
            {
                SBO_Application.StatusBar.SetText(
                    "⚠ No existe el Grid OG_F10",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Warning
                );
                return;
            }

           
            try
            {
                oForm.Freeze(true);
                oForm.PaneLevel = 1;
                oForm.Left = 540;
                oForm.Top = 150;
                oForm.Items.Item("ITMF9MG").RightJustified = true;
                oForm.Items.Item("ITMF9MG").Height = 20;
                oForm.Items.Item("ITMF9MG").FontSize = 12;
                oForm.Items.Item("ITMF9TG").Height = 20;
                oForm.Items.Item("ITMF9TG").Width = 50;
                oForm.Items.Item("ITMF9TG").FontSize = 12;
                oForm.Items.Item("ITMF9TG").RightJustified = rightJustified;
                oForm.Items.Item("CBXF916").Height = 20;
                oForm.Items.Item("CBXF916").FontSize = 12;

                foreach (string itemID in itemIDs)
                {
                    var item = oForm.Items.Item(itemID);
                    item.Width = width;
                    item.Height = height;
                    item.FontSize = fontSize;
                    item.RightJustified = rightJustified;
                    //      item.BackColor = 0xC5BEB0;
                    item.ForeColor = 0xFF0000;
                }

                int argbHighlight = 0x9090EE;
                int redColor = 0xFF0000;
                foreach (string itemID in itemIDsv)
                {
                    var item = oForm.Items.Item(itemID);
                    item.Width = widthMTF9;
                    item.Height = height;
                    item.FontSize = fontSize;
                    item.RightJustified = rightJustified;
                    //   item.BackColor = 0x25A8F9;
                    item.ForeColor = 0xFF0000;

                }

                Grid oGrid = (Grid)oItem.Specific;
                oGrid.DataTable.Clear();
                // ---------------- Grilla principal ----------------
                oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_ParametroDistribucionMensual");

                if (oGrid.DataTable.Rows.Count > 0)
                {

                    for (int i = 0; i < oGrid.Columns.Count; i++)
                    {
                        oGrid.Columns.Item(i).Editable = false;
                    }

                  
                    oGrid.Rows.SelectedRows.Add(0);

                    // Cargar detalle
                    AsignarRecordset();
                    rss.DoQuery("EXEC SPA13_FS_DetalleDistribucion");

                    if (!rss.EoF)
                    {
                        oForm.DataSources.UserDataSources.Item("UD_01").ValueEx = FormatSAP(rss.Fields.Item("MES_1").Value);
                        oForm.DataSources.UserDataSources.Item("UD_02").ValueEx = FormatSAP(rss.Fields.Item("MES_2").Value);
                        oForm.DataSources.UserDataSources.Item("UD_03").ValueEx = FormatSAP(rss.Fields.Item("MES_3").Value);
                        oForm.DataSources.UserDataSources.Item("UD_04").ValueEx = FormatSAP(rss.Fields.Item("MES_4").Value);
                        oForm.DataSources.UserDataSources.Item("UD_05").ValueEx = FormatSAP(rss.Fields.Item("MES_5").Value);
                        oForm.DataSources.UserDataSources.Item("UD_06").ValueEx = FormatSAP(rss.Fields.Item("MES_6").Value);
                        oForm.DataSources.UserDataSources.Item("UD_16").ValueEx = Convert.ToString(rss.Fields.Item("APLICAR").Value);
                    }

                    CerrarRecordSet();
                }

                // ---------------- Total deuda vencida ----------------
                AsignarRecordset();
                rss.DoQuery("EXEC SPA13_FS_DeudaVencidaTotal");

                if (!rss.EoF)
                {
                    deudavencida = Convert.ToDouble(rss.Fields.Item("DEUDA").Value);
                    string formatted = "$ " + deudavencida.ToString("#,##0", CultureInfo.InvariantCulture);
                    oForm.DataSources.UserDataSources.Item("UD_MG").ValueEx = formatted;
                }

                CerrarRecordSet();

                // ---------------- Cálculo mensual ----------------
                CalcularDistribucion();

                SumEditTextValues(oForm);
                _formLoadInitial = true;
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText("❌ Init Error: " + ex.Message,
                    BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
            finally
            {

                oForm.Freeze(false);
                var txt = (SAPbouiCOM.EditText)oForm.Items.Item("ITMF901").Specific;
                txt.Item.Click();
                txt.Active = true;

            }
        }

        private bool TryGetItem(Form f, string uid, out Item item)
        {
            item = null;
            try
            {
                item = f.Items.Item(uid);
                return true;
            }
            catch
            {
                return false;
            }
        }


       

        // ================================================================
        // CALCULAR DISTRIBUCIÓN
        // ================================================================
        private void CalcularDistribucion()
        {
#pragma warning disable IDE0300, IDE0305
            var culture = new CultureInfo("en-US");
            string[] meses = { "UD_01", "UD_02", "UD_03", "UD_04", "UD_05", "UD_06" };
#pragma warning restore IDE0300, IDE0305
            foreach (string mes in meses)
            {
                string txt = oForm.DataSources.UserDataSources.Item(mes).ValueEx.Trim();
                if (!double.TryParse(txt, NumberStyles.Any, culture, out double porc))
                    porc = 0;

                double monto = Math.Round((deudavencida * porc) / 100, 0);

                string target = mes.Replace("UD_", "UD_M");
                oForm.DataSources.UserDataSources.Item(target).ValueEx =
                    "$ " + monto.ToString("#,##0", culture);
            }
        }

        // ================================================================
        // HELPERS
        // ================================================================
        private void AsignarRecordset()
        {
            CerrarRecordSet();
            rss = (SAPbobsCOM.Recordset)_company.GetBusinessObject(BoObjectTypes.BoRecordset);
        }

        private void CerrarRecordSet()
        {
            if (rss != null)
            {
                Marshal.ReleaseComObject(rss);
                rss = null;
            }
        }

        private string FormatSAP(object val)
        {
            try
            {
                return Convert.ToDecimal(val).ToString("0.##", CultureInfo.InvariantCulture);
            }
            catch { return ""; }
        }

        // SUMA FINAL
        public void SumEditTextValues(Form form)
        {
            var culture = new CultureInfo("en-US");
            double total = 0;

            for (int i = 901; i <= 906; i++)
            {
                string id = "ITMF" + i;
                EditText txt = (EditText)form.Items.Item(id).Specific;

                if (double.TryParse(txt.Value, NumberStyles.Any, culture, out double v))
                    total += v;
            }

            form.DataSources.UserDataSources.Item("UD_TG").ValueEx =
                total.ToString("0.##", culture);
        }
    }
}
