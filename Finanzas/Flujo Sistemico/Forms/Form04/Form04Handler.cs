using PARARECA.Core;
using PARARECA.Services;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Linq;

namespace PARARECA.Forms.Form04
{

    

    public class Form04Handler(Application application, SAPbobsCOM.Company company) : IFormHandler
    {
        private readonly Application SBO_Application = application;
        private readonly SAPbobsCOM.Company _company = company;
        private Form oForm;
        private ItemEvent _lastEvent;
        private bool _initialLoad = false;

        private void OnItemPressed(string FormUID, ref ItemEvent pVal, ref bool BubbleEvent)
        {
            BubbleEvent = true;
            oForm = SBO_Application.Forms.Item(FormUID);

            switch (pVal.ItemUID)
            {
                
                case "BTNSALIR":
                    oForm.Close();
                    break;
            }
        }


        public void OnItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                if (pVal.BeforeAction)
                    return;


                switch (pVal.EventType)
                {
                    case BoEventTypes.et_FORM_VISIBLE:
                        if (!pVal.BeforeAction)
                        {
                            _initialLoad = false;
                            LoadFormData(FormUID);
                        }
                        break;

                        
                    case BoEventTypes.et_FORM_LOAD:
                        _initialLoad = false; // solo reseteamos
                        break;

                    case BoEventTypes.et_FORM_ACTIVATE:
                        if (!pVal.BeforeAction)
                        {
                            _initialLoad = false;
                   //         LoadFormData(FormUID);
                        }
                        break;

                    

                   /* case BoEventTypes.et_CLICK:
                        if (pVal.ItemUID == "GDFM" && pVal.Row >= 0)
                            OnButtonPressed();
                            _lastEvent = pVal; // guardamos la fila
                        break;
                   */


                    case BoEventTypes.et_CLICK:
                        if (pVal.ItemUID == "GDFM" && pVal.Row >= 0)
                            _lastEvent = pVal;
                        break;

                    case BoEventTypes.et_ITEM_PRESSED:
                        if (pVal.ItemUID == "BTNSALIR")
                            OnItemPressed(FormUID, ref pVal, ref BubbleEvent);

                        if (pVal.ItemUID == "GDFM" && pVal.Row >= 0)
                            _lastEvent = pVal;
                            OnButtonPressed();
                        break;

                    case BoEventTypes.et_FORM_CLOSE:
                        _initialLoad = false;
                        break;
                }

            }

            catch (Exception ex)
            {
                ShowError(ex.Message);
            }
        }

        // ============================================================
        // ⚡ CARGA PRINCIPAL DEL FORM
        // ============================================================
        private void LoadFormData(string FormUID)
        {
            try
            {
                if (_initialLoad) return;

                oForm = SBO_Application.Forms.Item(FormUID);
               
                oForm.PaneLevel = 0;

                if (!TryGetItem(oForm, "GDFM", out Item gridItem))
                {
                    ShowWarning("No existe el Grid GDFM.");
                    return;
                }

                oForm.Freeze(true);
                var tituloMasLargo = ReporteReglaService.Reglas
   .OrderByDescending(r => r.Titulo.Length)
   .FirstOrDefault();
                int count = tituloMasLargo.Titulo.Length;

                // Títulos y labels
                oForm.Title += $"    {DATOSPUBLICOS.Grupocuentas}";
                SetStatic("TXTDINNER", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
                SetStatic("TXTTIPOC", DATOSPUBLICOS.tipocambio);
                SetStatic("TXTMES", DATOSPUBLICOS.TituloGrilla);

                // Cargar Grid
                Grid oGrid = (Grid)gridItem.Specific;
                LoadGridData(oGrid);

                _initialLoad = true;
            }
            catch (Exception ex)
            {
                ShowError("Error al activar el formulario: " + ex.Message);
            }
            finally
            {
                oForm?.Freeze(false);
            }
        }

        // ============================================================
        // 📊 CARGA Y CONFIGURACIÓN DE LA GRID
        // ============================================================
        private void LoadGridData(Grid grid)
        {
            string query =
                $"EXEC SPA13_FS_DetalleCuenta '{DATOSPUBLICOS.TituloGrilla}', '{DATOSPUBLICOS.Grupocuentas}'";

            grid.DataTable.ExecuteQuery(query);

            if (grid.DataTable.IsEmpty)
            {
                grid.DataTable.Clear();
                return;
            }

            ConfigureGridColumns(grid);
            ConfigureGridFinalSettings(grid);
            //AutoFitColumns(grid);
            

            AutoAjustarTodasLasColumnas(grid);

            for (int c = 0; c < grid.Columns.Count; c++)
            {
                ((EditTextColumn)grid.Columns.Item(c)).Editable = false;
            }

        }

        // ============================================================
        // FUNCIONES UTILITARIAS
        // ============================================================
        private void SetStatic(string id, string caption)
        {
            var st = (StaticText)oForm.Items.Item(id).Specific;
            st.Caption = caption;
        }

        private bool TryGetItem(Form form, string id, out Item item)
        {
            try
            {
                item = form.Items.Item(id);
                return true;
            }
            catch
            {
                item = null;
                return false;
            }
        }

        private void ShowError(string msg) =>
            SBO_Application.StatusBar.SetText("❌ " + msg,
                BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);

        private void ShowWarning(string msg) =>
            SBO_Application.StatusBar.SetText("⚠ " + msg,
                BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);

        // ============================================================
        // 🔘 HANDLERS SECUNDARIOS
        // ============================================================
        private void OnButtonPressed()
        {
            try
            {
                if (_lastEvent == null || _lastEvent.Row < 0)
                {
                    ShowWarning("Debe seleccionar una fila.");
                    return;
                }

                Grid grid = (Grid)oForm.Items.Item("GDFM").Specific;

                int row = grid.GetDataTableRowIndex(_lastEvent.Row);
                if (row < 0)
                {
                    ShowWarning("Fila inválida.");
                    return;
                }

                // Guardamos valores en el módulo público antes de abrir Form05
                DATOSPUBLICOS.Cuentas = grid.DataTable.GetValue(0, row).ToString();
                DATOSPUBLICOS.NombreCuenta = grid.DataTable.GetValue(1, row).ToString();
                DATOSPUBLICOS.CuentasMonto = grid.DataTable.GetValue(2, row).ToString();

                AbrirForm05();
            }
            catch (Exception ex)
            {
                ShowError("Error al procesar selección: " + ex.Message);
            }
        }


        private void AbrirForm05()
        {
            try
            {
                // 1) Abrir Form05 usando el mismo cargador de formularios de tu AddOn
                FormLoader.CargarFormulario(SBO_Application, "Form05");

            /*    // 2) Obtener la instancia del formulario recién abierto
                var f05 = SBO_Application.Forms.ActiveForm;

                // 3) Cargar UserDataSources
                f05.DataSources.UserDataSources.Item("UDCTA").Value = DATOSPUBLICOS.Cuentas;
                f05.DataSources.UserDataSources.Item("UDNOM").Value = DATOSPUBLICOS.NombreCuenta;
                f05.DataSources.UserDataSources.Item("UDMON").Value = DATOSPUBLICOS.CuentasMonto;
            */
            }
            catch (Exception ex)
            {
                ShowError("Error al abrir Form05: " + ex.Message);
            }
        }



       
        // ============================================================
        // 🎨 CONFIGURACIÓN GRID
        // ============================================================
        private void ConfigureGridColumns(Grid grid)
        {
            for (int c = 0; c < grid.Columns.Count; c++)
            {
                var col = (EditTextColumn)grid.Columns.Item(c);
                col.TitleObject.Sortable = true;
            }
        }

        private void AutoAjustarTodasLasColumnas(Grid grid)
        {
            try
            {
                for (int c = 0; c < grid.Columns.Count; c++)
                {
                    var col = grid.Columns.Item(c);

                    // Toma el largo del título correcto
                    int maxLen = col.TitleObject.Caption.Length;

                    // Recorre las filas para obtener el valor más largo
                    for (int r = 0; r < grid.Rows.Count; r++)
                    {
                        string value = grid.DataTable.GetValue(c, r).ToString().Trim();

                        if (value.Length > maxLen)
                            maxLen = value.Length;
                    }

                    // Detectar si es numérico
                    bool esNumerico = EsColumnaNumerica(grid, c);

                    // Fórmula para SAP B1
                    int ancho = esNumerico ? (maxLen * 9) + 35 : (maxLen * 7) + 35;

                    if (ancho < 70) ancho = 70;
                    if (ancho > 420) ancho = 420;

                    col.Width = ancho;

                    // Alinear derecha si es numérico
                    if (esNumerico)
                    {
                        try { ((EditTextColumn)col).RightJustified = true; } catch { }
                    }
                }

            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "Error ajustando columnas: " + ex.Message,
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error
                );
            }
        }


        private bool EsColumnaNumerica(Grid grid, int colIndex)
        {
            for (int r = 0; r < grid.Rows.Count; r++)
            {
                string val = grid.DataTable.GetValue(colIndex, r).ToString().Trim();

                if (!double.TryParse(val, out _))
                    return false;
            }
            return true;
        }



        private void ConfigureGridFinalSettings(Grid grid)
        {
            int lastCol = grid.Columns.Count;

            for (int c = 0; c < grid.Columns.Count; c++)
            {
                var col = (EditTextColumn)grid.Columns.Item(c);
                bool numeric = true;

                for (int r = 0; r < grid.Rows.Count; r++)
                {
                    string value = grid.DataTable.GetValue(c, r).ToString();
                    if (!double.TryParse(value, out _))
                    {
                        numeric = false;
                        break;
                    }
                }

                if (numeric)
                {
                    col.RightJustified = true;
                    col.ColumnSetting.SumType = BoColumnSumType.bst_Auto;
                }
            }

            // Última columna resaltada
            int amarillo = 10092543;

            for (int r = 0; r < grid.Rows.Count; r++)
                grid.CommonSetting.SetCellBackColor(r + 1, lastCol, amarillo);
        }

        private void AutoFitColumns(Grid grid)
        {
            for (int c = 0; c < grid.Columns.Count; c++)
            {
                int maxLen = 0;

                for (int r = 0; r < grid.Rows.Count; r++)
                {
                    int len = grid.DataTable.GetValue(c, r).ToString().Length;
                    maxLen = Math.Max(maxLen, len);
                }

                grid.Columns.Item(c).Width = (maxLen * 7) + 30;
            }
        }
    }
}
