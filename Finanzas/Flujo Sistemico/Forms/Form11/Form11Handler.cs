using PARARECA.Core;
using PARARECA.Services;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Globalization;
using System.Linq;

namespace PARARECA.Forms.Form11
{
#pragma warning disable IDE0290
    public class Form11Handler : IFormHandler
    {
        private readonly Application SBO_Application;
        private readonly SAPbobsCOM.Company _company;

        private ItemEvent _lastEvent;
        private Form oForm;
        private bool _initialLoad = false;

        public Form11Handler(Application application, SAPbobsCOM.Company company)
        {
            SBO_Application = application;
            _company = company;
        }

        // ============================================================
        // 🔘 EVENTOS PRINCIPALES DEL FORM 06
        // ============================================================
        public void OnItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                switch (pVal.EventType)
                {
                    case BoEventTypes.et_FORM_LOAD:
                        if (!pVal.BeforeAction && pVal.FormTypeEx == "Form07")
                        {
                            _initialLoad = false;
                        }
                        break;

                    case BoEventTypes.et_FORM_VISIBLE:
                        if (!pVal.BeforeAction && pVal.FormTypeEx == "Form07")
                        {
                            if (!_initialLoad)
                            {
                                LoadFormData(FormUID);
                            }
                        }
                        break;

                   

                    case BoEventTypes.et_ITEM_PRESSED:
                        if (pVal.ItemUID == "BTF07_0")
                            OnItemPressed(FormUID, ref pVal, ref BubbleEvent);

                        if (pVal.ItemUID == "OG_F07" && pVal.Row >= 0)
                            _lastEvent = pVal;
                            OnButtonPressed();
                        break;

                    case BoEventTypes.et_FORM_CLOSE:
                        _initialLoad = false;
                        break;

                    case BoEventTypes.et_CLICK:
                        if (pVal.ItemUID == "OG_F07" && pVal.Row >= 0)
                            _lastEvent = pVal;
                        break;
                }
            }
            catch (Exception ex)
            {
                ShowError(ex.Message);
            }
        }

        // ============================================================
        // 🔘 BOTÓN CERRAR
        // ============================================================
        private void OnItemPressed(string FormUID, ref ItemEvent pVal, ref bool BubbleEvent)
        {
            BubbleEvent = true;
            oForm = SBO_Application.Forms.Item(FormUID);

            if (pVal.ItemUID == "BTF07_0")
                oForm.Close();
        }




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

                Grid grid = (Grid)oForm.Items.Item("OG_F07").Specific;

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

                AbrirForm07();
            }
            catch (Exception ex)
            {
                ShowError("Error al procesar selección: " + ex.Message);
            }
        }


        private void AbrirForm07()
        {
            try
            {
                // 1) Abrir Form05 usando el mismo cargador de formularios de tu AddOn
                FormLoader.CargarFormulario(SBO_Application, "Form07");
            }
            catch (Exception ex)
            {
                ShowError("Error al abrir Form07: " + ex.Message);
            }
        }


        // ============================================================
        // ⚡ CARGA PRINCIPAL DEL FORM
        // ============================================================
        private void LoadFormData(string FormUID)
        {
            try
            {
                oForm = SBO_Application.Forms.Item(FormUID);
                oForm.Freeze(true);

                oForm.PaneLevel = 0;

                if (!TryGetItem(oForm, "OG_F07", out Item gridItem))
                {
                    ShowWarning("No existe el Grid OG_F07.");
                    return;
                }

                // Validación de títulos
                var tituloMasLargo = ReporteReglaService.Reglas?
                    .OrderByDescending(r => r.Titulo?.Length ?? 0)
                    .FirstOrDefault();

                int count = tituloMasLargo?.Titulo?.Length ?? 0;

                // Encabezados
                oForm.Title += $"    {DATOSPUBLICOS.Grupocuentas}";
                SetStatic("ST_07_MD", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
                SetStatic("ST_07_VC", DATOSPUBLICOS.tipocambio);
                SetStatic("ST_07_PP", DATOSPUBLICOS.TituloGrilla);

                

                // Cargar cabecera del detalle
                CargarDatosForm07(oForm);

                // Cargar grid
                Grid oGrid = (Grid)gridItem.Specific;
                LoadGridData(oGrid);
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
        // 🔵 CARGA COMPLETA DEL FORM 05 (CAMPOS Y GRID)
        // ============================================================
        public void CargarDatosForm07(SAPbouiCOM.Form oForm)
        {
            try
            {
                oForm.Freeze(true);

                var (peridotitulo, numeroMestitulo) =
                    Calculomesperiodo(
                        DATOSPUBLICOS.TituloGrilla,
                        DATOSPUBLICOS.NOMBREMES,
                        DATOSPUBLICOS.PERIODO
                    );

                UpdateStaticText7(oForm, "ST_07_AA", peridotitulo);
                UpdateStaticText7(oForm, "ST_07_CC", DATOSPUBLICOS.Cuentas);
                UpdateStaticText7(oForm, "ST_07_NC", DATOSPUBLICOS.NombreCuenta);
                UpdateStaticText7(oForm, "ST_07_MD", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
                UpdateStaticText7(oForm, "ST_07_VC", DATOSPUBLICOS.tipocambio);
                UpdateStaticText7(oForm, "ST_07_PP", DATOSPUBLICOS.TituloGrilla);

                Item oGridItem = oForm.Items.Item("OG_F07");
                oGridItem.Enabled = false;

                Grid grid = (Grid)oGridItem.Specific;

                string query =
                    $"EXEC SPA13_FS_DetalleCuentaAdicional_Nivel4 '{numeroMestitulo}', '{peridotitulo}', NULL, '{DATOSPUBLICOS.Objeto6}'";

                grid.DataTable.ExecuteQuery(query);

                // Ajustes según cuenta
                if (DATOSPUBLICOS.NombreCuenta == "PROV. EXTRANJEROS - MERCADERIAS")
                    oGridItem.Width = 1310;

                if (DATOSPUBLICOS.NombreCuenta == "VENTAS NACIONALES")
                {
                    oForm.Width = 720;
                    oGridItem.Width = 630;
                }

                if (!grid.DataTable.IsEmpty)
                {
                    ConfigureGridColumns7(grid);
                    AdjustGridFinalSettings7(grid);
                    AjustarTamanioGrilla(oForm, "OG_F07");
                    _initialLoad = true;

                }
                else
                {
                    grid.DataTable.Clear();
                }
            }
            catch (Exception ex)
            {
                ShowError("Error Form07: " + ex.Message);
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        // ============================================================
        // 📊 CONFIGURACIÓN DE LA GRID
        // ============================================================
        private void LoadGridData(Grid grid)
        {
            // Puedes agregar más configuración aquí si quieres
            grid.AutoResizeColumns();
        }

        private (string, int) Calculomesperiodo(string nombreMestitulo, string nombreMes, string periodo)
        {
            DateTime fechaMes = DateTime.ParseExact(nombreMes, "MMMM", new CultureInfo("es-ES"));
            int numeroMes = fechaMes.Month;

            DateTime fechaTituloMes = DateTime.ParseExact(nombreMestitulo, "MMMM", new CultureInfo("es-ES"));
            int numeroMestitulo = fechaTituloMes.Month;

            int periodoActual = int.Parse(periodo);

            string peridotitulo =
                numeroMes <= numeroMestitulo ? periodo : (periodoActual + 1).ToString();

            return (peridotitulo, numeroMestitulo);
        }

        void AjustarTamanioGrilla(SAPbouiCOM.Form form, string gridItemId)
        {
            try
            {
                Item gridItem = form.Items.Item(gridItemId);
                Grid grid = (Grid)gridItem.Specific;

                grid.AutoResizeColumns();

                int rows = grid.Rows.Count;
                int headerHeight = 22;
                int rowHeight = 17;
                int padding = 8;
                int maxVisibleRows = 18;

                int visibleRows = Math.Min(rows, maxVisibleRows);
                int targetHeight = headerHeight + (visibleRows * rowHeight) + padding;

                int maxHeightAllowed = form.Height - gridItem.Top - 20;
                if (targetHeight > maxHeightAllowed)
                    targetHeight = maxHeightAllowed;

                if (targetHeight < 60)
                    targetHeight = 60;

                gridItem.Height = targetHeight;
            }
            catch { }
        }

        void ConfigureGridColumns7(Grid grid)
        {
            ApplyColumnSettings7(grid);
        }

        void ApplyColumnSettings7(Grid grid)
        {
            int white = 0xFFFFFF;
       //     int azul = 0xFFCC50;

            for (int c = 0; c < grid.Columns.Count; c++)
            {
                var col = (EditTextColumn)grid.Columns.Item(c);
                col.TitleObject.Sortable = true;
                col.RightJustified = c >= 8;
            }

            for (int r = 0; r < grid.Rows.Count; r++)
            {
                int color = (r % 2 == 0) ? white : white;

                for (int c = 0; c < grid.Columns.Count; c++)
                    grid.CommonSetting.SetCellBackColor(r + 1, c + 1, color);
            }
        }




        void AdjustGridFinalSettings7(Grid grid)
        {
            int last = grid.Columns.Count - 1;

            bool esVentas = DATOSPUBLICOS.NombreCuenta == "VENTAS NACIONALES";

            // Configurar sumatoria
            for (int c = 0; c < grid.Columns.Count; c++)
            {
                var col = (EditTextColumn)grid.Columns.Item(c);

                col.ColumnSetting.SumType =
                    (esVentas && c == last) ? BoColumnSumType.bst_Auto : BoColumnSumType.bst_None;

                col.RightJustified = c == last;
            }

            if (esVentas)
                grid.CommonSetting.SeparateLine(4, 0, BoSeparateLineType.slt_Top, true);

            grid.SelectionMode = BoMatrixSelect.ms_Auto;

            // ============================
            // 🎨 PINTAR SOLO EL TOTAL SAP
            // ============================

            try
            {
                int amarillo = 10092543;

                // SAP: fila virtual = 0
                grid.CommonSetting.SetRowBackColor(0, amarillo);

                // SAP: columna del total = columns.Count (+1)
                int totalCol = grid.Columns.Count;
                grid.CommonSetting.SetCellBackColor(0, totalCol, amarillo);
            }
            catch { }
        }



        

        // ============================================================
        // 🟦 UTILIDADES
        // ============================================================
        bool TryGetItem(Form form, string itemUID, out Item item)
        {
            try
            {
                item = form.Items.Item(itemUID);
                return true;
            }
            catch
            {
                item = null;
                return false;
            }
        }

        void SetStatic(string id, string value)
        {
            try
            {
                Item item;
                try { item = oForm.Items.Item(id); }
                catch { return; }

                StaticText st = (StaticText)item.Specific;
                st.Caption = value ?? "";
            }
            catch { }
        }

        void UpdateStaticText7(SAPbouiCOM.Form form, string id, string caption)
        {
            try
            {
                Item item;
                try { item = form.Items.Item(id); }
                catch
                {
                    SBO_Application.SetStatusBarMessage(
                        $"No existe el ítem: {id}",
                        BoMessageTime.bmt_Short,
                        false);
                    return;
                }

                StaticText st = (StaticText)item.Specific;
                st.Caption = caption ?? "";
            }
            catch (Exception ex)
            {
                ShowError($"Error asignando valor a {id}: {ex.Message}");
            }
        }

        private void ShowError(string msg)
        {
            SBO_Application.StatusBar.SetText(
                "❌ " + msg,
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Error);
        }

        private void ShowWarning(string msg)
        {
            SBO_Application.StatusBar.SetText(
                "⚠️ " + msg,
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Warning);
        }

    }
}
