using PARARECA.Core;
using SAPbouiCOM;
using System;

namespace PARARECA.Forms.Form10
{
    public class Form10Handler(Application application, SAPbobsCOM.Company company) : IFormHandler
    {
        private readonly Application SBO_Application = application;
        private readonly SAPbobsCOM.Company _company = company;
        private Form oForm;
        private bool _formLoadInitial = false;

        // ============================================================
        // 🎯 CONTROLADOR PRINCIPAL DE EVENTOS
        // ============================================================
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
                        OnFormActivate(FormUID);
                        break;

                    case BoEventTypes.et_ITEM_PRESSED:
                        if (pVal.ItemUID == "BTF10_0" || pVal.ItemUID == "BTF10_1")
                        {
                            OnItemPressed(FormUID, ref pVal, ref BubbleEvent);
                        }

                        break;

                    case BoEventTypes.et_COMBO_SELECT:
                        ProcesarCambioCombo(FormUID, ref pVal);
                        break;
                    case BoEventTypes.et_FORM_CLOSE:
                        // Este evento se dispara tanto al hacer clic en la X
                        // como cuando tú llamas oForm.Close() desde el botón "Salir".
                        if (!pVal.BeforeAction)
                        {
                            // El formulario ya se está cerrando -> limpia estado
                            _formLoadInitial = false;
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "❌ Error: " + ex.Message,
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error
                );
            }
        }

        // ============================================================
        // 🟦 ACTIVACIÓN DEL FORMULARIO
        // ============================================================
        private void OnFormActivate(string FormUID)
        {
            try
            {
                oForm = SBO_Application.Forms.Item(FormUID);
                oForm.Freeze(true);

                if (_formLoadInitial)
                {
                    return;
                }

                if (!TryGetItem(oForm, "OG_F10", out Item oItem))
                {
                    SBO_Application.StatusBar.SetText(
                        "⚠ No existe el Grid OG_F10",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Warning
                    );
                    return;
                }

                Grid oGrid = (Grid)oItem.Specific;

                oGrid.DataTable.Clear();
                oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_Modelosinformefinanciero");

                ConfigurarColumnas(oGrid);

                oForm.Left = 540;
                oForm.Top = 150;
                oForm.PaneLevel = 3;

                _formLoadInitial = true;

                SBO_Application.StatusBar.SetText(
                    "✔ Form10 activado.",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Success
                );
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "❌ Error activando Form10: " + ex.Message,
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error
                );
            }
            finally
            {
                oForm?.Freeze(false);
            }
        }

        // ============================================================
        // 📌 CONFIGURACIÓN COMPLETA DE LA GRILLA
        // ============================================================
        private void ConfigurarColumnas(Grid oGrid)
        {
            try
            {
                for (int i = 0; i < oGrid.Columns.Count; i++)
                {
                    oGrid.Columns.Item(i).Editable = false;
                }

                // 0 = Id
                // 1 = Título
                // 2 = Tipo
                // 3 = Nivel
                // 4 = Nivel del árbol / Grupo
                oGrid.Columns.Item(2).Editable = (DATOSPUBLICOS.usuariosap == "manager");
                oGrid.Columns.Item(3).Editable = true;
                oGrid.Columns.Item(4).Editable = (DATOSPUBLICOS.usuariosap == "manager");

                ConfigurarComboColumnas(oGrid);
                NormalizarValores(oGrid);

                oGrid.AutoResizeColumns();
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "❌ Error configurando columnas: " + ex.Message,
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error
                );
            }
        }

        // ============================================================
        // 🧰 CONFIGURACIÓN DE COMBOS
        // ============================================================
        private void ConfigurarComboColumnas(Grid oGrid)
        {
            try
            {
                // ----- Columna 2: Tipo -----
                SAPbouiCOM.GridColumn colTipo = oGrid.Columns.Item(2);
                colTipo.Editable = (DATOSPUBLICOS.usuariosap == "manager");
                colTipo.Type = SAPbouiCOM.BoGridColumnType.gct_ComboBox;

                SAPbouiCOM.ComboBoxColumn cbTipo =
                    (SAPbouiCOM.ComboBoxColumn)oGrid.Columns.Item(2);

                LimpiarValidValues(cbTipo.ValidValues);

                cbTipo.ValidValues.Add("Normal", "Normal");
                cbTipo.ValidValues.Add("Fórmula", "Fórmula");
                cbTipo.ValidValues.Add("CalculoR", "CalculoR");
                cbTipo.DisplayType = SAPbouiCOM.BoComboDisplayType.cdt_Description;

                // ----- Columna 3: Nivel -----
                SAPbouiCOM.GridColumn colNivel = oGrid.Columns.Item(3);
                colNivel.Editable = true;
                colNivel.Type = SAPbouiCOM.BoGridColumnType.gct_ComboBox;

                SAPbouiCOM.ComboBoxColumn cbNivel =
                    (SAPbouiCOM.ComboBoxColumn)oGrid.Columns.Item(3);

                LimpiarValidValues(cbNivel.ValidValues);

                for (int i = 1; i <= 50; i++)
                {
                    cbNivel.ValidValues.Add(i.ToString(), i.ToString());
                }

                cbNivel.DisplayType = SAPbouiCOM.BoComboDisplayType.cdt_Description;

                // ----- Columna 4: Grupo / Nivel árbol -----
                SAPbouiCOM.GridColumn colGrupo = oGrid.Columns.Item(4);
                colGrupo.Editable = (DATOSPUBLICOS.usuariosap == "manager");
                colGrupo.Type = SAPbouiCOM.BoGridColumnType.gct_ComboBox;

                SAPbouiCOM.ComboBoxColumn cbGrupo =
                    (SAPbouiCOM.ComboBoxColumn)oGrid.Columns.Item(4);

                LimpiarValidValues(cbGrupo.ValidValues);

                for (int i = 1; i <= 6; i++)
                {
                    cbGrupo.ValidValues.Add(i.ToString(), i.ToString());
                }

                cbGrupo.DisplayType = SAPbouiCOM.BoComboDisplayType.cdt_Description;
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "⚠ Error configurando combos: " + ex.Message,
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Warning
                );
            }
        }

        // Helper para limpiar ValidValues (no existe .Clear())
        private void LimpiarValidValues(SAPbouiCOM.ValidValues validValues)
        {
            for (int i = validValues.Count - 1; i >= 0; i--)
            {
                validValues.Remove(i, SAPbouiCOM.BoSearchKey.psk_Index);
            }
        }

        // ============================================================
        // 🧹 NORMALIZAR VALORES VACÍOS
        // ============================================================
        private void NormalizarValores(Grid grid)
        {
            SAPbouiCOM.DataTable dt = grid.DataTable;

            int colTipoIndex = 2;
            int colNivelIndex = 3;
            int colGrupoIndex = 4;

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                object vTipo = dt.GetValue(colTipoIndex, i);
                if (vTipo == null || string.IsNullOrWhiteSpace(vTipo.ToString()))
                {
                    dt.SetValue(colTipoIndex, i, "Normal");
                }

                object vNivel = dt.GetValue(colNivelIndex, i);
                if (vNivel == null || string.IsNullOrWhiteSpace(vNivel.ToString()))
                {
                    dt.SetValue(colNivelIndex, i, "1");
                }

                object vGrupo = dt.GetValue(colGrupoIndex, i);
                if (vGrupo == null || string.IsNullOrWhiteSpace(vGrupo.ToString()))
                {
                    dt.SetValue(colGrupoIndex, i, "1");
                }
            }
        }

        // ============================================================
        // 🎯 CAMBIO DE COMBOBOX
        // ============================================================
        private void ProcesarCambioCombo(string FormUID, ref ItemEvent pVal)
        {
            try
            {
                Form form = SBO_Application.Forms.Item(FormUID);
                Grid grid = (Grid)form.Items.Item("OG_F10").Specific;

                if (pVal.Row < 0)
                {
                    return;
                }

                if (grid.Columns.Item(pVal.ColUID) is not ComboBoxColumn combo)
                {
                    return;
                }

                SAPbouiCOM.ValidValue sel = combo.GetSelectedValue(pVal.Row);
                if (sel == null)
                {
                    return;
                }

                SBO_Application.StatusBar.SetText(
                    "✔ Valor cambiado a " + sel.Value,
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Success
                );
            }
            catch
            {
                // Ignoramos errores menores
            }
        }

        // ============================================================
        // 🟢 BOTONES
        // ============================================================
        private void OnItemPressed(string FormUID, ref ItemEvent pVal, ref bool BubbleEvent)
        {
            BubbleEvent = true;
            oForm = SBO_Application.Forms.Item(FormUID);

            switch (pVal.ItemUID)
            {
                case "BTF10_1":
                    GuardarCambios();
                    break;

                case "BTF10_0":
                    oForm.Close();
                    break;
            }
        }

        // ============================================================
        // 💾 GUARDAR CAMBIOS (ACTUALIZA TODA LA GRILLA + OFRC)
        // ============================================================
        private void GuardarCambios()
        {
            try
            {
                Grid oGrid = (Grid)oForm.Items.Item("OG_F10").Specific;
                SAPbouiCOM.DataTable dt = oGrid.DataTable;

                bool todoOk = true;

                // 1) Template OFRC desde ZCONPRED
                string templateId = null;
                SAPbobsCOM.UserTable oUDTConfig = _company.UserTables.Item("ZCONPRED");
                if (oUDTConfig.GetByKey("1"))
                {
                    templateId = oUDTConfig.UserFields.Fields.Item("U_PRE_COD_PRD").Value.ToString();
                }

                // 2) Objetos DI
                SAPbobsCOM.UserTable oUDT = _company.UserTables.Item("ZREGLAPRE");
                SAPbobsCOM.Recordset oRecordset =
                    (SAPbobsCOM.Recordset)_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                int colId = 0;
                int colTipo = 2;
                int colNivel = 3;
                int colGrupo = 4;

                for (int row = 0; row < dt.Rows.Count; row++)
                {
                    string id = dt.GetValue(colId, row)?.ToString().Trim();
                    if (string.IsNullOrEmpty(id))
                    {
                        continue;
                    }

                    string tipo = (dt.GetValue(colTipo, row)?.ToString() ?? "").Trim().Replace("'", "''");
                    string nivel = (dt.GetValue(colNivel, row)?.ToString() ?? "").Trim().Replace("'", "''");
                    string grupo = (dt.GetValue(colGrupo, row)?.ToString() ?? "").Trim().Replace("'", "''");

                    try
                    {
                        // --- UDT ZREGLAPRE ---
                        if (!oUDT.GetByKey(id))
                        {
                            SBO_Application.StatusBar.SetText(
                                $"No se encontró el registro con ID {id} en ZREGLAPRE",
                                BoMessageTime.bmt_Short,
                                BoStatusBarMessageType.smt_Warning
                            );
                            todoOk = false;
                            continue;
                        }

                        oUDT.UserFields.Fields.Item("U_TIPO").Value = tipo;
                        oUDT.UserFields.Fields.Item("U_POSICION").Value = nivel;
                        oUDT.UserFields.Fields.Item("U_NIVELDD").Value = grupo;
                        // Si tienes campo de grupo, descomenta:
                        // oUDT.UserFields.Fields.Item("U_GRUPO").Value = grupo;

                        int res = oUDT.Update();
                        if (res != 0)
                        {
                            string err = _company.GetLastErrorDescription();
                            SBO_Application.StatusBar.SetText(
                                $"Error al actualizar ZREGLAPRE (ID {id}): {err}",
                                BoMessageTime.bmt_Short,
                                BoStatusBarMessageType.smt_Error
                            );
                            todoOk = false;
                        }

                        // --- OFRC ---
                        if (!string.IsNullOrEmpty(templateId))
                        {
                            string valorOFRC = tipo; // o nivel/grupo si prefieres

                            string query = $@"
                                            UPDATE [OFRC]
                                               SET FrgnName  = '{valorOFRC}'
                                             WHERE CatId     = '{id}'
                                               AND TemplateId = '{templateId}'";

                            oRecordset.DoQuery(query);
                        }
                    }
                    catch (Exception exFila)
                    {
                        SBO_Application.StatusBar.SetText(
                            $"Error procesando fila ID {id}: {exFila.Message}",
                            BoMessageTime.bmt_Short,
                            BoStatusBarMessageType.smt_Error
                        );
                        todoOk = false;
                    }
                }

                if (todoOk)
                {
                    SBO_Application.StatusBar.SetText(
                        "✅ Modelo de informe financiero actualizado correctamente",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Success
                    );
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    $"Error general en GuardarCambios: {ex.Message}",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error
                );
            }
        }

        // ============================================================
        // ✔ UTILITARIO
        // ============================================================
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
    }
}
