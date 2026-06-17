using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml;
namespace Anwo.Prorroga
{
    class ProrrogaSAP
    {
        // ====== Estado mínimo (evitar globals innecesarios) ======
        public string imagendepantalla = null;
        public SAPbouiCOM.EditTextColumn EdiColGrid = null;
        public string s_Mensaje;

        public int Fila = 0;

        private SAPbouiCOM.Application SBO_Application;
        private SAPbouiCOM.Form oFormPR = null;

        public SAPbobsCOM.Company oCompany;

        // Datos que se usan entre eventos
        public string sSec = null;
        public string sNCheque = null;
        public string sNomCheque = null;
        public string sRutCheque = null;

        // Variables de trabajo
        private SAPbobsCOM.Recordset rss = null;

        // =========================================
        // Conexión / ciclo de vida
        // =========================================
        private void SetApplication()
        {
            var sboGuiApi = new SAPbouiCOM.SboGuiApi();
            string sConnectionString = Environment.GetCommandLineArgs().GetValue(1).ToString();
            sboGuiApi.Connect(sConnectionString);
            SBO_Application = sboGuiApi.GetApplication(-1);
        }

        private bool Conectar()
        {
            try
            {
                SetApplication();
                oCompany = (SAPbobsCOM.Company)SBO_Application.Company.GetDICompany();
                return true;
            }
            catch
            {
                // OJO: si SBO_Application no quedó listo, esto podría fallar.
                try { SBO_Application?.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", ""); } catch { }
                return false;
            }
        }

        private void Disconnect()
        {
            try
            {
                if (oCompany != null && oCompany.Connected)
                    oCompany.Disconnect();
            }
            catch { }
        }

        private void SetFilters()
        {
            var oFilters = new SAPbouiCOM.EventFilters();

            var oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
            oFilter.AddEx("607");
            oFilter.AddEx("Prórroga");

            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
            oFilter.AddEx("607");
            oFilter.AddEx("Prórroga");

            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
            oFilter.AddEx("607");
            oFilter.AddEx("Prórroga");

            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE);
            oFilter.AddEx("607");

            SBO_Application.SetFilter(oFilters);
        }

        // =========================================
        // Helpers UI API
        // =========================================
        private SAPbouiCOM.Form TryGetFormByUid(string formUid)
        {
            try { return SBO_Application.Forms.Item(formUid); }
            catch { return null; }
        }

        private static bool ItemExists(SAPbouiCOM.Form form, string itemId)
        {
            try { var _ = form.Items.Item(itemId); return true; }
            catch { return false; }
        }

        private static string EscapeSqlString(string s) => (s ?? "").Replace("'", "''");

        // =========================================
        // Helpers DI API / Recordset
        // =========================================
        private SAPbobsCOM.Recordset NewRecordset()
        {
            return (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
        }

        private void ReleaseCom(object comObj)
        {
            if (comObj == null) return;
            try { Marshal.FinalReleaseComObject(comObj); } catch { }
        }

        private void CloseRecordset()
        {
            if (rss != null)
            {
                ReleaseCom(rss);
                rss = null;
            }
        }

        private void DoQuery(string sql)
        {
            rss = NewRecordset();
            try
            {
                rss.DoQuery(sql);
            }
            finally
            {
                CloseRecordset();
            }
        }

        // =========================================
        // Form XML
        // =========================================
        private void AddFormXML(string formulario)
        {
            if (string.IsNullOrWhiteSpace(formulario))
                throw new ArgumentException("formulario vacío", nameof(formulario));

            // Si es Prorroga y ya existe abierto, cerrarlo correctamente
            if (string.Equals(formulario, "Prorroga.xml", StringComparison.OrdinalIgnoreCase))
            {
                if (oFormPR != null)
                {
                    try { oFormPR.Close(); } catch { }
                    oFormPR = null;
                }
            }

            string basePath = Application.StartupPath;
            string xmlPath = Path.Combine(basePath, formulario);

            if (!File.Exists(xmlPath))
            {
                SBO_Application.MessageBox($"No existe XML:\n{xmlPath}", 1, "Ok", "", "");
                return;
            }

            SAPbouiCOM.FormCreationParams cp = null;

            try
            {
                var xdoc = new XmlDocument();
                xdoc.Load(xmlPath);

                cp = (SAPbouiCOM.FormCreationParams)SBO_Application.CreateObject(
                    SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams
                );

                // OuterXml (más estándar que InnerXml para estos casos)
                cp.XmlData = xdoc.OuterXml;

                var form = SBO_Application.Forms.AddEx(cp);

                if (string.Equals(formulario, "Prorroga.xml", StringComparison.OrdinalIgnoreCase))
                {
                    oFormPR = form; // guardar referencia al form "Prórroga"
                    InitProrrogaForm(form);
                }
            }
            catch (Exception ex)
            {
                SBO_Application.MessageBox($"Error cargando {formulario}:\n{ex.Message}", 1, "Ok", "", "");
            }
            finally
            {
                ReleaseCom(cp);
            }
        }

        private void ConfigureProrrogaGrid(SAPbouiCOM.Grid grid)
        {
            // Captions “bonitos”
            grid.Columns.Item("Fecha").TitleObject.Caption = "Fecha";
            grid.Columns.Item("N_Cheque").TitleObject.Caption = "N° Cheque";
            grid.Columns.Item("Fecha_Ult_Mod").TitleObject.Caption = "Fecha Ult-Mod";
            grid.Columns.Item("Nro_Prorrogas").TitleObject.Caption = "Nro prórrogas";
            grid.Columns.Item("Banco").TitleObject.Caption = "Banco";
            grid.Columns.Item("Endoso").TitleObject.Caption = "Endoso";
            grid.Columns.Item("Importe").TitleObject.Caption = "Importe";
            grid.Columns.Item("Cliente").TitleObject.Caption = "Cliente";

            // Sort
            ((SAPbouiCOM.EditTextColumn)grid.Columns.Item("Fecha")).TitleObject.Sortable = true;
            ((SAPbouiCOM.EditTextColumn)grid.Columns.Item("N_Cheque")).TitleObject.Sortable = true;
            ((SAPbouiCOM.EditTextColumn)grid.Columns.Item("Fecha_Ult_Mod")).TitleObject.Sortable = true;
            ((SAPbouiCOM.EditTextColumn)grid.Columns.Item("Nro_Prorrogas")).TitleObject.Sortable = true;

            // Visual
            grid.Columns.Item("Importe").RightJustified = true;
            grid.Columns.Item("Cliente").Width = 240;
            grid.Columns.Item("Banco").Width = 140;

            grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        }

        private string BuildProrrogaGridSql(string nCheque, string nomCliente, string sec)
        {
            if (!int.TryParse(nCheque, out _))
                throw new ArgumentException($"N° cheque no numérico: '{nCheque}'");
            if (!int.TryParse(sec, out _))
                throw new ArgumentException($"Sec no numérico: '{sec}'");

            // normaliza string del lado C# también
            string nom = (nomCliente ?? "").Replace("\r", " ").Replace("\n", " ").Trim();
            string nomSafe = nom.Replace("'", "''");

            return $"EXEC SPA10_PRORROGASDATOSDOCUMENTOS {nCheque},'{nomSafe}',{sec}";
        }

        private void InitProrrogaForm(SAPbouiCOM.Form form)
        {
            form.Visible = true;

            form.Freeze(true);
            try
            {
                var item = form.Items.Item("GPRO");
                item.Enabled = false;

                var grid = (SAPbouiCOM.Grid)item.Specific;

                string sql = BuildProrrogaGridSql(sNCheque, sNomCheque, sSec);
                grid.DataTable.ExecuteQuery(sql);
                ConfigureProrrogaGrid(grid);

                grid.Columns.Item(0).ForeColor = 1020;
                ((SAPbouiCOM.EditTextColumn)grid.Columns.Item(0)).TitleObject.Sortable = true;

                grid.Columns.Item(1).ForeColor = 1020;
                ((SAPbouiCOM.EditTextColumn)grid.Columns.Item(1)).TitleObject.Sortable = true;

                grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            }
            catch (Exception ex)
            {
                SBO_Application.MessageBox(
                    $"{ex.Message}\n\nError en la carga de la pantalla de inicio. Revise las fechas con el administrador.",
                    1, "Ok", "", ""
                );
            }
            finally
            {
                form.Freeze(false);
            }
        }

        // =========================================
        // Eventos
        // =========================================
        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            // Evitar reventar en BeforeAction: toma el form por UID si existe
            var form = TryGetFormByUid(FormUID);

            // -------------------------
            // FORM 607 (Cheques)
            // -------------------------
            if (pVal.FormTypeEx == "607")
            {
                // Al cargar form 607: modificar matrix y agregar botón idempotente
                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD && pVal.BeforeAction)
                {
                    if (form == null) return;

                    try
                    {
                        var mItem = form.Items.Item("52");
                        var matrix = (SAPbouiCOM.Matrix)mItem.Specific;

                        // Ajuste de columna (ojo: aquí tu código mezcla índice y "5"; lo dejo conservador)
                        // En SAP, Columns.Item puede ser por Id o por índice 1-based dependiendo del objeto.
                        // Mantengo tu intención: cambiar caption/propiedades a la "columna 5" por índice.
                        matrix.Columns.Item(5).TitleObject.Caption = "N de Prorroga..";
                        matrix.Columns.Item(5).RightJustified = true;
                        matrix.Columns.Item(5).ForeColor = 241060014;

                        // Botón "Historial Prorroga" (no duplicar)
                        if (!ItemExists(form, "btnCol"))
                        {
                            var refItem = form.Items.Item("2");

                            var btnItem = form.Items.Add("btnCol", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
                            btnItem.Left = refItem.Left + 80;
                            btnItem.Top = refItem.Top;
                            btnItem.Width = refItem.Width + 50;
                            btnItem.Height = refItem.Height;

                            ((SAPbouiCOM.Button)btnItem.Specific).Caption = "Historial Prorroga";
                        }
                    }
                    catch (Exception ex)
                    {
                        // No cortamos el flujo, pero avisamos
                        SBO_Application.MessageBox($"Error preparando Form 607:\n{ex.Message}", 1, "Ok", "", "");
                    }

                    return;
                }

                // Capturar fila del matrix (clic en matrix 52)
                if (pVal.ItemUID == "52" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK && pVal.BeforeAction)
                {
                    Fila = pVal.Row;
                    return;
                }

                // Click en botón "Historial Prorroga"


                if (pVal.ItemUID == "btnCol" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK && pVal.BeforeAction)
                {
                    if (form == null) return;

                    // Cerrar prórroga previa correctamente
                    if (oFormPR != null)
                    {
                        try { oFormPR.Close(); } catch { }
                        oFormPR = null;
                    }

                    // Leer N Cheque (Item 28)
                    string nCheque;
                    try
                    {
                        var it = form.Items.Item("28");
                        nCheque = ((SAPbouiCOM.EditText)it.Specific).String?.Trim();
                    }
                    catch
                    {
                        SBO_Application.MessageBox("No se pudo leer el N° de cheque (Item 28).", 1, "Ok", "", "");
                        return;
                    }

                    if (string.IsNullOrWhiteSpace(nCheque))
                        return;

                    // Leer Sec desde matrix (columna "1" / fila seleccionada)
                    string sec;
                    try
                    {
                        var mItem = form.Items.Item("52");
                        var matrix = (SAPbouiCOM.Matrix)mItem.Specific;

                        var col = matrix.Columns.Item("1");
                        var cell = col.Cells.Item(Fila);
                        sec = ((SAPbouiCOM.EditText)cell.Specific).Value?.Trim();
                    }
                    catch
                    {
                        SBO_Application.MessageBox("No se pudo leer la secuencia desde la grilla.", 1, "Ok", "", "");
                        return;
                    }

                    // Guardar al estado del flujo
                    sNCheque = nCheque;
                    sSec = sec;

                    try
                    {
                        // Validaciones mínimas para evitar SQL inválido
                        if (!int.TryParse(sNCheque, out int nChequeInt))
                            throw new Exception($"Número de cheque no es numérico: {sNCheque}");

                        if (!int.TryParse(sSec, out int secInt))
                            throw new Exception($"Secuencia no es numérica: {sSec}");

                        // 1) Buscar socio negocio (cliente) para obtener nombre/rut
                        string rut = null;
                        string nombre = null;

                        string sqlSocio = $"EXEC SPA10_PRORROGASDATOSSOCIONEGOCIO {nChequeInt},{secInt}";

                        rss = NewRecordset();
                        try
                        {
                            rss.DoQuery(sqlSocio);
                            if (!rss.EoF)
                            {
                                rss.MoveFirst();
                                rut = Convert.ToString(rss.Fields.Item("CODIGO").Value);
                                nombre = Convert.ToString(rss.Fields.Item("NOMBRE").Value);
                            }
                        }
                        finally
                        {
                            CloseRecordset();
                        }

                        sRutCheque = rut;
                        sNomCheque = nombre;

                        // ✅ 2) Validación: si NO hay prórrogas, no abrir formulario
                        if (string.IsNullOrWhiteSpace(sNomCheque))
                        {
                            SBO_Application.MessageBox("No se pudo determinar el cliente asociado al cheque seleccionado.", 1, "Ok", "", "");
                            return;
                        }

                        if (!ExisteProrroga(nChequeInt, sNomCheque, secInt))
                        {
                            SBO_Application.MessageBox(
                                $"No hay datos de prórroga para el cliente seleccionado:\n{sNomCheque}",
                                1, "Ok", "", ""
                            );
                            return;
                        }

                        // 3) Si existe, recién abrir el formulario
                        AddFormXML("Prorroga.xml");
                    }
                    catch (Exception ex)
                    {
                        SBO_Application.MessageBox($"Error abriendo historial de prórroga:\n{ex.Message}", 1, "Ok", "", "");
                    }

                    return;
                }

                // Click en botón "1" (Actualizar / Agregar) — mantengo lógica original,
                // pero con fixes: &&, manejo recordset y SQL con escape, try/finally, etc.
                if (pVal.ItemUID == "1" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK && pVal.BeforeAction)
                {
                    if (form == null) return;

                    try
                    {
                        // Verificar caption del botón
                        var btn = (SAPbouiCOM.Button)form.Items.Item("1").Specific;
                        string caption = btn.Caption ?? "";

                        if (!string.Equals(caption, "Actualizar", StringComparison.OrdinalIgnoreCase))
                            return;

                        // Obtener correlativo
                        int iContador = GetUltimoCorrelativo();

                        // Fecha (Item 8)
                        string sFechaC = ((SAPbouiCOM.EditText)form.Items.Item("8").Specific).String;

                        // Número de cheque (Item 28)
                        string sNumero = ((SAPbouiCOM.EditText)form.Items.Item("28").Specific).String;

                        // Sec (matrix 52, col "1", fila Fila)
                        string sec = GetMatrixCellValue(form, "52", "1", Fila);
                        sSec = sec;

                        // Datos por cheque
                        var (sBanco, sEndoso, sCliente, sImporte, sTMoneda, sSecuencia) = GetDatosPorCheque(sNumero, sSec);

                        // Sucursal (Item 6)
                        string sSucursal = ((SAPbouiCOM.EditText)form.Items.Item("6").Specific).String;

                        // Cuenta (Item 32)
                        string sCuenta = ((SAPbouiCOM.EditText)form.Items.Item("32").Specific).String;

                        // Verificación

                        var (verifica, fecha, verifica1, secuencia) = VerificaCheque(sNumero, sSec, sFechaC);

                        if (verifica == "0")
                        {
                            string sImporteMoneda = $"{sImporte} {sTMoneda}";

                            // Fechas normalizadas
                            // ver.Fecha viene tipo string con dd/MM? o yyyy-MM? Tu código cortaba substring(0,10).
                            // Mantengo esa idea:
                            string sVerFecha1 = (fecha ?? "").Length >= 10 ? fecha.Substring(0, 10) : fecha;

                            string FechaP = string.Format("{0:yyyyMMdd}", Convert.ToDateTime(sVerFecha1));
                            string FechaPP = string.Format("{0:yyyyMMdd}", Convert.ToDateTime(sFechaC));

                            // Insert en UDT
                            // Si ver.Verifica1 == "0", haces 2 inserts (secuencia 0 y secuencia real)
                            if (verifica1 == "0")
                            {
                                AddRowProrrogaUDT(ref iContador, sNumero, sBanco, sSucursal, sCuenta, sEndoso, sCliente,
                                    "0", sImporte, sImporteMoneda, sSec, FechaP);

                                AddRowProrrogaUDT(ref iContador, sNumero, sBanco, sSucursal, sCuenta, sEndoso, sCliente,
                                    secuencia, sImporte, sImporteMoneda, sSec, FechaPP);
                            }
                            else
                            {
                                AddRowProrrogaUDT(ref iContador, sNumero, sBanco, sSucursal, sCuenta, sEndoso, sCliente,
                                    secuencia, sImporte, sImporteMoneda, sSec, FechaPP);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        SBO_Application.MessageBox($"Error en actualización:\n{ex.Message}", 1, "Ok", "", "");
                    }

                    return;
                }
            }

            // -------------------------
            // FORM "Prórroga"
            // -------------------------
            if (pVal.FormTypeEx == "Prórroga")
            {
                // Guardar referencia al cargar
                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
                {
                    if (form != null) oFormPR = form;
                    return;
                }

                // Botón salir
                if (pVal.ItemUID == "btn_salir" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK && pVal.BeforeAction)
                {
                    try { form?.Close(); } catch { }
                    oFormPR = null;
                    return;
                }

                // Al cerrar
                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE && pVal.BeforeAction)
                {
                    oFormPR = null;
                    return;
                }
            }
        }

        private string GetMatrixCellValue(SAPbouiCOM.Form form, string matrixItemId, string colId, int row)
        {
            var mItem = form.Items.Item(matrixItemId);
            var matrix = (SAPbouiCOM.Matrix)mItem.Specific;
            var col = matrix.Columns.Item(colId);
            var cell = col.Cells.Item(row);
            return ((SAPbouiCOM.EditText)cell.Specific).Value?.Trim();
        }

        // =========================================
        // Lógica negocio (SPs / UDT)
        // =========================================
        private int GetUltimoCorrelativo()
        {
            int iContador = 0;
            rss = NewRecordset();
            try
            {
                rss.DoQuery("EXEC SPA10_PRORROGASCORRELATIVOTABLAUSER");
                if (!rss.EoF)
                {
                    rss.MoveFirst();
                    iContador = Convert.ToInt32(rss.Fields.Item("ULTIMO").Value);
                }
            }
            finally
            {
                CloseRecordset();
            }
            return iContador;
        }

        private bool ExisteProrroga(int nCheque, string cliente, int sec)
        {
            string clienteSafe = (cliente ?? "").Trim().Replace("'", "''");
            string sql = $"EXEC SPA10_PRORROGASDATOSDOCUMENTOS {nCheque},'{clienteSafe}',{sec}";

            SAPbobsCOM.Recordset rs = null;
            try
            {
                rs = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                rs.DoQuery(sql);
                return !rs.EoF;
            }
            finally
            {
                if (rs != null) Marshal.FinalReleaseComObject(rs);
            }
        }

        private (string Banco, string Endoso, string Cliente, string Importe, string Moneda, string Secuencia) GetDatosPorCheque(string numeroCheque, string sec)
        {
            string banco = null, endoso = null, cliente = null, importe = null, moneda = null, secuencia = null;

            if (!int.TryParse(numeroCheque, out _))
                throw new ArgumentException($"Número de cheque no numérico: {numeroCheque}");
            if (!int.TryParse(sec, out _))
                throw new ArgumentException($"Sec no numérico: {sec}");

            string sql = $"EXEC SPA10_PRORROGASDATOSXCHEQUE {numeroCheque},{sec}";

            rss = NewRecordset();
            try
            {
                rss.DoQuery(sql);

                if (!rss.EoF)
                {
                    rss.MoveFirst();
                    banco = Convert.ToString(rss.Fields.Item("Banco").Value);
                    endoso = Convert.ToString(rss.Fields.Item("Endoso").Value);
                    cliente = Convert.ToString(rss.Fields.Item("Cliente").Value);
                    importe = Convert.ToString(rss.Fields.Item("Importe").Value);
                    moneda = Convert.ToString(rss.Fields.Item("Moneda").Value);
                    secuencia = Convert.ToString(rss.Fields.Item("Secuencia").Value);
                }
            }
            finally
            {
                CloseRecordset();
            }

            return (banco, endoso, cliente, importe, moneda, secuencia);
        }

        private (string Verifica, string Fecha, string Verifica1, string Secuencia) VerificaCheque(string numeroCheque, string sec, string fechaC)
        {
            string verifica = "0", fecha = null, verifica1 = null, secuencia = null;

            if (!int.TryParse(numeroCheque, out _))
                throw new ArgumentException($"Número de cheque no numérico: {numeroCheque}");
            if (!int.TryParse(sec, out _))
                throw new ArgumentException($"Sec no numérico: {sec}");

            string fechaSafe = EscapeSqlString(fechaC);
            string sql = $"EXEC SPA10_PRORROGASVERIFICACHEQUE {numeroCheque},{sec},'{fechaSafe}'";

            rss = NewRecordset();
            try
            {
                rss.DoQuery(sql);
                if (!rss.EoF)
                {
                    rss.MoveFirst();
                    verifica = Convert.ToString(rss.Fields.Item("VERIFICA").Value);
                    fecha = Convert.ToString(rss.Fields.Item("FECHA").Value);
                    verifica1 = Convert.ToString(rss.Fields.Item("VERIFICA1").Value);
                    secuencia = Convert.ToString(rss.Fields.Item("SECUENCIA").Value);
                }
            }
            finally
            {
                CloseRecordset();
            }

            return (verifica, fecha, verifica1, secuencia);
        }

        private void AddRowProrrogaUDT(
            ref int contador,
            string nCheque,
            string banco,
            string sucursal,
            string cuenta,
            string endoso,
            string cliente,
            string secuencia,
            string importe,
            string importeMoneda,
            string checkKey,
            string fechaYYYYMMDD
        )
        {
            // Formato fecha UDT: tu código usa ParseExact yyyyMMdd -> dd/MM/yyyy y Culture es-CL
            var provider = CultureInfo.CreateSpecificCulture("es-CL");
            string oldFormat = "yyyyMMdd";
            string fechaFormateada = DateTime.ParseExact(fechaYYYYMMDD, oldFormat, provider).ToString("dd/MM/yyyy");

            SAPbobsCOM.UserTable table = null;
            try
            {
                table = (SAPbobsCOM.UserTable)oCompany.UserTables.Item("BO_PRORROGA");
                table.Code = Convert.ToString(contador);
                table.Name = Convert.ToString(contador);

                table.UserFields.Fields.Item("U_N_Cheque").Value = nCheque;
                table.UserFields.Fields.Item("U_Banco").Value = banco;
                table.UserFields.Fields.Item("U_Sucursal").Value = sucursal;
                table.UserFields.Fields.Item("U_Cuenta").Value = cuenta;
                table.UserFields.Fields.Item("U_Endoso").Value = endoso;
                table.UserFields.Fields.Item("U_Cliente").Value = cliente;
                table.UserFields.Fields.Item("U_Secuencia").Value = secuencia;
                table.UserFields.Fields.Item("U_Importe").Value = importe;
                table.UserFields.Fields.Item("U_Importes").Value = importeMoneda;
                table.UserFields.Fields.Item("U_CheckKey").Value = checkKey;
                table.UserFields.Fields.Item("U_Fecha").Value = fechaFormateada;
                table.UserFields.Fields.Item("U_FechaCreacion").Value = DateTime.Today;

                int err = table.Add();
                if (err != 0)
                {
                    // Si quieres mensaje detallado:
                    oCompany.GetLastError(out int code, out string msg);
                    throw new Exception($"Error Add UDT BO_PRORROGA ({err}) / {code}: {msg}");
                }

                contador++;
            }
            finally
            {
                ReleaseCom(table);
            }
        }

        // =========================================
        // App Event
        // =========================================
        private void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
        {
            if (EventType == SAPbouiCOM.BoAppEventTypes.aet_ShutDown)
            {
                Disconnect();
                Environment.Exit(0);
            }
        }

        // =========================================
        // Constructor
        // =========================================
        public ProrrogaSAP()
            : base()
        {
            if (!Conectar())
            {
                try { SBO_Application?.MessageBox("Failed connecting to the company's Data Base", 1, "Ok", "", ""); } catch { }
                Environment.Exit(0);
            }

            SetFilters();

            SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
            SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);

            if (s_Mensaje == "Ingreso")
                SBO_Application.MessageBox("Verifiquemos si", 1, "Ok", "", "");
        }
    }
}