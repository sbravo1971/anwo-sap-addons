
using System;
using System.Windows.Forms;
using Aprobar;
using System.Globalization;
using System.IO;
using System.Xml;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Linq;
using SAPbouiCOM;
using SAPbobsCOM;
class AddingMenuItems
{
    
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm, oFormPR;
    public SAPbobsCOM.Company oCompany;
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;
    private SAPbobsCOM.Recordset rss2 = null;
    private SAPbobsCOM.Documents oDrafs;
    public SAPbouiCOM.Button oBtn = null;
    private SAPbouiCOM.Item oItem , oItemAux = null;
    private SAPbouiCOM.Matrix oMatrix;
    private SAPbouiCOM.Cell oCell;
    private SAPbouiCOM.Columns oColumns;
    private SAPbouiCOM.Column oColumn = null;
    private SAPbouiCOM.EditText oEditText = null;
    private int prioridad_documento = 0;
    private int prioridad_bp = 0;
   


    private void SetApplication()
    {
        SAPbouiCOM.SboGuiApi SboGuiApi;
        string sConnectionString;
        SboGuiApi = new SAPbouiCOM.SboGuiApi();
        sConnectionString = Environment.GetCommandLineArgs().GetValue(1).ToString();
        SboGuiApi.Connect(sConnectionString);
        SBO_Application = SboGuiApi.GetApplication(-1);
    }

    private bool Conectar()
    {
        try
        {
            SetApplication();
            oCompany = new SAPbobsCOM.Company();
            oCompany = (SAPbobsCOM.Company)SBO_Application.Company.GetDICompany();
            return true;
        }
        catch
        {
            SBO_Application.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", "");
            return false;
        }
    }

    private void SetFilters()
    {
        oFilters = new SAPbouiCOM.EventFilters();
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);

        oFilter.AddEx("50103");
        oFilter.AddEx("50105");
        oFilter.AddEx("APROBAR");


        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MENU_CLICK);
        oFilter.AddEx("50103");
        oFilter.AddEx("50105");
        oFilter.AddEx("APROBAR");


        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("50103");
        oFilter.AddEx("50105");
        oFilter.AddEx("APROBAR");

        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED);
        oFilter.AddEx("APROBAR");


        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("50103");
        oFilter.AddEx("50105");
        oFilter.AddEx("APROBAR");
        //------------------------------------------

        SBO_Application.SetFilter(oFilters);

    }

    private void Disconnect()
    {

        int ret;
        string errStr;

        if (oCompany.Connected)
        {
            oCompany.Disconnect();
        }

    }


    
    private void AddFormXML(ref string formulario)
    {
        
        SAPbouiCOM.Form oFormLocal = null;
        SAPbobsCOM.BusinessPartners BP = null;
        SAPbobsCOM.Documents oDraft = null;
        SAPbobsCOM.Recordset oRS = null;
        SAPbobsCOM.Recordset oRScp = null;
        string xmlPath = string.Empty;
       

        try
        {
            xmlPath = Path.Combine(System.Windows.Forms.Application.StartupPath, formulario);
            var oXML = new XmlDocument();
            oXML.Load(xmlPath);


            // Crear el formulario desde el XML
            var oCreationPackage = (SAPbouiCOM.FormCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams);
            oCreationPackage.XmlData = oXML.InnerXml;

            oFormLocal = SBO_Application.Forms.AddEx(oCreationPackage);
            oFormLocal.Freeze(true); // Congela para evitar parpadeo de UI

            // Validar configuración regional
            var ci = CultureInfo.CurrentCulture;
            if (!ci.Name.Equals("es-CL", StringComparison.OrdinalIgnoreCase))
            {
                SBO_Application.MessageBox(
                    $"La configuración regional del sistema es '{ci.Name}', pero debe ser 'es-CL'. Por favor, contacte al departamento de informática.",
                    3, "Ok");
                oFormLocal.Close();
                return;
            }

            // Solo para este formulario específico
            if (formulario == "MotivoForm.xml")
            {
                int docEntry = Convert.ToInt32(DatosPublicos.string_drafdocentry);
                oDraft = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDrafts);
                oDraft.GetByKey(docEntry);

                BP = (SAPbobsCOM.BusinessPartners)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oBusinessPartners);

                if (DatosPublicos.string_formulario == "50103" || DatosPublicos.string_formulario == "50105")
                    BP.GetByKey(DatosPublicos.string_cliente);

                oFormLocal.DataSources.UserDataSources.Item("UD_0").ValueEx = BP.CardCode;
                oFormLocal.DataSources.UserDataSources.Item("UD_1").ValueEx = BP.CardName;

                // Obtener nombre del vendedor
                oRS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRS.DoQuery($"SELECT SlpName FROM OSLP WHERE SlpCode = {BP.SalesPersonCode}");
                oFormLocal.DataSources.UserDataSources.Item("UD_2").ValueEx = oRS.Fields.Item("SlpName").Value.ToString();

                // Obtener condición de pago
                oRScp = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRScp.DoQuery($"EXEC SPA16_CONDICIONPAGO {BP.PayTermsGrpCode}");
                oFormLocal.DataSources.UserDataSources.Item("UD_3").ValueEx = oRScp.Fields.Item("PymntGroup").Value.ToString();
                prioridad_bp = oRScp.Fields.Item("Prioridad").Value;
                // Limite de crédito (controlando errores de formato)
                try
                {
                    CultureInfo cl = new CultureInfo("es-CL");
                    cl.NumberFormat.CurrencyPositivePattern = 2;
                    decimal creditLimit = Convert.ToDecimal(BP.CreditLimit);
                    oFormLocal.DataSources.UserDataSources.Item("UD_4").ValueEx = creditLimit.ToString("C0", cl);
                }
                catch (Exception ex)
                {
                    SBO_Application.MessageBox($"Error al cargar límite de crédito:\n{ex.Message}", 1, "Ok");
                }
            }

           

            List<ModeloAprobacion> listaModelos = ObtenerModelosAprobacion(oCompany, Convert.ToInt32(DatosPublicos.string_drafdocentry));
            foreach (var modelo in listaModelos)
            {
                // Concatenamos el nombre con un salto de línea
               
                oFormLocal.DataSources.UserDataSources.Item("UD_5").Value += $"{modelo.Nombre}{Environment.NewLine}";

            }

            // Asignamos el texto final al campo de texto con saltos de línea

            var datos = GetDatosDelDraft(Convert.ToInt32(DatosPublicos.string_drafdocentry));
            var txtprioridad = (SAPbouiCOM.EditText)oFormLocal.Items.Item("txt_09").Specific;
            if (prioridad_bp < prioridad_documento)
            {

                txtprioridad.ForeColor = 255;
            }
            else
            {
                txtprioridad.ForeColor = System.Drawing.Color.Black.ToArgb();
            }
            var negativos = datos.ListaMargenes.Where(m => m.MargenPorcentaje < Convert.ToDouble(GlobalData.ValorMaximoInicial)).ToList();

            foreach (var p in negativos)
            {
                if ((p.Cantidad != 0) && (p.MontoCosto !=0))
                {
                    oFormLocal.DataSources.UserDataSources.Item("UD_6").Value += $"{p.Producto} - {p.Descripcion.Substring(0, 20)} - Margen: {p.MargenPorcentaje}{Environment.NewLine}";

                }
             
            }

            if (datos != null)
            {
                CultureInfo cl = new CultureInfo("es-CL");
                cl.NumberFormat.CurrencyPositivePattern = 2;
                oFormLocal.DataSources.UserDataSources.Item("UD_10").ValueEx = datos.MontoTotal.ToString("C0", cl);
            //    oFormLocal.DataSources.UserDataSources.Item("UD_10").ValueEx = datos.MontoTotal.ToString("0", CultureInfo.InvariantCulture); ;
                oFormLocal.DataSources.UserDataSources.Item("UD_9").ValueEx = datos.CondicionPago;
                oFormLocal.DataSources.UserDataSources.Item("UD_8").ValueEx = datos.PorcentajeMargen.ToString("N2", CultureInfo.InvariantCulture) + " %";
                var txtMargen = (SAPbouiCOM.EditText)oFormLocal.Items.Item("txt_08").Specific;

                


                if (datos.PorcentajeMargen < GlobalData.ValorMaximoInicial)
                {
                    txtMargen.ForeColor = 255;
                        //System.Drawing.Color.FromArgb(255, 0, 0).ToArgb(); color azul
                }
                else
                {
                    txtMargen.ForeColor = System.Drawing.Color.Black.ToArgb();
                }

                try
                {
                    CultureInfo cl3 = new CultureInfo("es-CL");
                    cl3.NumberFormat.CurrencyPositivePattern = 2;
                    decimal descuento_estructural = Convert.ToDecimal(oDraft.DiscountPercent);
                    oFormLocal.DataSources.UserDataSources.Item("UD_11").ValueEx =  descuento_estructural.ToString("N2", cl3) + " %"; ; 
                }
                catch (Exception ex)
                {
                    SBO_Application.MessageBox($"Error al cargar descuento estructural:\n{ex.Message}", 1, "Ok");
                }
            
            }
            oFormLocal.Visible = true;
        }
        catch (Exception ex)
        {

            foreach (SAPbouiCOM.Form form in SBO_Application.Forms)
            {
                if (form.TypeEx == "APROBAR") // Usa tu FormTypeEx real aquí
                {
                    form.Close();
                    break;
                }
            }


      //      ReloadForm(SBO_Application, xmlPath, "APROBAR");
         
        //    SBO_Application.MessageBox($"Error al abrir el formulario:\n{ex.Message}", 1, "Ok");
        }
        finally
        {
            // Liberar objetos COM
            LiberarObjetoCOM(oRS);
            LiberarObjetoCOM(oRScp);
            LiberarObjetoCOM(BP);

            // Descongelar el formulario si fue creado
            if (oFormLocal != null)
            {
                try { oFormLocal.Freeze(false); } catch { }
                oForm = oFormLocal; // Asigna al global si todo fue bien
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }

    public static void ReloadForm(SAPbouiCOM.Application SBO_Application, string xmlPath, string formTypeEx)
    {
        try
        {
            // Cierra el formulario si ya está abierto
            foreach (SAPbouiCOM.Form form in SBO_Application.Forms)
            {
                if (form.TypeEx == formTypeEx)
                {
                    form.Close();
                    break;
                }
            }

            // Pequeña pausa para asegurar el cierre
            System.Threading.Thread.Sleep(500);

            // Cargar el formulario desde el XML
            SBO_Application.LoadBatchActions(System.IO.File.ReadAllText(xmlPath));
        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox($"Error al recargar el formulario:\n{ex.Message}", 1, "OK");
        }
    }

   


    public class ProductoMargen
    {
        public string Producto { get; set; }
        public string Descripcion { get; set; }
        public double Cantidad { get; set; }
        public double MontoCosto { get; set; }
        public double MontoVenta { get; set; }
        public double Margen { get; set; }
        public double TipoCambio { get; set; }

        public double Descuento { get; set; }

        public double MontoGanancia { get; set; }
        public double MargenPorcentaje { get; set; }
    }


    public class ModeloAprobacion
    {    
        public string Nombre { get; set; }
    }



    public List<ModeloAprobacion> ObtenerModelosAprobacion(SAPbobsCOM.Company oCompany,int draftEntry)
    {
        List<ModeloAprobacion> modelos = new List<ModeloAprobacion>();

        SAPbobsCOM.Recordset oRs = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

        string query = ($"EXEC SPA16_MODELOAPROBACIONES {draftEntry}");
        oRs.DoQuery(query);

        while (!oRs.EoF)
        {
            modelos.Add(new ModeloAprobacion
            {
                Nombre = oRs.Fields.Item("NombreModelo").Value.ToString()
            });

            oRs.MoveNext();
        }

        return modelos;
    }

    public class DatosDraft
    {
        public decimal MontoTotal { get; set; }
        public string CondicionPago { get; set; }
        public decimal Margen { get; set; }
        public decimal PorcentajeMargen { get; set; }

        public List<ProductoMargen> ListaMargenes { get; set; } = new List<ProductoMargen>();
    }

    public DatosDraft GetDatosDelDraft(int docEntry)
    {
        SAPbobsCOM.Documents oDraft = null;
        SAPbobsCOM.Recordset oRS = null;
        SAPbobsCOM.Recordset rsCosto = null;
        var datos = new DatosDraft();
        var margen = new ProductoMargen();

        try
        {
            oDraft = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDrafts);

            if (!oDraft.GetByKey(docEntry))
            {
                SBO_Application.MessageBox($"No se encontró el borrador con DocEntry {docEntry}", 1, "OK");
                return null;
            }

            // Monto total del documento
            datos.MontoTotal = (decimal)oDraft.DocTotal-(decimal)oDraft.VatSum;
            // Obtener nombre de la condición de pago desde OCTG
            int grupoPago = oDraft.PaymentGroupCode;
            oRS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            oRS.DoQuery($"EXEC SPA16_CONDICIONPAGO {grupoPago}");
            datos.CondicionPago = !oRS.EoF ? oRS.Fields.Item("PymntGroup").Value.ToString() : "No definida";
            // Calcular margen estimado
            prioridad_documento = oRS.Fields.Item("Prioridad").Value;

           

            decimal totalVenta = 0;
            decimal totalCosto = 0;
            decimal totalCostoGeneral = 0;
            for (int i = 0; i < oDraft.Lines.Count; i++)
            {
                oDraft.Lines.SetCurrentLine(i);

                double montoLinea = (double)oDraft.Lines.LineTotal;
                double descuento = (double)oDraft.DiscountPercent;
                double montoConDescuento = montoLinea - (montoLinea * descuento / 100);
                double montoCosto = (double)oDraft.Lines.GrossProfitTotalBasePrice;
                double montoGanancia = Math.Ceiling(montoConDescuento);
                double monto_margen =  montoGanancia - montoCosto;
                double margen_porcentaje = (montoGanancia != 0)
                                            ? Math.Round((monto_margen / montoGanancia) * 100, 2)
                                            : 0;


                var margenLinea = new ProductoMargen
                {
                    Producto = oDraft.Lines.ItemCode,
                    Descripcion = oDraft.Lines.ItemDescription,
                    Cantidad = oDraft.Lines.Quantity,
                    MontoVenta = montoLinea,
                    Descuento = descuento,
                    TipoCambio = (double)((oDraft.Lines.Rate == 0) ? 1 : oDraft.Lines.Rate),
                    MontoGanancia = montoGanancia,
                    MontoCosto = montoCosto,
                    Margen = monto_margen,
                    MargenPorcentaje = margen_porcentaje
                    
                };

                datos.ListaMargenes.Add(margenLinea);
                
                double vald = oDraft.Lines.GrossTotal;

                totalCostoGeneral += (decimal)oDraft.Lines.GrossProfitTotalBasePrice;

                string itemCode = oDraft.Lines.ItemCode;
            }
            datos.Margen = totalCostoGeneral;
            datos.PorcentajeMargen = (100-((datos.Margen / datos.MontoTotal) * 100));
        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox("Error al obtener datos del draft:\n" + ex.Message);
        }
        finally
        {
            // Liberar COM objects
            if (rsCosto != null) Marshal.ReleaseComObject(rsCosto);
            if (oRS != null) Marshal.ReleaseComObject(oRS);
            if (oDraft != null) Marshal.ReleaseComObject(oDraft);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        return datos;
    }


    public static void LiberarObjetoCOM(object obj)
    {
        if (obj != null && System.Runtime.InteropServices.Marshal.IsComObject(obj))
        {
            System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
            obj = null;
        }
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }
    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {

        BubbleEvent = true;

        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);





        if ((pVal.FormTypeEx == "APROBAR") && (pVal.ItemUID == "boton_01") && (pVal.EventType == BoEventTypes.et_CLICK ) && (pVal.BeforeAction == false))
        {
            oFormPR = oForm;
            oForm.Close(); // Esto cierra la ventana
        }


        if ((pVal.FormTypeEx == "APROBAR") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("es-CL");
            oFormPR = null;
        }

        if ((pVal.FormTypeEx == "APROBAR") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD))
        {
            oFormPR = oForm;
        }

        if ((pVal.FormTypeEx == "50103") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oItemAux = oForm.Items.Item("2");
            oItem = oForm.Items.Add("btnCol", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            oItem.Left = oItemAux.Left + 100;
            oItem.Top = oItemAux.Top;
            oItem.Width = oItemAux.Width + 50;
            oItem.Height = oItemAux.Height;
            oBtn = ((SAPbouiCOM.Button)(oItem.Specific));
            oBtn.Caption = "Motivo de aprobación";

            if (GlobalData.ValorMaximoInicial == 0)
            {
                string maximoStr = GetMaximoDesdeDetalle(oCompany, 29).ToString(); ;

                if (!string.IsNullOrEmpty(maximoStr) && decimal.TryParse(maximoStr, out decimal result))
                {
                    GlobalData.ValorMaximoInicial = result;
                }
            }
        }



        if ((pVal.FormTypeEx == "50105") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true)
          & (pVal.Row != 0) & (pVal.ItemUID == "3"))
        {

            oItem = oForm.Items.Item("3");
            oMatrix = ((SAPbouiCOM.Matrix)(oItem.Specific));
            oColumns = oMatrix.Columns;
            oColumn = oColumns.Item("540000075");
            oCell = oColumn.Cells.Item(pVal.Row);
            oEditText = ((SAPbouiCOM.EditText)(oCell.Specific));
            DatosPublicos.string_docentry = oEditText.Value;


            oColumn = oColumns.Item("35");
            oCell = oColumn.Cells.Item(pVal.Row);
            oEditText = ((SAPbouiCOM.EditText)(oCell.Specific));
            DatosPublicos.string_cliente = oEditText.Value;


            oColumn = oColumns.Item("234000027");
            oCell = oColumn.Cells.Item(pVal.Row);
            oEditText = ((SAPbouiCOM.EditText)(oCell.Specific));
            DatosPublicos.string_drafdocentry = oEditText.Value;


        }




        if ((pVal.FormTypeEx == "50105") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            oItemAux = oForm.Items.Item("2");
            oItem = oForm.Items.Add("btnCol", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            oItem.Left = oItemAux.Left + 100;
            oItem.Top = oItemAux.Top;
            oItem.Width = oItemAux.Width + 50;
            oItem.Height = oItemAux.Height;
            oBtn = ((SAPbouiCOM.Button)(oItem.Specific));
            oBtn.Caption = "Motivo de aprobación";

            if (GlobalData.ValorMaximoInicial == 0)
            {
                string maximoStr = GetMaximoDesdeDetalle(oCompany, 29).ToString(); ;

                if (!string.IsNullOrEmpty(maximoStr) && decimal.TryParse(maximoStr, out decimal result))
                {
                    GlobalData.ValorMaximoInicial = result;
                }
            }
        }






        #region botoncol 50105

        if ((pVal.FormTypeEx == "50105") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true) & (pVal.ItemUID == "btnfecha"))
        {
            try
            {
                if (2 == SBO_Application.MessageBox("Desea cambiar la fecha de entrega al documento", DefaultBtn: 1, Btn1Caption: "ok", Btn2Caption: "cancel"))
                {
                }
                else
                { }
            }
            catch
            {

            }
        }
        if ((pVal.FormTypeEx == "50105") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true) & (pVal.ItemUID == "btnCol"))
        {
            try
            {
                if (!String.IsNullOrEmpty(DatosPublicos.string_docentry))
                {
                    DatosPublicos.string_formulario = "50105";
                    string temp_Aproba50105 = "MotivoForm.xml";
                    oDrafs = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDrafts);
                    if (oDrafs.GetByKey(Convert.ToInt32(DatosPublicos.string_drafdocentry)))
                    {
                        DatosPublicos.string_cliente = Convert.ToString(value: oDrafs.CardCode);
                        DatosPublicos.string_cpago = Convert.ToString(value: oDrafs.PaymentGroupCode);
                        DatosPublicos.string_montop = Convert.ToString(value: oDrafs.DocTotal);
                    }
                    AddFormXML(ref temp_Aproba50105);
                    oFormPR = oForm;
                    oFormPR.Visible = true;
                }
            }
            catch
            {
                oForm = null;
                oFormPR = null;
            }
        }
        #endregion


        if ((pVal.FormTypeEx == "50103") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true) & (pVal.ItemUID == "btnfecha"))
        {
            try
            {
                if (2 == SBO_Application.MessageBox("Desea cambiar la fecha de entrega al documento", DefaultBtn: 1, Btn1Caption: "ok", Btn2Caption: "cancel"))
                {
                }
                else
                {
                    oItem = oForm.Items.Item("42");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    DatosPublicos.string_drafdocentry = oEditText.Value;
                    oItem = oForm.Items.Item("234000009");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    DatosPublicos.OBTETO = oEditText.Value;

                    oDrafs = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDrafts);
                    if (oDrafs.GetByKey(Convert.ToInt32(DatosPublicos.string_drafdocentry)))
                    {
                        DatosPublicos.fecha_entrega = string.Format("{0:yyyyMMdd}", oDrafs.DocDueDate);
                        AsignarRecordset2();
                        DatosPublicos.string_SQL2 = "CALL SBO_APRO_CALCULOFECHADEDESPACHOPEDIDOSNORMALES ('" + DatosPublicos.fecha_entrega + "')";
                                                    //+ DatosPublicos.OBTETO + "',"
                                                 //   + DatosPublicos.string_drafdocentry + "";
                        rss2.DoQuery(DatosPublicos.string_SQL2);
                        while (!rss2.EoF)
                        {
                            DatosPublicos.datecarga = Convert.ToDateTime(rss2.Fields.Item("FECHADESPACHO").Value);
                            rss2.MoveNext();
                        }
                       
                        CerrarRecordSet2();

                    }
                    oDrafs.DocDueDate = DatosPublicos.datecarga;
                    oDrafs.Update();
                }
            }
            catch
            {

            }
        }

        #region botoncol 134
        if ((pVal.FormTypeEx == "50103") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.BeforeAction == true) & (pVal.ItemUID == "btnCol"))
        {

            try
            {
                DatosPublicos.string_formulario = "50103";
                oItem = oForm.Items.Item("42");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                DatosPublicos.string_drafdocentry = oEditText.Value;


                oItem = oForm.Items.Item("8");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                DatosPublicos.string_docentry = oEditText.Value;

                oDrafs = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDrafts);

                if (oDrafs.GetByKey(Convert.ToInt32(DatosPublicos.string_drafdocentry)))
                {
                    DatosPublicos.string_cliente = Convert.ToString(value: oDrafs.CardCode);
                    DatosPublicos.string_cpago = Convert.ToString(value: oDrafs.PaymentGroupCode);
                    DatosPublicos.string_montop = Convert.ToString(value: oDrafs.DocTotal);
                }
                string temp_Aproba50103 = "MotivoForm.xml";
                AddFormXML(ref temp_Aproba50103);
                oFormPR = oForm;
                oFormPR.Visible = true;
            }
            catch
            {
                oForm = null;
             //   oFormPR = null;
            }
        }
        #endregion
    }



    public static string GetMaximoDesdeDetalle(SAPbobsCOM.Company company, int docEntry)
    {
        SAPbobsCOM.Recordset oRS = null;
        decimal valorMaximo = 0;

        try
        {
            if (company == null)
            {
                throw new Exception("El objeto 'company' es null al intentar obtener el descuento.");
            }

            oRS = (SAPbobsCOM.Recordset)company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            string query = $"EXEC SPA16_DESCUENTOESTRUCTURALMAXIMO {docEntry}";
            oRS.DoQuery(query);

            if (!oRS.EoF)
            {
                string raw = oRS.Fields.Item("Descuento").Value.ToString();
                decimal.TryParse(raw, out valorMaximo); // conversión segura
            }
        }
        catch (Exception ex)
        {
            try
            {
                MessageBox.Show("Error al obtener U_Maximo: " + ex.Message);
            }
            catch
            {
                MessageBox.Show("Error crítico al notificar el fallo.");
            }
        }
        finally
        {
            if (oRS != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oRS);
                oRS = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        return valorMaximo.ToString();
    }



    public AddingMenuItems()
        : base()
    {


        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed connecting to the company's Data Base", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }
        SetFilters();
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
    }

    private void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
    {

        switch (EventType)
        {
            case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                Disconnect();
                System.Environment.Exit(0);
                break;
        }
    }




    private void AsignarRecordset2()
    {
        rss2 = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
        DatosPublicos.string_SQL2 = null;
    }

    private void CerrarRecordSet2()
    {
        if (rss2 != null) //Liberamos el Recordset haya habido o no excepción
            System.Runtime.InteropServices.Marshal.ReleaseComObject(rss2);

    }


}