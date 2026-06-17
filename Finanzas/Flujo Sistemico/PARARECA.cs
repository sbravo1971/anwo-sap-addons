using PARARECA;
using PARARECA.Core;
using PARARECA.Services;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using static AddingMenuItems;




class FormDesign
{
    public const string Item3_1 = "1";
    public const string Item3_2 = "2";
    public const string Item3_3 = "3";
    public const string Item3_4 = "4";
    public const string Item3_5 = "5";
    public const string Item3_6 = "6";
    public const string Item3_7 = "7";
    public const string Item3_8 = "8";
    public const string Item3_9 = "9";
    public const string Item3_10 = "10";
    public const string Item3_11 = "11";
    public const string Item3_12 = "12";
    public const string Item3_13 = "13";
    public const string Combo3_1 = "1";
    public const string Combo3_2 = "2";
    public const string Item3_14 = "14";
    public const string Combo3_3 = "3";
    public const string Combo3_4 = "4";
    public const string Combo3_5 = "5";
    public const string Item3_15 = "15";
    public const string Combo3_6 = "6";
    public const string PRE_NOM_PRD = "";
}



class AddingMenuItems
{
    private static readonly List<(string C_CUENTA, decimal CMES_ENE, decimal CMES_FEB, decimal CMES_MAR, decimal CMES_ABR, decimal CMES_MAY, decimal CMES_JUN, decimal CMES_JUL, decimal CMES_AGO, decimal CMES_SEP, decimal CMES_OCT, decimal CMES_NOV, decimal CMES_DIC, decimal C_ACUM)> value = [];
    static List<(string C_CUENTA, decimal CMES_ENE, decimal CMES_FEB, decimal CMES_MAR,
               decimal CMES_ABR, decimal CMES_MAY, decimal CMES_JUN, decimal CMES_JUL,
               decimal CMES_AGO, decimal CMES_SEP, decimal CMES_OCT, decimal CMES_NOV,
               decimal CMES_DIC, decimal C_ACUM)> datos = value;

    [global::System.CodeDom.Compiler.GeneratedCodeAttribute("System.Resources.Tools.StronglyTypedResourceBuilder", "2.0.0.0")]
    [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
    [global::System.Runtime.CompilerServices.CompilerGeneratedAttribute()]
    internal class Resources
    {
        private static global::System.Resources.ResourceManager resourceMan;
        private static global::System.Globalization.CultureInfo resourceCulture;


        /// <summary>
        ///   Devuelve la instancia ResourceManager almacenada en caché utilizada por esta clase.
        /// </summary>
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Advanced)]
        internal static global::System.Resources.ResourceManager ResourceManager
        {
            get
            {
                if ((resourceMan == null))
                {
                    global::System.Resources.ResourceManager temp = new global::System.Resources.ResourceManager("Globos_de_Dialogo.Properties.Resources", typeof(Resources).Assembly);
                    resourceMan = temp;
                }
                return resourceMan;
            }
        }

        ///<resumen>
        ///   Reemplaza la propiedad CurrentUICulture del subproceso actual para todo
        ///   búsquedas de recursos usando esta clase de recursos con establecimiento inflexible de tipos.
        /// </summary>
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Advanced)]
        internal static global::System.Globalization.CultureInfo Culture
        {
            get
            {
                return resourceCulture;
            }
            set
            {
                resourceCulture = value;
            }
        }
    }

    private const int V = 50;
    private readonly EventRouter _eventRouter;

    #region variables publicas
    //Publicas
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.IUserFields ouserf;
    public SAPbobsCOM.UserTablesMD OTabla;
    public SAPbobsCOM.CompanyService oCompService;
    public SAPbobsCOM.GeneralService oDocGeneralService;
    public SAPbobsCOM.GeneralData oDocGeneralData;
    public SAPbobsCOM.GeneralDataCollection oDocLinesCollection;
    public SAPbobsCOM.GeneralData oDocLineGeneralData;
    public SAPbobsCOM.GeneralDataParams oGenralParameter;
    public SAPbouiCOM.Form progressForm = null;
    public SAPbouiCOM.Folder oFolder = null;


    #endregion
    [DllImport("user32.dll")]
    //  [DllImport("user64.dll")]
    #region variables privadas
    private static extern IntPtr GetForegroundWindow();
    //Privadas

    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm;
    private SAPbouiCOM.Form oForm1;
    private SAPbouiCOM.Form oFormC;
    private SAPbouiCOM.Form oForm2;
    private SAPbouiCOM.Form oForm3;
    private SAPbouiCOM.Form oForm4;
    private SAPbouiCOM.Form oFormO;
    private SAPbouiCOM.Form oForm5;
    private SAPbouiCOM.Form oForm6;
    private SAPbouiCOM.Form oForm7;
    private readonly SAPbouiCOM.Form oForm9;
    private readonly SAPbouiCOM.Form oForm10;
    private SAPbouiCOM.Form oForm11;
    private SAPbouiCOM.Form oForm12;
    private SAPbouiCOM.Form oForm13;
    private SAPbouiCOM.Form oForm14;

    private SAPbouiCOM.Item oItem = null;
    private SAPbouiCOM.ProgressBar oProgBar;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.CheckBox oCheckBox = null;
    private readonly SAPbobsCOM.Message oMessage = null;
    private SAPbobsCOM.Recordset rss;
    private readonly SAPbobsCOM.Recordset rssD = null;
    private SAPbouiCOM.Grid oGrid;
    // private SAPbouicom. =  null;
    private SAPbouiCOM.Button oButton;
    public SAPbouiCOM.EditTextColumn EdiColGrid = null;
    private SAPbouiCOM.ComboBox oComboBox = null;

    public SAPbouiCOM.GridColumn oGridColumn, oGridColumn2;
    public SAPbouiCOM.ComboBoxColumn oComboBoxColumn, oComboBoxColumn2 = null;
    private readonly SAPbouiCOM.StaticText oStatic = null;
    private readonly SAPbouiCOM.EditText oEdit = null;
    private readonly SAPbouiCOM.DataTable oDataTable = null;
    public int CTERROR = 0;
    public int SELMAT = 0;
    public string[,] vector = new string[999999, 14];
    public string[,] verror = new string[999999, 2];

    public bool CEJECUTA = false;
    public bool Grabar = false;
    public bool Modificar = false;
    public bool ERROR = true;
    public string usuario, SQL, SQLD, EXT = null;
    public string FileName, Directorio = "";
    public string strValue = "";
    public string Indicador = null;
    public string TipoIva = null;
    public string Cuenta = null;
    public string Monto = null;
    public string Fecha = null;
    public string Folio = null;
    public string Sucursal = null;
    public string Producto = null;
    public string Existe = null;
    public double Cantidad = 0;
    public double Precio = 0;
    public int Contador, Error = 0;
    public string budgetId = null;
    public int CT = 1;
    public System.Timers.Timer aTimer = new();
    public System.Timers.Timer aTimer_RD = new();
    #endregion
    public int[,] arrayanwo = new int[12, 12];

    // Lista de IDs de los ítems a modificar
  //  public string[] itemIDs = { "ITMF901", "ITMF902", "ITMF903", "ITMF904", "ITMF905", "ITMF906" };
  //  public string[] itemIDsv = { "MTF901", "MTF902", "MTF903", "MTF904", "MTF905", "MTF906" };
    public double deudavencida = 0;
    // Parámetros comunes
    public int widthMTF9 = 100;
    public int width = 50;
    public int height = 20;
    public int fontSize = 12;
    public bool rightJustified = true;

    public int originalWidthFD01 = 400;
    public int expandedWidthFD01 = 1400;

    private readonly List<ErrorCarga> listaErrores = [];
    private readonly string rutaArchivoErrores = @"C:\tmp\presupuesto\errores_presupuesto.txt"; // Ruta del archivo de errores
    public class Modificacion
    {
        public string Id { get; set; }
        public string Tipo { get; set; }
        public string Valor { get; set; }
        public string Cuenta { get; set; }

        // Constructor para inicializar la clase
     /*   public Modificacion(string id, string tipo, string valor, string cuenta)
        {
            Id = id;
            Tipo = tipo;
            Valor = valor;
            Cuenta = cuenta;
        }
     */
    }



       
    private readonly Dictionary<string, Modificacion> valoresModificados = [];
    
    /*
    public AddingMenuItems(Dictionary<string, Modificacion> valoresModificados)
    {
        this.valoresModificados = valoresModificados;
    }
    */
    // Definir los colores
    public int greenColor = 0x90EE90; // Verde claro
    public int whiteColor = 0xFFFFFF; // Blanco
    public int grayColor = 0xD3D3D3;  // Gris

    public int redColor = 0xFF0000;
    public int grayColorclaro = 0x50CC50;
    public int azulcolor = 0xF4A460;
    public int azulligthcolor = 0xFFDAB9;
    public int orangeColor = 0xFFA500;
    public int orageopaco = 10011129;
    public int orage = 33023;
    public Dictionary<string, SAPbouiCOM.Form> formMapping;

    private void Disconnect()
    {

        if (oCompany.Connected)
        {
            oCompany.Disconnect();
        }
    }


    private string GetFile()
    {
        GetFileNameClass oGetFileName = new()
        {
            Filter = "Files SCV |*.csv|File TXT|*.txt"
        };
        //oGetFileName.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Personal);
        Thread threadGetExcelFile = new(new ThreadStart(oGetFileName.GetFileName));
        threadGetExcelFile.SetApartmentState(ApartmentState.STA);

        try
        {
            threadGetExcelFile.Start();
            while (!threadGetExcelFile.IsAlive)
            {
                ; // Wait for thread to get started
            }

            Thread.Sleep(1); // Wait a sec more
            threadGetExcelFile.Join(); // Wait for thread to end

            // Use file name as you will here
            oForm.DataSources.UserDataSources.Item("UD14_3").Value = oGetFileName.FileName;

        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox(ex.Message, 1, "OK", "", "");
        }
        threadGetExcelFile = null;
        oGetFileName = null;

        return oForm.DataSources.UserDataSources.Item("UD14_3").Value;
    }




    public class GetFileNameClass
    {

        [DllImport("User32.Dll")]
        private static extern IntPtr GetForegroundWindow();

        private readonly OpenFileDialog _oFileDialog;

        // Properties
        public string FileName
        {
            get { return _oFileDialog.FileName; }
            set { _oFileDialog.FileName = value; }
        }

        public string Filter
        {
            get { return _oFileDialog.Filter; }
            set { _oFileDialog.Filter = value; }
        }

        public string InitialDirectory
        {
            get { return _oFileDialog.InitialDirectory; }
            set { _oFileDialog.InitialDirectory = value; }
        }

        // Constructor
        public GetFileNameClass()
        {
            _oFileDialog = new OpenFileDialog();
        }

        // Methods

        public void GetFileName()
        {
            IntPtr ptr = GetForegroundWindow();
            WindowWrapper oWindow = new(ptr);
            if (_oFileDialog.ShowDialog(oWindow) != DialogResult.OK)
            {
                _oFileDialog.FileName = string.Empty;
            }
        }


    }
    public class WindowWrapper : System.Windows.Forms.IWin32Window
    {

        private readonly IntPtr _hwnd;

        // Property
        public virtual IntPtr Handle
        {
            get { return _hwnd; }
        }

        // Constructor
#pragma warning disable  IDE0079
        public WindowWrapper(IntPtr handle)
#pragma warning restore  IDE0079
        {
            _hwnd = handle;
        }
    }



    public Dictionary<string, bool> BChooseFromListCFL = new()
    {
    { "CFL_3_1", true },
    { "CFL_3_2", true },
    { "CFL_3_3", true },
    { "CFL_3_4", true },
    { "CFL_3_5", true },
    { "CFL_3_6", true },
    { "CFL_3_7", true },
    { "CFL_3_8", true }
    };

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

            ReporteReglaService.CargarReglas(oCompany);

            return true;
        }
        catch (Exception ex)
        {
            //   SBO_Application.MessageBox(ex + "Ocurrió una falla al conectar DI API, reinicie SAP y vuelva a intentarlo", 1, "Ok", "", "");
            return false;
        }
    }



    #region menuentrada
    private void AddMenuItems()
    {
        _ = SBO_Application.Menus;
        SAPbouiCOM.MenuCreationParams oCreationPackage = (SAPbouiCOM.MenuCreationParams)SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams);
        try
        {
            string Path = System.Windows.Forms.Application.StartupPath;
            SAPbouiCOM.MenuItem oMenuItem = SBO_Application.Menus.Item("1536");
            System.Text.StringBuilder sb = new();
            sb.Append(Path + "\\logoPT3.jpg");
            string str = sb.ToString();
            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
            oCreationPackage.UniqueID = "FormP01";
            oCreationPackage.String = "ANWO FlowSuite";
            oCreationPackage.Image = str;
            oCreationPackage.Enabled = true;
            oCreationPackage.Position = oMenuItem.SubMenus.Count + 1;
            SAPbouiCOM.Menus oMenus = oMenuItem.SubMenus;
            oMenus.AddEx(oCreationPackage);
            oMenuItem = SBO_Application.Menus.Item("FormP01");
            oMenus = oMenuItem.SubMenus;
            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
            oCreationPackage.UniqueID = "FormP";
            oCreationPackage.String = "ANWO FlowSuite";
            oCreationPackage.Image = str;
            oMenus.AddEx(oCreationPackage);



        }
        catch
        {
            //     SBO_Application.MessageBox(ex + "Add.on Cargado con exito", 1, "Ok", "", "");
        }

    }

    public void InitializeForms()
    {
        // Inicializar el diccionario dentro de un método o constructor
        formMapping = new Dictionary<string, SAPbouiCOM.Form>
    {
        { "Form04", oForm4 },
        { "FormP", oFormC },
        { "Form02", oForm2 },
        { "Form03", oForm3 },
        { "FormO", oFormO },
        { "Form01", oForm1 },
        { "Form06", oForm6 },
        { "Form07", oForm7 },
        { "Form05", oForm5 },
        { "Form09", oForm9 },
        { "Form10", oForm10 },
        { "Form11", oForm11 },
        { "Form13", oForm13 },
        { "Form14", oForm14 },
        { "Form12", oForm12 }
    };
    }


    #endregion
    #region llamada al formulario


    private void CloseForms(params SAPbouiCOM.Form[] forms)
    {
        foreach (var form in forms)
        {
            if (form != null && form.TypeEx != null)
            {
                try
                {
                    form.Close();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(form);
                }
                catch (Exception ex)
                {
                    SBO_Application.MessageBox("Error cerrando el formulario: " + ex.Message);
                }
            }
        }
    }


    private void AddFormXML(ref string formulario)
    {
        InitializeForms();
        switch (formulario)
        {
            case "FormP.xml":
                CloseForms(oFormC, oForm1, oForm2, oForm3, oForm4, oForm5, oForm6, oForm7, oForm9, oForm10, oForm11, oForm12, oForm13, oForm14);
                break;
            case "Form01.xml":
                CloseForms(oForm1, oForm2, oForm3);
                break;
            case "Form05.xml":
                CloseForms(oForm5, oForm6, oForm7);
                break;
            case "Form06.xml":
                CloseForms(oForm6, oForm7);
                break;
            case "Form07.xml":
                CloseForms(oForm7);
                break;
            case "Form09.xml":
                CloseForms(oForm9);
                break;
            case "Form04.xml":
                CloseForms(oForm4, oForm5, oForm6, oForm7);
                break;
            case "Form02.xml":
                CloseForms(oForm2);
                break;
            case "Form03.xml":
                CloseForms(oForm3);
                break;
            case "Form00.xml":
                CloseForms(oFormO);
                break;
            case "Form10.xml":
                CloseForms(oForm10);
                break;
            case "Form11.xml":
                CloseForms(oForm11);
                break;
            case "Form12.xml":
                CloseForms(oForm12);
                break;
            case "Form13.xml":
                CloseForms(oForm13);
                break;
            case "Form14.xml":
                CloseForms(oForm14);
                break;
            default:
                break;
        }

             




        string basePath = AppDomain.CurrentDomain.BaseDirectory;
        string folder = System.IO.Path.Combine(basePath, "frm");
        string file = System.IO.Path.Combine(folder, formulario);

        if (!System.IO.File.Exists(file))
        {
            System.Windows.Forms.MessageBox.Show("XML no encontrado en:\n" + file);
            return;
        }

        System.Xml.XmlDocument oXML = new();
        oXML.Load(file);
        string xmlData = oXML.InnerXml.ToString();

        SAPbouiCOM.FormCreationParams oCreationPackage1 =
            (SAPbouiCOM.FormCreationParams)SBO_Application.CreateObject(
                SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams
            );
        oCreationPackage1.XmlData = xmlData;
       // oForm = SBO_Application.Forms.AddEx(oCreationPackage1);


        oCreationPackage1.XmlData = xmlData;

        // ✅ Establecer UniqueID si viene vacío
        if (string.IsNullOrEmpty(oCreationPackage1.UniqueID))
        {
            // Usamos un prefijo único basado en el nombre del XML
            oCreationPackage1.UniqueID = formulario.Replace(".xml", "");
        }

        // ✅ Verificar si el form ya existe y cerrarlo
        try
        {
            SAPbouiCOM.Form frmExistente = SBO_Application.Forms.Item(oCreationPackage1.UniqueID);
            if (frmExistente != null)
            {
                try { frmExistente.Close(); } catch { }
                System.Runtime.InteropServices.Marshal.ReleaseComObject(frmExistente);
            }
        }
        catch { /* No existe, continuar */ }

        // ✅ Crear el formulario
        try
        {
            oForm = SBO_Application.Forms.AddEx(oCreationPackage1);
        }
        catch (Exception ex)
        {
            if (ex.Message.Contains("already exists"))
            {
                // Si existe, lo seleccionamos
                oForm = SBO_Application.Forms.Item(oCreationPackage1.UniqueID);
                oForm.Select();
                return;
            }
            else
            {
                throw; // Otro error → lo mostramos
            }
        }



        if (formulario == "FormP.xml")
        {
            DATOSPUBLICOS.usuariosap = oCompany.UserName;
            Creardirectorio();
            try
            {
                // Mostrar mensaje en la barra de estado de SAP Business One
                SBO_Application.SetStatusBarMessage("Cargando sistema, por favor espere...", SAPbouiCOM.BoMessageTime.bmt_Short, false);
                // Aquí va el código para cargar el Add-On
                CargarAddOn();
                SBO_Application.SetStatusBarMessage("Solo falta cargar algunas parametrizaciones para comenzar...", SAPbouiCOM.BoMessageTime.bmt_Medium, false);
                // Una vez finalizada la carga
                CargarAddOn();
                SBO_Application.SetStatusBarMessage("Sistema cargado correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, false);
            }
            catch (Exception ex)
            {
                // Si hay algún error, mostrarlo en la barra de estado
                SBO_Application.SetStatusBarMessage("Error al cargar el sistema: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Long, true);
            }

            oForm.Freeze(true);
            try
            {
                usuario = oCompany.UserName;
                oForm.Width = 1400;
                oForm.Height = 650;
                oForm.Items.Item("FD01").Width = 400;
                oForm.Items.Item("FD02").Width = 400;
                oForm.Items.Item("FD03").Width = 400;
                oForm.Items.Item("GRDATOS").Width = 1250;
                oForm.Items.Item("GRDATOS").Height = 400;
                oForm.DataSources.UserDataSources.Add("TXTNIVEL", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 10);

                for (int i = 1; i <= 15; i++)
                {
                    // Construimos el ID del item dinámicamente
                    string itemId = $"Item3_{i}";

                    // Obtenemos el item del formulario
                    SAPbouiCOM.Item oItem = oForm.Items.Item(itemId);

                    // Ajustamos el alto del item
                    oItem.Height = 20;

                    // Ajustamos el tamaño de la fuente
                    SAPbouiCOM.EditText oEditText = (SAPbouiCOM.EditText)oItem.Specific;

                    // Ajustamos el tamaño de la fuente (esto se hace a nivel del Item, no del EditText)
                    oItem.Top += 0;  // Por si se requiere alguna manipulación adicional en el ítem
                    oItem.Width += 0; // Por si se requiere alguna manipulación adicional en el ítem

                }


                for (int i = 1; i <= 6; i++)
                {
                    // Construimos el ID del item dinámicamente
                    string itemId = $"Combo3_{i}";

                    // Obtenemos el item del formulario
                    SAPbouiCOM.Item oItem = oForm.Items.Item(itemId);

                    // Ajustamos el alto del item
                    oItem.Height = 20;

                    // Obtenemos el objeto ComboBox asociado al item
                    oComboBox = (SAPbouiCOM.ComboBox)oItem.Specific;

                    // Ajustamos el tamaño de la fuente
                    oItem.Top += 0;  // Por si se requiere alguna manipulación adicional en el ítem
                    oItem.Width += 0; // Por si se requiere alguna manipulación adicional en el ítem

                    // No existe un método directo para cambiar la fuente en un ComboBox en SAP Business One,
                    // si se necesita personalización adicional, se debe revisar la documentación de SAP Business One.
                }
                try
                {
                    AsignarRecordset();
                    SQL = "SELECT AbsId, Name FROM OBGS with (nolock) WHERE YEAR(FinancYear) = YEAR(GETDATE())";
                    rss.DoQuery(SQL);
                    oComboBox = (SAPbouiCOM.ComboBox)oForm.Items.Item("Combo3_5").Specific;
                    for (int i = oComboBox.ValidValues.Count - 1; i >= 0; i--)
                    {
                        oComboBox.ValidValues.Remove(i, SAPbouiCOM.BoSearchKey.psk_Index);
                    }

                    while (!rss.EoF)
                    {
                        string absId = rss.Fields.Item("AbsId").Value.ToString();
                        string name = rss.Fields.Item("Name").Value.ToString();

                        // Añadir los valores al ComboBox
                        oComboBox.ValidValues.Add(absId, name);

                        rss.MoveNext();
                    }
                    CerrarRecordSet();

                }
                catch (Exception ex)
                {
                    // Manejo de excepciones
                    SBO_Application.MessageBox("Error al ejecutar la consulta: " + ex.Message);
                }

                try
                {
                    AsignarRecordset();
                    SQL = "SELECT AbsId, Name FROM OFRT with (nolock) WHERE DocType = 'C'";
                    rss.DoQuery(SQL);
                    oComboBox = (SAPbouiCOM.ComboBox)oForm.Items.Item("Combo3_3").Specific;
                    for (int i = oComboBox.ValidValues.Count - 1; i >= 0; i--)
                    {
                        oComboBox.ValidValues.Remove(i, SAPbouiCOM.BoSearchKey.psk_Index);
                    }

                    while (!rss.EoF)
                    {
                        string absId = rss.Fields.Item("AbsId").Value.ToString();
                        string name = rss.Fields.Item("Name").Value.ToString();

                        // Añadir los valores al ComboBox
                        oComboBox.ValidValues.Add(absId, name);

                        rss.MoveNext();
                    }
                    CerrarRecordSet();

                }
                catch (Exception ex)
                {
                    // Manejo de excepciones
                    SBO_Application.MessageBox("Error al ejecutar la consulta: " + ex.Message);
                }


                try
                {
                    AsignarRecordset();
                    SQL = "SELECT CatId, Name FROM OFRC WITH(NOLOCK) WHERE TemplateId = 28 AND Levels = 4";
                    rss.DoQuery(SQL);
                    oComboBox = (SAPbouiCOM.ComboBox)oForm.Items.Item("Combo3_4").Specific;
                    for (int i = oComboBox.ValidValues.Count - 1; i >= 0; i--)
                    {
                        oComboBox.ValidValues.Remove(i, SAPbouiCOM.BoSearchKey.psk_Index);
                    }

                    while (!rss.EoF)
                    {
                        string CatId = rss.Fields.Item("CatId").Value.ToString();
                        string name = rss.Fields.Item("Name").Value.ToString();

                        // Añadir los valores al ComboBox
                        oComboBox.ValidValues.Add(CatId, name);

                        rss.MoveNext();
                    }
                    CerrarRecordSet();

                }
                catch (Exception ex)
                {
                    // Manejo de excepciones
                    SBO_Application.MessageBox("Error al ejecutar la consulta: " + ex.Message);
                }

                SAPbobsCOM.UserTable oUDT = oCompany.UserTables.Item("ZCONPRED");
                if (oUDT.GetByKey("1"))
                {
                    string valor = FormDesign.Item3_1;
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_1}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_VBO").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_2}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_VNA").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_3}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_AAD").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_4}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_PEX").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_5}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_PNA").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_6}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_CLN").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_7}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_CLE").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_8}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_CTA_CHE").Value.ToString();


                   

                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_9}").ValueEx =    FormatSAP(oUDT.UserFields.Fields.Item("U_PRE_FAC_AAD").Value);

                   
                    // oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_9}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_FAC_AAD").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_10}").ValueEx = FormatSAP(oUDT.UserFields.Fields.Item("U_PRE_FAC_APL").Value);
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_11}").ValueEx = FormatSAP(oUDT.UserFields.Fields.Item("U_PRE_FAC_IVA").Value);
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_12}").ValueEx = FormatSAP(oUDT.UserFields.Fields.Item("U_PRE_FAC_INC").Value);
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_13}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_MES_INI").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_1}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_MES_FIN").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_2}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_MES_CAL").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_3}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_COD_PRD").Value.ToString();

                    var valorFecha = oUDT.UserFields.Fields.Item("U_PRE_FEC_ITR").Value;
                    if (valorFecha != null && !string.IsNullOrWhiteSpace(valorFecha.ToString()))
                    {
                        DateTime fecha = Convert.ToDateTime(valorFecha.ToString());
                        oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_14}").ValueEx = fecha.ToString("yyyyMMdd");
                    }
                    //   oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_14}").ValueEx    = Convert.ToDateTime(oUDT.UserFields.Fields.Item("U_PRE_FEC_ITR").Value.ToString());
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_4}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_IDE_VTA").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_5}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_COD_PRE").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_15}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_COD_PSG").Value.ToString();
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_6}").ValueEx = oUDT.UserFields.Fields.Item("U_PRE_COD_TCB").Value.ToString();
                }
                else
                {
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_1}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_2}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_3}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_4}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_5}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_6}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_7}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_8}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_9}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_10}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_11}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_12}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_13}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_1}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_2}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_3}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_14}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_4}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_5}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UD_3_{FormDesign.Item3_15}").ValueEx = "";
                    oForm.DataSources.UserDataSources.Item($"UC_3_{FormDesign.Combo3_6}").ValueEx = "";
                }

                
                    NEWPERIODOCONFIGURACIONPREDICTOR();
                    CONFIGURACIONPREDICTOR();
                    PARAMETRODERECAUDACIONACTIVO();
                    oForm.DataSources.UserDataSources.Item("TXTMP").Value = DATOSPUBLICOS.MESES;
                    PARAMETRODERECAUDACIONHISTORICO();
                

            }

            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
                oFolder = (SAPbouiCOM.Folder)oForm.Items.Item("FD01").Specific;
                oFolder.Select();
                // Actualizar el formulario para reflejar cualquier cambio
                oForm.Update();
            }

        }


        if (formulario == "Form01.xml")
        {
            try
            {
                oForm.Freeze(true);
                usuario = oCompany.UserName;

                int dato = 0;

                for (int i = 0; i < 12; i++)
                {
                    for (int c = 0; c < 12; c++)
                    {
                        arrayanwo[i, c] = 120000;
                    }
                }



                CultureInfo ci = new("es-ES");
                DATOSPUBLICOS.CON_MES = char.ToUpper(DateTime.Now.ToString("MMMM", ci)[0]) + DateTime.Now.ToString("MMMM", ci).Substring(1);
                DATOSPUBLICOS.CON_PERIODO = DateTime.Now.ToString("yyyy");
                DATOSPUBLICOS.COLOR = oForm.Items.Item("TXT_003").ForeColor;
                int bakcolor = oForm.Items.Item("TXT_00").BackColor;
                oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB01");
                oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
                oCheckBox.Checked = false;

                oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB02");
                oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
                oCheckBox.Checked = false;
                oForm.Items.Item("BT_GRABAR").Enabled = false;
                oForm.DataSources.UserDataSources.Item("TXT_00").Value = DATOSPUBLICOS.MESES;
            }

            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }

        }


        if (formulario == "Form10.xml")
        {
           // VerGrillaOG_F10(oForm, SBO_Application);

        }

        if (formulario == "Form11.xml")
        {
            // oForm.Items.Item("Item11_1").RightJustified = true;
            oForm.Items.Item("Item11_1").Height = 20;
            oForm.Items.Item("Item11_1").FontSize = 12;

            oForm.Items.Item("Item11_2").RightJustified = true;
            oForm.Items.Item("Item11_2").Height = 20;
            oForm.Items.Item("Item11_2").FontSize = 12;


            VerGrillaOG_F11(oForm, SBO_Application);
            valoresModificados.Clear();
        }
        if (formulario == "Form12.xml")
        {

            oForm.Items.Item("Item12_1").RightJustified = true;
            oForm.Items.Item("Item12_1").Height = 20;
            oForm.Items.Item("Item12_1").FontSize = 12;

            VerGrillaOG_F12(oForm, SBO_Application);
            valoresModificados.Clear();

        }

        if (formulario == "Form13.xml")
        {
            VerGrillaOG_F13(oForm, SBO_Application);
            valoresModificados.Clear();

        }


        if (formulario == "Form14.xml")
        {
            oForm.Items.Item("Item14_1").Height = 20;
            oForm.Items.Item("Item14_0").Height = 20;

            oForm.Items.Item("Item14_2").Height = 20;
            oForm.Items.Item("Item14_3").Height = 20;

            BloquearBoton14_6();

       //     oForm.Items.Item("Item14_6").Enabled = false;

            oItem = oForm.Items.Item("Item14_1");
            oComboBox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
            oComboBox.ValidValues.Add("", "");
            try
            {
                AsignarRecordset();
                SQL = "EXEC SPA13_CONTAB_PRESUPUESTO ";
                rss.DoQuery(SQL);
                while (!rss.EoF)
                {
                    oComboBox.ValidValues.Add(Convert.ToString(rss.Fields.Item("Id").Value) + '-' + Convert.ToString(rss.Fields.Item("Nombre").Value), Convert.ToString(rss.Fields.Item("Id").Value));
                    rss.MoveNext();

                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText("Error COM: " + ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                CerrarRecordSet();
            }

        }


        /*
        if (formulario == "Form09.xml")
        {
            try
            {


                oForm.Freeze(true);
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
                    item.BackColor = 0x00FF00;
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
                    item.BackColor = 0xFFFFD7;
                    item.ForeColor = 0xFF0000;

                }

                oForm.Items.Item("G_DFF9").Enabled = false;
                oItem = oForm.Items.Item("G_DFF9");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_ParametroDistribucionMensual ");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                if (oGrid.Columns.Count != 0)
                {
                    oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                    oGrid.Columns.Item(0).RightJustified = false;
                    oGrid.Columns.Item(1).RightJustified = false;
                    oGrid.Columns.Item(2).RightJustified = false;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.TitleObject.Sortable = true;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                    EdiColGrid.TitleObject.Sortable = true;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(2));
                    EdiColGrid.TitleObject.Sortable = true;
                    oGrid.Rows.SelectedRows.Add(0);
                }
                else
                {
                    oForm.DataSources.UserDataSources.Item("UD_01").ValueEx = "16.6";
                    oForm.DataSources.UserDataSources.Item("UD_02").ValueEx = "16.6";
                    oForm.DataSources.UserDataSources.Item("UD_03").ValueEx = "16.6";
                    oForm.DataSources.UserDataSources.Item("UD_04").ValueEx = "16.6";
                    oForm.DataSources.UserDataSources.Item("UD_05").ValueEx = "16.6";
                    oForm.DataSources.UserDataSources.Item("UD_06").ValueEx = "17";
                    oForm.DataSources.UserDataSources.Item("UD_TG").ValueEx = "100";

                }
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                oGrid.Rows.SelectedRows.Add(0);


                if (oGrid.Columns.Count != 0)
                {

                    AsignarRecordset();
                    SQL = "EXEC SPA13_FS_DetalleDistribucion ";
                    rss.DoQuery(SQL);
                    if (!rss.EoF)
                    {

   
                        oForm.DataSources.UserDataSources.Item("UD_01").Value = FormatSAP(rss.Fields.Item("MES_1").Value);
                        oForm.DataSources.UserDataSources.Item("UD_02").Value = FormatSAP(rss.Fields.Item("MES_2").Value);
                        oForm.DataSources.UserDataSources.Item("UD_03").Value = FormatSAP(rss.Fields.Item("MES_3").Value);
                        oForm.DataSources.UserDataSources.Item("UD_04").Value = FormatSAP(rss.Fields.Item("MES_4").Value);
                        oForm.DataSources.UserDataSources.Item("UD_05").Value = FormatSAP(rss.Fields.Item("MES_5").Value);
                        oForm.DataSources.UserDataSources.Item("UD_06").Value = FormatSAP(rss.Fields.Item("MES_6").Value);
                        oForm.DataSources.UserDataSources.Item("UD_TG").ValueEx = FormatSAP(100); ;
                        oForm.DataSources.UserDataSources.Item("UD_16").ValueEx = Convert.ToString(rss.Fields.Item("APLICAR").Value);

                    }
                    CerrarRecordSet();


                    AsignarRecordset();
                    SQL = "EXEC SPA13_FS_DeudaVencidaTotal;";
                    rss.DoQuery(SQL);
                    if (!rss.EoF)
                    {


                        try
                        {

                            var userDataSource = oForm.DataSources.UserDataSources.Item("UD_MG") ?? throw new Exception("UserDataSource 'UD_MG' no está inicializado.");

                            // Asegúrate de que el valor de 'DEUDA' no sea nulo
                            var deudaValue = rss.Fields.Item("DEUDA").Value;
                            if (deudaValue != null)
                            {
                                // Asignar el valor convertido a cadena
                                string formattedResult = deudaValue.ToString("#,##0", System.Globalization.CultureInfo.InvariantCulture);
                                formattedResult = "$ " + formattedResult; // Añadir el espacio después del símbolo de moneda
                                userDataSource.ValueEx = formattedResult;
                            }
                            else
                            {
                                throw new Exception("El valor de 'DEUDA' es nulo.");
                            }

                            deudavencida = Convert.ToDouble(rss.Fields.Item("DEUDA").Value);

                        }
                        catch (COMException comEx)
                        {
                            SBO_Application.StatusBar.SetText("Error COM: " + comEx.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        }
                        catch (Exception ex)
                        {
                            SBO_Application.StatusBar.SetText("Error general: " + ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        }

                    }
                }
                CerrarRecordSet();


                try
                {
                    // --- Configuración cultural estable (en-US) ---
                    var cultureUS = new System.Globalization.CultureInfo("en-US");

                    // --- Validar el valor base (UD_MG) ---
                    if (!double.TryParse(Convert.ToString(deudavencida), NumberStyles.Any, cultureUS, out double valueMG))
                    {
                        throw new Exception("El valor de 'UD_MG' no es válido o está vacío.");
                    }

                    // --- Lista de UserDataSources de los meses ---
                    string[] months = { "UD_01", "UD_02", "UD_03", "UD_04", "UD_05", "UD_06" };

                    // --- Recorrer cada mes y calcular distribución ---
                    foreach (string month in months)
                    {
                        // Obtener y limpiar el valor del mes
                        string monthRaw = oForm.DataSources.UserDataSources.Item(month).ValueEx?.Trim();
                        string monthValue = FormatSAP(monthRaw);

                        // Validar valor del mes
                        if (string.IsNullOrWhiteSpace(monthValue) ||
                            !double.TryParse(monthValue, NumberStyles.Any, cultureUS, out double valueMonth))
                        {
                            throw new Exception($"El valor de '{month}' no es válido o está vacío.");
                        }

                        // --- Calcular resultado ---
                        double result = (valueMG * valueMonth) / 100.0;

                        // --- Formatear resultado monetario ---
                        string formattedResult = string.Format(cultureUS, "$ {0:#,##0}", Math.Round(result, 0));

                        // --- Asignar al UserDataSource correspondiente ---
                        string resultField = month.Replace("UD_", "UD_M");
                        oForm.DataSources.UserDataSources.Item(resultField).ValueEx = formattedResult;
                    }

                    // --- Activar siguiente control tras cálculo ---
                  oForm.Items.Item("CBXF916").Specific.Active = true;
                }
                catch (Exception ex)
                {
                    // Mostrar el error de forma clara en la barra de estado
                    SBO_Application.StatusBar.SetText(
                        $"❌ Error: {ex.Message}",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error
                    );
                }
            }

            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
                oForm.Refresh();
            }
            SumEditTextValues(oForm);
        }
        */

        if (formulario == "Form06.xml")
        {
            /*   if (DATOSPUBLICOS.NombreCuenta == "PROV. EXTRANJEROS - MERCADERIAS")
            {
                oForm.Width = 1250;
                oForm.Height = 450;
                oForm.Left = 80;
            }
            */
//            VISUALIZARTABLARESUMENDETALLEFLUJOXCUENTA();

        }

        if (formulario == "Form07.xml")
        {
            SBO_Application.SetStatusBarMessage("Recuperando información en el sistema, por favor espere...", SAPbouiCOM.BoMessageTime.bmt_Short, false);
            // Aquí va el código para cargar el Add-On
            CargarAddOn();

            VISUALIZARTABLARESUMENDETALLEFLUJOXCUENTA4();
            // Una vez finalizada la carga
            SBO_Application.SetStatusBarMessage("Información recuperda correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, false);
        }



        if (formulario == "Form05.xml")
        {
            if (DATOSPUBLICOS.NombreCuenta == "PROV. EXTRANJEROS - MERCADERIAS")
            {
                oForm.Width = 1320;
                oForm.Left = 65;
            }
            VISUALIZARTABLADETALLEFLUJOXCUENTA();
        }


        if (formulario == "Form04.xml")
        {
   //         VISUALIZARTABLADETALLEFLUJO();
        }


        if (formulario == "Form02.xml")
        {
            VISUALIZARTABLAPROMEDIO();
        }

        if (formulario == "Form03.xml")
        {
            VISUALIZAROTRASTABLAPROMEDIO();
        }

        if (formulario == "Form00.xml")
        {
            try
            {
                oForm.Freeze(true);

                oForm.Items.Item("Item00_2").RightJustified = true;
                oForm.Items.Item("Item00_2").Height = 20;
                oForm.Items.Item("Item00_2").FontSize = 12;

                oForm.Items.Item("Item00_1").Height = 20;
                oForm.Items.Item("Item00_1").FontSize = 12;

                SAPbouiCOM.EditText oEditText;

                // Verificar si el elemento y la fuente de datos existen antes de usarlos
                SAPbouiCOM.Item oItem = oForm.Items.Item("Item00_2");

                if (oItem != null)
                {
                    // Intentar convertir el objeto a un EditText de forma segura
                    oEditText = oItem.Specific as EditText;

                    if (oEditText != null)
                    {
                        // Verificar que la fuente de datos exista
                        SAPbouiCOM.UserDataSource oUserDataSource = oForm.DataSources.UserDataSources.Item("UD_00_2");

                        if (oUserDataSource != null)
                        {
                            // Asignar el valor desde la fuente de datos pública
                            oUserDataSource.Value = DATOSPUBLICOS.TXTMONTOT;
                        }
                        else
                        {
                            // Manejo de error: la fuente de datos no existe
                            SBO_Application.MessageBox("No se encontró la fuente de datos Item00_2.");
                        }
                    }
                    else
                    {
                        // Manejo de error: el elemento no es del tipo EditText
                        SBO_Application.MessageBox("El elemento Item00_2 no es un campo de texto.");
                    }
                }
                else
                {
                    // Manejo de error: no se encontró el elemento en el formulario
                    SBO_Application.MessageBox("No se encontró el elemento Item00_2 en el formulario.");
                }


                // Obtener el elemento y el campo de texto solo una vez
                oItem = oForm.Items.Item("Item00_1");
                oEditText = oItem.Specific as EditText;

                if (oEditText != null)
                {
                    // Asignar el color al texto
                    oEditText.ForeColor = DATOSPUBLICOS.COLOR;

                    // Asignar el valor desde los datos públicos
                    oForm.DataSources.UserDataSources.Item("UD_00_1").Value =
                        "Movimientos relacionados al periodo : " + DATOSPUBLICOS.MES + " del " + DATOSPUBLICOS.PERIODO;

                    // Ajustar el ancho del campo de texto en función del contenido y otros elementos
                    int totalWidth = (oEditText.Value.Length * 2) + oForm.Items.Item("Item00_1").Width + 120;
                    oItem.Width = totalWidth;
                }
                else
                {
                    // Manejo de error: si el campo de texto no es válido
                    SBO_Application.MessageBox("El elemento Item00_1 no es un campo de texto.");
                }


                MOSTRARDATOSOTROSMOVIMIENTOS();
            }

            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }

        }

    }
    #endregion


   

    public static string FormatSAP(object val)
    {
        if (val == null)
        {
            return "0";
        }

        string s = val.ToString().Trim();
        // Convertir coma decimal a punto si es necesario
        if (s.Contains(",") && !s.Contains("."))
        {
            s = s.Replace(",", ".");
        }
        // Quitar separador de miles si vino así "1.234,56" → "1234.56"
        if (s.Count(c => c == '.') > 1)
        {
            s = s.Replace(".", "");
        }

        if (!decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal parsed))
        {
            return s;
        }

        // Formato: miles pero decimales EXACTOS
        int decimalCount = s.Contains(".") ? s.Length - s.IndexOf('.') - 1 : 0;

        string fmt = "N" + decimalCount.ToString();  // N3, N4, etc según los decimales reales
        return parsed.ToString(fmt, CultureInfo.CreateSpecificCulture("en-US"));
    }




    private void Creardirectorio()
    {
        DIRECTORIO.STRINGDIRECTORIO = oCompany.ExcelDocsPath.ToString();
        string basePath = Path.Combine(Directory.GetCurrentDirectory(), DIRECTORIO.STRINGDIRECTORIO);
        string subDirectory = Path.Combine(basePath, "presupuesto_error");

        try
        {
            // Verificar si la carpeta "temp" existe, si no, crearla
            if (!Directory.Exists(basePath))
            {
                Directory.CreateDirectory(basePath);
                Console.WriteLine("Directorio 'temp' creado.");
            }

            // Verificar si la carpeta "presupuesto_error" dentro de "temp" existe, si no, crearla
            if (!Directory.Exists(subDirectory))
            {
                Directory.CreateDirectory(subDirectory);
                Console.WriteLine("Directorio 'presupuesto_error' creado dentro de 'tmp'.");
            }
            else
            {
                    string[] picList = Directory.GetFiles(subDirectory, "*.txt");
                    foreach (string f in picList)
                    {
                        File.Delete(f);
                    }
                Console.WriteLine("El directorio 'presupuesto_error' ya existe.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error al gestionar directorios: {ex.Message}");
        }
    }






    private void AsignarRecordset()
    {
        rss = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
        SQL = null;

    }

    public void SumEditTextValues(SAPbouiCOM.Form oForm)
    {
        // --- Cultura estable: punto decimal y coma para miles ---
        var cultureUS = new System.Globalization.CultureInfo("en-US");

        double total = 0;
        int startId = 901;
        int endId = 906;

        // --- Recorre los EditText y suma sus valores ---
        for (int i = startId; i <= endId; i++)
        {
            string itemUID = "ITMF" + i;
            SAPbouiCOM.Item oItem = oForm.Items.Item(itemUID);
            SAPbouiCOM.EditText oEditText = (SAPbouiCOM.EditText)oItem.Specific;

            // Intentar parsear respetando cultura en-US
            if (double.TryParse(oEditText.Value, NumberStyles.Any, cultureUS, out double value))
            {
                total += value;
            }
            else
            {
                SBO_Application.StatusBar.SetText(
                    $"Error al convertir el valor de {itemUID}",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );
            }
        }

        // --- Determinar formato según valor ---
        string formattedTotal;
        if (Math.Abs(total - 100.0) < 0.0001) // Exactamente 100
        {
            formattedTotal = total.ToString("#,##0", cultureUS);
        }
        else
        {
            formattedTotal = total.ToString("#,##0.00", cultureUS);
        }

        // --- Mostrar el total en barra de estado ---
        SBO_Application.StatusBar.SetText(
            $"✅ Total Sumado: {formattedTotal}",
            SAPbouiCOM.BoMessageTime.bmt_Short,
            SAPbouiCOM.BoStatusBarMessageType.smt_Success
        );

        // --- Actualizar UserDataSource con el formato correcto ---
        oForm.DataSources.UserDataSources.Item("UD_TG").ValueEx = formattedTotal;
    }


    /*
    public void SumEditTextValues(SAPbouiCOM.Form oForm)
    {
        double total = 0;
        int startId = 901;
        int endId = 906;

        // Recorre los EditText y suma sus valores
        for (int i = startId; i <= endId; i++)
        {
            string itemUID = "ITMF" + i;
            SAPbouiCOM.Item oItem = oForm.Items.Item(itemUID);
            SAPbouiCOM.EditText oEditText = (SAPbouiCOM.EditText)oItem.Specific;

            // Convertir el valor a double y sumarlo al total
            if (double.TryParse(oEditText.Value, out double value))
            {
                total += value;
            }
            else
            {
                SBO_Application.StatusBar.SetText("Error al convertir el valor de " + itemUID, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        // Mostrar el total en la barra de estado o en otro campo
        SBO_Application.StatusBar.SetText("Total Sumado: " + total, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

        // Alternativamente, puedes mostrar el resultado en otro EditText o realizar más operaciones
        // Ejemplo: colocar el resultado en otro EditText


        oForm.DataSources.UserDataSources.Item("UD_TG").ValueEx = total.ToString();
    }
    */


    private void SetFilters()
    {

        var oFilters = new SAPbouiCOM.EventFilters();

        // Formularios a aplicar filtros
        var formsToFilter = new string[] { "FormP", "Form01", "Form02", "Form03", "Form04", "Form05", "Form06", "Form07", "Form09", "FormO", "Form10", "Form11" , "Form12" , "Form13", "Form14"};

        // Configuración de filtros por tipo de evento
        var eventsAndForms = new Dictionary<SAPbouiCOM.BoEventTypes, string[]>
        {
            { SAPbouiCOM.BoEventTypes.et_VALIDATE, new string[] { "Form09" , "Form10",  "Form11","Form12","Form13" } },
            { SAPbouiCOM.BoEventTypes.et_LOST_FOCUS, new string[] { "Form12" } },
            { SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE, new string[] { "FormP", "Form10", "Form09", "Form04", "Form0" } },
            { SAPbouiCOM.BoEventTypes.et_MENU_CLICK, formsToFilter },
            { SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST, new string[] { "FormP" } },
            { SAPbouiCOM.BoEventTypes.et_COMBO_SELECT, new string[] { "FormP", "Form09","Form10" } },
            { SAPbouiCOM.BoEventTypes.et_FORM_LOAD, formsToFilter },
            { SAPbouiCOM.BoEventTypes.et_FORM_RESIZE, formsToFilter },
            { SAPbouiCOM.BoEventTypes.et_FORM_VISIBLE, formsToFilter },
             { SAPbouiCOM.BoEventTypes.et_CLICK, new string[] { "Form04", "Form05", "Form06" } }, 
            { SAPbouiCOM.BoEventTypes.et_FORM_CLOSE, formsToFilter },
            { SAPbouiCOM.BoEventTypes.et_KEY_DOWN, new string[] { "FormP", "Form01" , "Form12" } },
            { SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED, formsToFilter}
        };

        // Añadir los filtros a la aplicación
        foreach (var eventAndForms in eventsAndForms)
        {
            var oFilter = oFilters.Add(eventAndForms.Key);
            foreach (var form in eventAndForms.Value)
            {
                oFilter.AddEx(form);
            }
        }

        // Aplicar los filtros
        SBO_Application.SetFilter(oFilters);
    }


    void CargarDatosEnGrid(SAPbouiCOM.Form oForm)
    {
        try
        {
            oForm.Freeze(true); // 🟢 Congelar el formulario mientras se cargan los datos
            oForm.Items.Item("G_PRESTO").Enabled = false;

            bool Paso = false;
            SAPbouiCOM.Item oItem = oForm.Items.Item("G_PRESTO");
            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oItem.Specific;
            SAPbouiCOM.DataTable oDataTable = null;

            // Verificar si ya existe el DataTable en el Form
            for (int i = 0; i < oForm.DataSources.DataTables.Count; i++)
            {
                if (oForm.DataSources.DataTables.Item(i).UniqueID == "DT_PRESTO")
                {
                    oDataTable = oForm.DataSources.DataTables.Item(i);
                    Paso = true;
                    break;
                }
            }

            // Si no existe, lo creamos
            if (!Paso) { oDataTable = oForm.DataSources.DataTables.Add("DT_PRESTO"); }
            oDataTable.Clear();

            // 🟢 Crear columnas en el DataTable
            oDataTable.Columns.Add("Cuenta", BoFieldsType.ft_AlphaNumeric, 20);
            oDataTable.Columns.Add("Enero", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Febrero", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Marzo", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Abril", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Mayo", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Junio", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Julio", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Agosto", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Septiembre", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Octubre", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Noviembre", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Diciembre", BoFieldsType.ft_Float);
            oDataTable.Columns.Add("Acumulado", BoFieldsType.ft_Float);
        



            int totalFilas = datos.Count;
            for (int i = 0; i < totalFilas; i++)
            {
                oDataTable.Rows.Add();
            }


            // 🟢 Cargar datos en el Grid
            SAPbouiCOM.ProgressBar oProgBar = SBO_Application.StatusBar.CreateProgressBar("Cargando datos en el Grid...", datos.Count, false);



            for (int i = 0; i < totalFilas; i++)
            {
#pragma warning disable IDE0079, IDE0042
                var item = datos[i];
#pragma warning restore IDE0079, IDE0042
                oProgBar.Value = i + 1; // Actualizar barra de progreso

                // 🔹 Asignar valores a cada celda verificando tipos de datos


                oDataTable.SetValue("Cuenta", i, item.C_CUENTA);
                oDataTable.SetValue("Enero", i, Convert.ToDouble(item.CMES_ENE));
                oDataTable.SetValue("Febrero", i, Convert.ToDouble(item.CMES_FEB));
                oDataTable.SetValue("Marzo", i, Convert.ToDouble(item.CMES_MAR));
                oDataTable.SetValue("Abril", i, Convert.ToDouble(item.CMES_ABR));
                oDataTable.SetValue("Mayo", i, Convert.ToDouble(item.CMES_MAY));
                oDataTable.SetValue("Junio", i, Convert.ToDouble(item.CMES_JUN));
                oDataTable.SetValue("Julio", i, Convert.ToDouble(item.CMES_JUL));
                oDataTable.SetValue("Agosto", i, Convert.ToDouble(item.CMES_AGO));
                oDataTable.SetValue("Septiembre", i, Convert.ToDouble(item.CMES_SEP));
                oDataTable.SetValue("Octubre", i, Convert.ToDouble(item.CMES_OCT));
                oDataTable.SetValue("Noviembre", i, Convert.ToDouble(item.CMES_NOV));
                oDataTable.SetValue("Diciembre", i, Convert.ToDouble(item.CMES_DIC));
                oDataTable.SetValue("Acumulado", i, Convert.ToDouble(item.C_ACUM));
               
            }

            // 🔹 Configurar el Grid con el DataTable
            oGrid.DataTable = oDataTable;
            oGrid.AutoResizeColumns();
            oGrid.SelectionMode = BoMatrixSelect.ms_Auto;

            // 🔹 Ajustar formato y alineación de columnas
            for (int col = 1; col < oGrid.Columns.Count; col++)
            {
                SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)oGrid.Columns.Item(col);
                ediColGrid.ColumnSetting.SumType = BoColumnSumType.bst_Auto;
                oGrid.Columns.Item(col).RightJustified = true;
                oGrid.Columns.Item(col).Width = 110;
            }

            // 🔹 Finalizar carga y liberar memoria
            oProgBar.Stop();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);

            if (oDataTable.Rows.Count != 0)
            {
                DesBloquearBoton14_6();
            }

        //    SBO_Application.MessageBox("Carga de datos completada con éxito.", 1, "Ok", "", "");
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText($"Error al cargar el Grid: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false); // 🔓 Descongelar el formulario
        }

    }
    private void VISUALIZAROTRASTABLAPROMEDIO()
    {
        try
        {
            oForm.Freeze(true);

            // Desactivar el ítem y obtener el grid
            oForm.Items.Item("GTAOPRO").Enabled = false;
            oGrid = (SAPbouiCOM.Grid)oForm.Items.Item("GTAOPRO").Specific;

            // Ejecutar la consulta y verificar si hay columnas
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_VisualizaTablaPromedioReal");

            if (oGrid.Columns.Count > 0)
            {
                // Configuración del grid
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                for (int i = 0; i < 4; i++)
                {
                    var column = (SAPbouiCOM.EditTextColumn)oGrid.Columns.Item(i);
                    column.RightJustified = true;
                    column.TitleObject.Sortable = true;
                }
            }
        }
        catch (Exception ex)
        {
            // Manejo de errores y liberación de la congelación del formulario
            // Es buena práctica registrar el error para facilitar el diagnóstico
            SBO_Application.MessageBox("Existe un error " + Environment.NewLine + ex, 1, "Ok", "", "");
        }
        finally
        {
            // Asegurar que el formulario se descongele
            oForm.Freeze(false);
        }

    }

    private (string peridotitulo, int numeroMestitulo) Calculomesperiodo(string nombreMestitulo, string nombreMes, string periodo)
    {
        // Obtener los números de los meses correspondientes
        DateTime fechaMes = DateTime.ParseExact(nombreMes, "MMMM", new CultureInfo("es-ES"));
        int numeroMes = fechaMes.Month;
        DateTime fechaTituloMes = DateTime.ParseExact(nombreMestitulo, "MMMM", new CultureInfo("es-ES"));
        int numeroMestitulo = fechaTituloMes.Month;
        // Convertir el periodo actual a un entero
        int periodoActual = int.Parse(periodo);
        return (peridotitulo: numeroMes <= numeroMestitulo ? periodo : (periodoActual + 1).ToString(), numeroMestitulo);

    }

    private void VISUALIZARTABLARESUMENDETALLEFLUJOXCUENTA4()
    {
        try
        {
            oForm.Freeze(true);
            (string peridotitulo, int numeroMestitulo) = Calculomesperiodo(DATOSPUBLICOS.TituloGrilla, DATOSPUBLICOS.NOMBREMES, DATOSPUBLICOS.PERIODO);
            // Crear el formato de cultura para español (es-ES)
            // Configura etiquetas estáticas basadas en condiciones y datos globales
            UpdateStaticText7(oForm, "ST_07_AA", peridotitulo);
            UpdateStaticText7(oForm, "ST_07_CC", DATOSPUBLICOS.Cuentas);
            UpdateStaticText7(oForm, "ST_07_NC", DATOSPUBLICOS.NombreCuenta);
            UpdateStaticText7(oForm, "ST_07_MD", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
            UpdateStaticText7(oForm, "ST_07_VC", DATOSPUBLICOS.tipocambio);
            UpdateStaticText7(oForm, "ST_07_PP", DATOSPUBLICOS.TituloGrilla);
            // Configuración y consulta de la grilla
            SAPbouiCOM.Item oGridItem = oForm.Items.Item("OG_F07");
            oGridItem.Enabled = false;
            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oGridItem.Specific;
            oGrid.DataTable.ExecuteQuery($"EXEC SPA13_FS_DetalleCuentaAdicional_Nivel4 '{numeroMestitulo}', '{peridotitulo}', NULL, '{DATOSPUBLICOS.Objeto6}'");


            if (!oGrid.DataTable.IsEmpty)
            {
                ConfigureGridColumns7(oGrid);
                AdjustGridFinalSettings7(oGrid);
                AjustarTamanioGrilla7(oForm, "OG_F07");
            }
            else
            {
                oGrid.DataTable.Clear();
                return;
            }
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
        }

        void AjustarTamanioGrilla7(SAPbouiCOM.Form form, string gridItemUniqueId)
        {
            // Define el alto de una fila en píxeles (esto depende del tema o la configuración de UI)
            const int altoFila = 20;

            // Define los límites de filas para ajustar el tamaño
            const int filasMinimas = 5;
            const int filasMaximas = 20;

            // Obtener el Item que contiene la grilla usando su UniqueID
            SAPbouiCOM.Item gridItem = form.Items.Item(gridItemUniqueId);
            SAPbouiCOM.Grid grid = (SAPbouiCOM.Grid)gridItem.Specific;

            // Obtener la cantidad actual de filas en la grilla
            int cantidadFilas = grid.Rows.Count;

            // Limitar la cantidad de filas para el ajuste
            if (cantidadFilas < filasMinimas)
            {
                cantidadFilas = filasMinimas;
            }
            else if (cantidadFilas > filasMaximas)
            {
                cantidadFilas = filasMaximas;
            }

            // Calcular la nueva altura de la grilla basado en el número de filas
            int nuevaAlturaGrilla = cantidadFilas * altoFila;

            // Ajustar la altura del Item que contiene la grilla
            gridItem.Height = nuevaAlturaGrilla
                + V;

            // Ajustar la altura del formulario proporcionalmente
            form.Height = nuevaAlturaGrilla + 250;

            SAPbouiCOM.Item buttonItem = form.Items.Item("BTF07_0");

            // Ajustar la posición del botón debajo de la grilla
            buttonItem.Top = gridItem.Top + gridItem.Height + 5;  // Añadir un margen de 5 píxeles debajo de la grilla

            // Ajustar la anchura del botón si es necesario (opcional)
        //    buttonItem.Width = gridItem.Width;

            // Ajusta el tamaño del formulario según el espacio requerido
        }

        void UpdateStaticText7(SAPbouiCOM.Form form, string itemId, string caption)
        {
            var item = form.Items.Item(itemId);
            var staticText = (SAPbouiCOM.StaticText)item.Specific;
            staticText.Caption = caption;
        }

        void ConfigureGridColumns7(SAPbouiCOM.Grid grid)
        {
            ApplyColumnSettings7(grid);
        }

        void AdjustGridFinalSettings7(SAPbouiCOM.Grid grid)
        {
            int lastColumnIndex = grid.Columns.Count - 1;  // Obtener el índice de la última columna
            int currentIndex = 0;  // Variable para llevar la cuenta del índice actual en el foreach
            int Amarillo = 10092543;  // Código de color amarillo en formato ARGB

            foreach (SAPbouiCOM.GridColumn col in grid.Columns)
            {
                var ediColGrid = (SAPbouiCOM.EditTextColumn)col;

                // Aplicar la sumatoria sólo a la última columna
                ediColGrid.ColumnSetting.SumType = (currentIndex == lastColumnIndex) ? SAPbouiCOM.BoColumnSumType.bst_Auto : SAPbouiCOM.BoColumnSumType.bst_None;

                currentIndex++;  // Incrementar el índice en cada iteración
            }

            // Configurar el color de fondo de la última columna en todas las filas
            for (int row = 0; row < grid.Rows.Count; row++)
            {
                grid.CommonSetting.SetCellBackColor(row + 1, lastColumnIndex + 1, Amarillo);  // Asegurarse de que el índice está correcto
            }

            grid.CommonSetting.SeparateLine(4, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
            grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

        }


        void ApplyColumnSettings7(SAPbouiCOM.Grid grid)
        {
            // Definir colores de fondo
            int azulColor = 0xFFCC50;
            int naranjoColor = 0x2196F3;

            // Configuración de columnas y filas
            int totalColumns = grid.Columns.Count;
            for (int rowIndex = 0; rowIndex < grid.Rows.Count; rowIndex++)
            {
                // Decide el color de fondo para la fila (alternando colores)
                int rowBackColor = (rowIndex % 2 == 0) ? whiteColor : azulColor;

                // Itera sobre todas las columnas en una única pasada
                for (int colIndex = 0; colIndex < totalColumns; colIndex++)
                {
                    SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(colIndex);

                    // Configuración de columnas
                    ediColGrid.TitleObject.Sortable = true;
                    ediColGrid.RightJustified = (colIndex >= 4);  // Justifica a la derecha desde la cuarta columna

                    // Ajuste de anchos según la cantidad de columnas
                    switch (totalColumns)
                    {
                        case 2:
                            ediColGrid.Width = (colIndex == 0) ? 412 : 170;  // Anchos para dos columnas
                            break;
                        case 3:
                            ediColGrid.Width = (colIndex == 1) ? 200 : 170;  // Ancho de la segunda columna
                            break;
                        case 4:
                        case 8:
                            ediColGrid.Width = (colIndex == totalColumns - 1) ? 320 : 120;  // Ajustar ancho para última columna
                            break;
                    }

                    // Aplicar color de fondo a la celda de la fila actual
                    grid.CommonSetting.SetCellBackColor(rowIndex + 1, colIndex + 1, rowBackColor);
                }
            }

        }
    }
    /*
    private void VISUALIZARTABLARESUMENDETALLEFLUJOXCUENTA()
    {
        try
        {
            oForm.Freeze(true);
            (string peridotitulo, int numeroMestitulo) = Calculomesperiodo(DATOSPUBLICOS.TituloGrilla, DATOSPUBLICOS.NOMBREMES, DATOSPUBLICOS.PERIODO);
            UpdateStaticText6(oForm, "ST_06_AA", peridotitulo);
            UpdateStaticText6(oForm, "ST_06_CC", DATOSPUBLICOS.Cuentas);
            UpdateStaticText6(oForm, "ST_06_NC", DATOSPUBLICOS.NombreCuenta);
            UpdateStaticText6(oForm, "ST_06_MD", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
            UpdateStaticText6(oForm, "ST_06_VC", DATOSPUBLICOS.tipocambio);
            UpdateStaticText6(oForm, "ST_06_PP", DATOSPUBLICOS.TituloGrilla);
            if (DATOSPUBLICOS.Cuentas != "411101")
            {
                // Configuración y consulta de la grilla
                SAPbouiCOM.Item oGridItem = oForm.Items.Item("OG_F06");
                oGridItem.Enabled = false;
                SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oGridItem.Specific;
                oGrid.DataTable.ExecuteQuery($"EXEC SPA13_FS_DetalleCuentaAdicional_Nivel3 '{numeroMestitulo}', '{peridotitulo}', '{DATOSPUBLICOS.TituloGrilla5}'");

                if (!oGrid.DataTable.IsEmpty)
                {
                    ConfigureGridColumns6(oGrid);
                    AdjustGridFinalSettings6(oGrid);
                    AjustarTamanioGrilla6(oForm, "OG_F06");
                }
                else
                {
                    oGrid.DataTable.Clear();
                    return;
                }
            }
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
        }

        void AjustarTamanioGrilla6(SAPbouiCOM.Form form, string gridItemUniqueId)
        {
            // Define el alto de una fila en píxeles (esto depende del tema o la configuración de UI)
            const int altoFila = 20;

            // Define los límites de filas para ajustar el tamaño
            const int filasMinimas = 5;
            const int filasMaximas = 20;

            // Obtener el Item que contiene la grilla usando su UniqueID
            SAPbouiCOM.Item gridItem = form.Items.Item(gridItemUniqueId);
            SAPbouiCOM.Grid grid = (SAPbouiCOM.Grid)gridItem.Specific;

            // Obtener la cantidad actual de filas en la grilla
            int cantidadFilas = grid.Rows.Count;

            // Limitar la cantidad de filas para el ajuste
            if (cantidadFilas < filasMinimas)
            {
                cantidadFilas = filasMinimas;
            }
            else if (cantidadFilas > filasMaximas)
            {
                cantidadFilas = filasMaximas;
            }

            // Calcular la nueva altura de la grilla basado en el número de filas
            int nuevaAlturaGrilla = cantidadFilas * altoFila;

            // Ajustar la altura del Item que contiene la grilla
            gridItem.Height = nuevaAlturaGrilla
                + V;

            // Ajustar la altura del formulario proporcionalmente
            form.Height = nuevaAlturaGrilla + 250;  // Ajusta el tamaño del formulario según el espacio requerido
        }

        void UpdateStaticText6(SAPbouiCOM.Form form, string itemId, string caption)
        {
            var item = form.Items.Item(itemId);
            var staticText = (SAPbouiCOM.StaticText)item.Specific;
            staticText.Caption = caption;
        }

        void ConfigureGridColumns6(SAPbouiCOM.Grid grid)
        {
            ApplyColumnSettings6(grid);
        }

        void AdjustGridFinalSettings6(SAPbouiCOM.Grid grid)
        {
            int lastColumnIndex = grid.Columns.Count - 1;  // Obtener el índice de la última columna
            int currentIndex = 0;  // Variable para llevar la cuenta del índice actual en el foreach
            int Amarillo = 10092543;  // Código de color amarillo en formato ARGB

            // Configurar la sumatoria y los colores de las columnas
            foreach (SAPbouiCOM.GridColumn col in grid.Columns)
            {
                var ediColGrid = (SAPbouiCOM.EditTextColumn)col;

                // Aplicar la sumatoria sólo a la última columna
                if (currentIndex == lastColumnIndex)
                {
                    ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                }
                else
                {
                    ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_None;
                }

                currentIndex++;  // Incrementar el índice en cada iteración
            }

            // Configurar el color de fondo de la última columna en todas las filas
            for (int row = 0; row < grid.Rows.Count; row++)
            {
                grid.CommonSetting.SetCellBackColor(row + 1, lastColumnIndex + 1, Amarillo);  // Asegúrate de que las filas y columnas se cuenten correctamente
            }

            grid.CommonSetting.SeparateLine(4, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
            grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

        }


        void ApplyColumnSettings6(SAPbouiCOM.Grid grid)
        {
            // Configuración de columnas
            for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
            {
                SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(colIndex);

                // Configuración de propiedades para cada columna
                ediColGrid.TitleObject.Sortable = true;
                ediColGrid.RightJustified = (colIndex >= 2); // Justifica a la derecha desde la tercera columna

                // Ajustes específicos de ancho según la cantidad de columnas
                switch (grid.Columns.Count)
                {
                    case 2:
                        ediColGrid.Width = colIndex == 0 ? 412 : 170;  // Anchos específicos para dos columnas
                        break;
                    case 3:
                        ediColGrid.Width = colIndex == 0 ? 100 : colIndex == 1 ? 200 : ediColGrid.Width;
                        break;
                    case 4:
                    case 8:
                        ediColGrid.Width = colIndex == grid.Columns.Count - 1 ? 320 : 120;  // Ajustar ancho para la última columna
                        break;
                }
            }

            // Colores para filas pares e impares
            int naranjoColor = 0x2196F3;  // Color naranjo
            int azulColor = 0xFFCC50;  // Color azul
            // Aplicar color de fondo a todas las filas
            for (int rowIndex = 0; rowIndex < grid.Rows.Count; rowIndex++)
            {
                // Decide el color de fondo para la fila
                int rowBackColor = (rowIndex % 2 == 0) ? azulColor : whiteColor;

                // Itera sobre todas las columnas de la fila para aplicar el color de fondo
                for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
                {
                    grid.CommonSetting.SetCellBackColor(rowIndex + 1, colIndex + 1, rowBackColor);
                }
            }


        }
    }


    */
    private void VISUALIZARTABLADETALLEFLUJOXCUENTA()
    {
        try
        {
            oForm.Freeze(true);
            // Configura etiquetas estáticas basadas en condiciones y datos globales
          
            (string peridotitulo, int numeroMestitulo) = Calculomesperiodo(DATOSPUBLICOS.TituloGrilla, DATOSPUBLICOS.NOMBREMES, DATOSPUBLICOS.PERIODO);

            UpdateStaticText5(oForm, "ST_05_AA", peridotitulo);
            UpdateStaticText5(oForm, "ST_05_CC", DATOSPUBLICOS.Cuentas);
            UpdateStaticText5(oForm, "ST_05_NC", DATOSPUBLICOS.NombreCuenta);
            UpdateStaticText5(oForm, "ST_05_MD", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
            UpdateStaticText5(oForm, "ST_05_VC", DATOSPUBLICOS.tipocambio);
            UpdateStaticText5(oForm, "ST_05_PP", DATOSPUBLICOS.TituloGrilla);

            // Configuración y consulta de la grilla
            SAPbouiCOM.Item oGridItem = oForm.Items.Item("OG_F05");
            oGridItem.Enabled = false;
            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oGridItem.Specific;
            oGrid.DataTable.ExecuteQuery($"EXEC SPA13_FS_DetalleCuentaAdicional '{DATOSPUBLICOS.TituloGrilla}', '{DATOSPUBLICOS.Grupocuentas}'");

            // Ajuste del ancho de la grilla para cuentas específicas
            if (DATOSPUBLICOS.NombreCuenta == "PROV. EXTRANJEROS - MERCADERIAS")
            {
                oGridItem.Width = 1310;
            }

            if (DATOSPUBLICOS.NombreCuenta == "VENTAS NACIONALES")
            {
                oForm.Width = 720;
                oGridItem.Width = 630;
            }
            // Configuración del estilo y propiedades de las columnas de la grilla
            // Ajustar suma y estilos finales si la grilla no está vacía
            if (!oGrid.DataTable.IsEmpty)
            {
                ConfigureGridColumns5(oGrid);
                AdjustGridFinalSettings5(oGrid);
                AjustarTamanioGrilla(oForm, "OG_F05");
            }
            else
            {
                oGrid.DataTable.Clear();
                return;
            }
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
        }

        void UpdateStaticText5(SAPbouiCOM.Form form, string itemId, string caption)
        {
            var item = form.Items.Item(itemId);
            var staticText = (SAPbouiCOM.StaticText)item.Specific;
            staticText.Caption = caption;
        }

        void ConfigureGridColumns5(SAPbouiCOM.Grid grid)
        {
                ApplyColumnSettings5(grid);
        }

        void AdjustGridFinalSettings5(SAPbouiCOM.Grid grid)
        {
            if (DATOSPUBLICOS.NombreCuenta == "VENTAS NACIONALES")
            {
                // Aplicar configuración de suma y líneas separadoras
                int lastColumnIndex = grid.Columns.Count - 1;  // Índice de la última columna

                for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
                {
                    var ediColGrid = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(colIndex);

                    // Solo aplicar la sumatoria en la última columna
                    if (colIndex == lastColumnIndex)
                    {
                        ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                    }
                    else
                    {
                        ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_None;  // Asegurarse de no aplicar sumatoria en otras columnas
                    }
                }

                // Configuración adicional para la grilla
                grid.CommonSetting.SeparateLine(4, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

                int Amarillo = 10092543;
                for (int row = 0; row < grid.Rows.Count; row++)
                {
                    grid.CommonSetting.SetCellBackColor(row + 1, lastColumnIndex + 1, Amarillo);  //
                    SAPbouiCOM.EditTextColumn lastColumn = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(lastColumnIndex);
                    lastColumn.RightJustified = true; //  SAPbouiCOM.EditTextColumn lastColumn = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(lastColumnIndex);
                }


            }
            else
            {
                int lastColumnIndex = grid.Columns.Count - 1;  // Índice de la última columna
                for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
                {
                    var ediColGrid = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(colIndex);
                    // Justificar la última columna a la derecha
                    if (colIndex == lastColumnIndex)
                    {
                        ediColGrid.RightJustified = false;
                    }
                    else
                    {
                        // Justificar todas las demás columnas a la izquierda
                        ediColGrid.RightJustified = true;  // Asegurarse de que las columnas no están justificadas a la derecha
                    }
                    // No aplicar sumatorias en este caso
                    ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_None;
                }
            }
        }


        void ApplyColumnSettings5(SAPbouiCOM.Grid grid)
        {
            for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
            {
                SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(colIndex);
                ediColGrid.TitleObject.Sortable = true;
                ediColGrid.RightJustified = (colIndex >=8); // Justifica a la derecha todas excepto la primera columna

              

                // Ajustes específicos de ancho de columna si necesarios
                switch (grid.Columns.Count)
                {
                    case 2:
                        ediColGrid.Width = colIndex == 0 ? 412 : 170;  // Anchos específicos para dos columnas
                        break;
                    case 3:
                        ediColGrid.Width = colIndex == 1 ? 200 : 170;  // Ancho para la segunda columna en un grid de tres columnas
                        break;
                    case 4:
                    case 7:
                      ediColGrid.Width = colIndex == grid.Columns.Count - 1 ? 320 : 150;  // Ajustar ancho para última columna
                        break;
                }
            }

            int naranjoColor = 0x2196F3;  // Color naranjo
            int azulColor = 0xFFCC50;  // Color azul
            // Aplicar color de fondo a todas las filas
            for (int rowIndex = 0; rowIndex < grid.Rows.Count; rowIndex++)
            {
                // Decide el color de fondo para la fila
                int rowBackColor = (rowIndex % 2 == 0) ? azulColor : whiteColor;

                // Itera sobre todas las columnas de la fila para aplicar el color de fondo
                for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
                {
                    grid.CommonSetting.SetCellBackColor(rowIndex + 1, colIndex + 1, rowBackColor);
                }
            }
        }
    }

    


    private void AjustarTamanioGrilla(SAPbouiCOM.Form form, string gridItemUniqueId)
    {
        // Define el alto de una fila en píxeles (esto depende del tema o la configuración de UI)
        const int altoFila = 20;

        // Define los límites de filas para ajustar el tamaño
        const int filasMinimas = 5;
        const int filasMaximas = 20;

        // Obtener el Item que contiene la grilla usando su UniqueID
        SAPbouiCOM.Item gridItem = form.Items.Item(gridItemUniqueId);
        SAPbouiCOM.Grid grid = (SAPbouiCOM.Grid)gridItem.Specific;

        // Obtener la cantidad actual de filas en la grilla
        int cantidadFilas = grid.Rows.Count;

        // Limitar la cantidad de filas para el ajuste
        if (cantidadFilas < filasMinimas)
        {
            cantidadFilas = filasMinimas;
        }
        else if (cantidadFilas > filasMaximas)
        {
            cantidadFilas = filasMaximas;
        }

        // Calcular la nueva altura de la grilla basado en el número de filas
        int nuevaAlturaGrilla = cantidadFilas * altoFila;

        // Ajustar la altura del Item que contiene la grilla
        gridItem.Height = nuevaAlturaGrilla
            + V;

        // Ajustar la altura del formulario proporcionalmente
        form.Height = nuevaAlturaGrilla + 250;  // Ajusta el tamaño del formulario según el espacio requerido
    }





    private void VISUALIZARTABLADETALLEFLUJO()
    {
        try
        {
            oForm.Freeze(true);

            // Actualizar el título del formulario con información adicional
            oForm.Title += "                 " + DATOSPUBLICOS.Grupocuentas;

            // Actualizar varios StaticTexts basados en variables globales
            UpdateStaticText(oForm, "TXTDINNER", DATOSPUBLICOS.Dolar == "SI" ? "US$" : "$");
            UpdateStaticText(oForm, "TXTTIPOC", DATOSPUBLICOS.tipocambio);
            UpdateStaticText(oForm, "TXTMES", DATOSPUBLICOS.TituloGrilla);

            // Configuración del Grid
            oItem = oForm.Items.Item("GDFM");
            oItem.Enabled = false;
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.ExecuteQuery($"EXEC SPA13_FS_DetalleCuenta '{DATOSPUBLICOS.TituloGrilla}', '{DATOSPUBLICOS.Grupocuentas}'");

            if (!oGrid.DataTable.IsEmpty)
            {
                ConfigureGridColumns(oGrid);
                AdjustGridFinalSettings(oGrid);
                AjustarTamanioGrilla(oForm, "GDFM");
                AnchoColumna(oForm, "GDFM");
            }
            else
            {
                oGrid.DataTable.Clear();
                return;
            }

            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
        }

        void AnchoColumna(SAPbouiCOM.Form form, string gridItemUniqueId)
        {
            SAPbouiCOM.Grid grid = (SAPbouiCOM.Grid)form.Items.Item(gridItemUniqueId).Specific;
            // Almacenar la suma total de los anchos de las columnas
            int totalColumnWidths = 0;
            int gridWidth = form.Items.Item(gridItemUniqueId).Width; // Obtener el ancho total de la grilla

            // Primero, calcular el ancho total de todas las columnas basado en el contenido
            for (int columnIndex = 0; columnIndex < grid.Columns.Count; columnIndex++)
            {
                SAPbouiCOM.GridColumn col = grid.Columns.Item(columnIndex);
                int maxWidth = 0;

                // Recorre todas las filas de la grilla para encontrar el contenido más largo
                for (int row = 0; row < grid.Rows.Count; row++)
                {
                    string cellValue = grid.DataTable.GetValue(columnIndex, row).ToString();

                    // Obtener el largo del texto en la celda
                    int cellLength = cellValue.Length;

                    // Actualizar maxWidth si el contenido de la celda actual es más largo
                    if (cellLength > maxWidth)
                    {
                        maxWidth = cellLength;
                    }
                }

                // Ajustar el ancho de la columna en función del contenido más largo
                int columnWidth = maxWidth * 7;  // Ajusta el factor de multiplicación según el tipo de fuente

                // Sumar el ancho calculado de la columna a la suma total
                totalColumnWidths += columnWidth+50;

                // Establecer el ancho de la columna directamente
                col.Width = columnWidth + 50;  // Aumenta el ancho de la columna para compensar espacios
            }

            // Si la suma de las columnas es mayor que el ancho de la grilla, ajustamos las columnas
            if (totalColumnWidths > gridWidth)
            {
                // Calcular el factor de ajuste
                double adjustmentFactor = (double)gridWidth / totalColumnWidths;

                // Ajustar el ancho de cada columna proporcionalmente
                for (int columnIndex = 0; columnIndex < grid.Columns.Count; columnIndex++)
                {
                    SAPbouiCOM.GridColumn col = grid.Columns.Item(columnIndex);
                    int adjustedWidth = (int)(col.Width * adjustmentFactor);  // Ajustar proporcionalmente
                    col.Width = adjustedWidth;
                }
            }
            else
            {
                form.Items.Item(gridItemUniqueId).Width = totalColumnWidths + 49;
            }
        }

        void AdjustGridFinalSettings(SAPbouiCOM.Grid grid)
        {

            int lastColumnIndex = grid.Columns.Count - 1;  // Obtener el índice de la última columna
            int currentIndex = 0;  // Variable para llevar la cuenta del índice actual en el foreach
            int Amarillo = 10092543;  // Código de color amarillo en formato ARGB

            foreach (SAPbouiCOM.GridColumn col in grid.Columns)
            {
                var ediColGrid = (SAPbouiCOM.EditTextColumn)col;
                bool isNumericColumn = true;  // Asumimos inicialmente que la columna es numérica

                // Recorre todas las filas de la columna actual para verificar si todos los valores son numéricos
                for (int row = 0; row < grid.Rows.Count; row++)
                {
                    string cellValue = grid.DataTable.GetValue(currentIndex, row).ToString();

                    // Verificar si el valor de la celda es numérico
                    if (!double.TryParse(cellValue, out _))
                    {
                        isNumericColumn = false;  // Si hay al menos un valor no numérico, no se considera una columna numérica
                        break;
                    }
                }

                // Si la columna es numérica, aplicar las siguientes configuraciones:
                if (isNumericColumn)
                {
                    ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;  // Activar la suma automática para columnas numéricas
                    ediColGrid.RightJustified = true;  // Justificar a la derecha si es numérica
                }
                else
                {
                    ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_None;  // No sumar si no es numérica
                }

                currentIndex++;  // Incrementar el índice en cada iteración
            }

            // Configurar el color de fondo de la última columna en todas las filas
            for (int row = 0; row < grid.Rows.Count; row++)
            {
                grid.CommonSetting.SetCellBackColor(row + 1, lastColumnIndex + 1, Amarillo);  // Asegurarse de que el índice está correcto
            }

            // Configurar línea separadora y modo de selección
            grid.CommonSetting.SeparateLine(4, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
            grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

            /*
            int lastColumnIndex = grid.Columns.Count - 1;  // Obtener el índice de la última columna
            int currentIndex = 0;  // Variable para llevar la cuenta del índice actual en el foreach
            int Amarillo = 10092543;  // Código de color amarillo en formato ARGB

            foreach (SAPbouiCOM.GridColumn col in grid.Columns)
            {
                var ediColGrid = (SAPbouiCOM.EditTextColumn)col;

                // Aplicar la sumatoria sólo a la última columna
                ediColGrid.ColumnSetting.SumType = (currentIndex == lastColumnIndex) ? SAPbouiCOM.BoColumnSumType.bst_Auto : SAPbouiCOM.BoColumnSumType.bst_None;

                if (currentIndex == lastColumnIndex)
                {
                    ediColGrid.RightJustified = true;  // Justificar a la derecha
                }
                currentIndex++;  // Incrementar el índice en cada iteración
            }

            // Configurar el color de fondo de la última columna en todas las filas
            for (int row = 0; row < grid.Rows.Count; row++)
            {
                grid.CommonSetting.SetCellBackColor(row + 1, lastColumnIndex + 1, Amarillo);  // Asegurarse de que el índice está correcto
            }

            grid.CommonSetting.SeparateLine(4, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
            grid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;

            */
        }

        void UpdateStaticText(SAPbouiCOM.Form form, string itemId, string caption)
        {
            SAPbouiCOM.Item item = form.Items.Item(itemId);
            SAPbouiCOM.StaticText staticText = (SAPbouiCOM.StaticText)(item.Specific);
            staticText.Caption = caption;
        }

        void ConfigureGridColumns(SAPbouiCOM.Grid grid)
        {
            int lastColumnIndex = grid.Columns.Count;
            for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
            {
                SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)grid.Columns.Item(colIndex);
                ediColGrid.TitleObject.Sortable = true;
                // Ajustes específicos de ancho de columna si necesarios
                switch (grid.Columns.Count)
                {
                    case 2:
                        ediColGrid.Width = colIndex == 0 ? 412 : 170;  // Anchos específicos para dos columnas
                        break;
                    case 3:
                        // Ajustar los anchos de las tres columnas
                        if (colIndex == 0)
                        {
                            ediColGrid.Width = 180;  // Primera columna
                        }
                        else if (colIndex == 1)
                        {
                            ediColGrid.Width = 250;  // Segunda columna
                        }
                        else
                        {
                           ediColGrid.Width = 150;  // La tercera columna ocupa el resto del espacio
                        }
                        break; // Ancho para la segunda columna en un grid de tres columnas
                       
                    case 4:
                    case 7:
                        ediColGrid.Width = colIndex == grid.Columns.Count - 1 ? 320 : 150;  // Ajustar ancho para última columna
                        break;
                }
            }
           

            int naranjoColor = 0x2196F3;  // Color naranjo
            int azulColor = 0xFFCC50;  // Color azul
            // Aplicar color de fondo a todas las filas
            for (int rowIndex = 0; rowIndex < grid.Rows.Count; rowIndex++)
            {
                // Decide el color de fondo para la fila
                int rowBackColor = (rowIndex % 2 == 0) ? azulColor : whiteColor;

                // Itera sobre todas las columnas de la fila para aplicar el color de fondo
                for (int colIndex = 0; colIndex < grid.Columns.Count; colIndex++)
                {
                    grid.CommonSetting.SetCellBackColor(rowIndex + 1, colIndex + 1, rowBackColor);
                   
                }
            }
        }
    }


    private static bool ValidateMandatoryFields(SAPbouiCOM.Form oForm)
    {
        string[] mandatoryFields = [
        "Item3_14", "Item3_9", "Item3_10", "Item3_11", "Item3_12",
        "Item3_1", "Item3_2", "Item3_3", "Item3_4", "Item3_5",
        "Item3_6", "Item3_7", "Item3_8"
                                        ];

        // Verifica si alguno de los campos está vacío o nulo
        foreach (var fieldName in mandatoryFields)
        {
            try
            {
                string dataSourceId = $"UD_3_{(string)typeof(FormDesign).GetField(fieldName).GetValue(null)}";
                if (string.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item(dataSourceId).ValueEx))
                {
                    Console.WriteLine($"El campo {fieldName} está vacío o nulo.");
                    return false;  // Retorna falso tan pronto como encuentra un campo no válido
                }
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                Console.WriteLine($"Error con el campo {fieldName}: {ex.Message}");
                return false; // Retorna falso si hay una excepción al acceder a un campo
            }
        }

        return true; // Todos los campos son válidos
    }


    private void VISUALIZARTABLAPROMEDIO()
    {
        /*   try
             {
                 oForm.Freeze(true);
                 oItem = oForm.Items.Item("GTAPRO");
                 oItem.Enabled = false;
                 oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                 oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_VisualizaTablaPromedioReal;");

                 if (oGrid.Columns.Count > 0)
                 {
                     // Configura las propiedades comunes de las columnas mediante un bucle
                     for (int i = 0; i < 4; i++)
                     {
                         SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(i));
                         ediColGrid.RightJustified = true;
                         ediColGrid.TitleObject.Sortable = true;

                         // Configuración específica para columnas con sumas
                         if (i >= 2) // Asumiendo que solo las columnas 2 y 3 tienen sumas
                         {
                             ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                             oGrid.CommonSetting.SeparateLine(4, i, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                         }
                     }
                     oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                 }
             }
             catch (Exception ex)
             {
                 SBO_Application.StatusBar.SetText("Error procesando la grilla: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
             }
             finally
             {
                 oForm.Freeze(false);
             }
        */

        try
        {
            oForm.Freeze(true);

            oItem = oForm.Items.Item("GTAPRO");
            oItem.Enabled = false;

            oGrid = (SAPbouiCOM.Grid)oItem.Specific;
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_VisualizaTablaPromedioReal;");

            int columnCount = oGrid.Columns.Count;
            if (columnCount > 0)
            {
                // Configura las propiedades comunes de las columnas mediante un bucle
                for (int i = 0; i < Math.Min(columnCount, 4); i++)
                {
                    if (oGrid.Columns.Item(i) is SAPbouiCOM.EditTextColumn ediColGrid)
                    {
                        ediColGrid.RightJustified = true;
                        ediColGrid.TitleObject.Sortable = true;

                        // Configuración específica para columnas con sumas
                        if (i >= 2) // Asumiendo que solo las columnas 2 y 3 tienen sumas
                        {
                            ediColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                            oGrid.CommonSetting.SeparateLine(4, i, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
                        }
                    }
                }

                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            }
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText($"Error procesando la grilla: {ex.Message}\n{ex.StackTrace}",
                SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
        }

    }


    private void PARAMETRODERECAUDACIONHISTORICO()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("GCAMBIO").Enabled = false;
            oItem = oForm.Items.Item("GCAMBIO");
            oGrid = (SAPbouiCOM.Grid)(oItem.Specific);
            // Ejecutar la consulta para cargar datos en el Grid
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_ParametroRecaudacionHistoria");

            // Verificar si el Grid tiene columnas y filas para proceder con la configuración
            if (oGrid.Columns.Count > 0 && oGrid.Rows.Count > 0)
            {
                // Configuración de las columnas
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                for (int i = 0; i < 3; i++) // Asumiendo que quieres configurar las primeras tres columnas
                {
                    oGrid.Columns.Item(i).RightJustified = false;
                    SAPbouiCOM.EditTextColumn ediColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(i));
                    ediColGrid.TitleObject.Sortable = true;
                }

                // Seleccionar la primera fila del Grid si hay datos
                oGrid.Rows.SelectedRows.Add(0);
                object dataValue = oGrid.DataTable.GetValue(0, 0);
                string selectedData = dataValue != null ? Convert.ToString(dataValue) : string.Empty;
                UPDATDATEGCAMBIO(selectedData);
            }
            else
            {
                SBO_Application.StatusBar.SetText("No hay datos disponibles para mostrar en la grilla.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        catch (Exception ex)
        { oForm.Freeze(false);
            SBO_Application.StatusBar.SetText("Error procesando la grilla: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
        }
    }



    private void PARAMETRODERECAUDACIONBLOQUEAR()
    {
        oCompService = oCompany.GetCompanyService();
        try
        {
            oCompany.StartTransaction();
            oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PREC001");
            oGenralParameter = (SAPbobsCOM.GeneralDataParams)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
            oGenralParameter.SetProperty("DocEntry", DATOSPUBLICOS.DOCENTRY);
            oDocGeneralData = oDocGeneralService.GetByParams(oGenralParameter);
            oDocGeneralData.SetProperty("U_ACTIVO", "N");
            oDocGeneralService.Update(oDocGeneralData);
            if (oCompany.InTransaction)
            {
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                try
                {
                    if (oDocGeneralData != null) //Liberamos el Recordset haya habido o no excepción
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralData);
                    }

                    if (oDocGeneralService != null) //Liberamos el Recordset haya habido o no excepción
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralService);
                    }

                    if (oDocLinesCollection != null) //Liberamos el Recordset haya habido o no excepción
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLinesCollection);
                    }

                    if (oDocLineGeneralData != null) //Liberamos el Recordset haya habido o no excepción
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLineGeneralData);
                    }

                    oDocGeneralData = null;
                    oDocGeneralService = null;
                    oDocLinesCollection = null;
                    oDocLineGeneralData = null;
                }
                catch { }
            }
        }

        catch (Exception ex)
        {
            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
            try
            {
                if (oDocGeneralData != null) //Liberamos el Recordset haya habido o no excepción
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralData);
                }

                if (oDocGeneralService != null) //Liberamos el Recordset haya habido o no excepción
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralService);
                }

                if (oDocLinesCollection != null) //Liberamos el Recordset haya habido o no excepción
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLinesCollection);
                }

                if (oDocLineGeneralData != null) //Liberamos el Recordset haya habido o no excepción
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLineGeneralData);
                }

                oDocGeneralData = null;
                oDocGeneralService = null;
                oDocLinesCollection = null;
                oDocLineGeneralData = null;
            }
            catch { }
            MessageBox.Show(ex.ToString());
        }

    }





    private void NEWPERIODOCONFIGURACIONPREDICTOR()
    {
        AsignarRecordset();
        SQL = "EXEC SPA13_FS_CrearDatosFlujoSistemico; ";
        rss.DoQuery(SQL);
        if (!rss.EoF)
        {
            if (Convert.ToString(rss.Fields.Item("ACCION").Value) == "GENERAR")
            {

                NUEWPERIODOPARAMETROS();
            }

        }

        CerrarRecordSet();
    }

    private void CONFIGURACIONPREDICTOR()
    {
        AsignarRecordset();
        SQL = "EXEC SPA13_FS_ConfigPredictor; ";
        rss.DoQuery(SQL);
        if (!rss.EoF)
        {
            oForm.DataSources.UserDataSources.Item("TXTMES").Value = Convert.ToString(rss.Fields.Item("MES").Value);
            DATOSPUBLICOS.NOMBREMES = Convert.ToString(rss.Fields.Item("MES").Value);
            oForm.DataSources.UserDataSources.Item("TXTTC").Value = Convert.ToString(rss.Fields.Item("TIPOCAMBIO").Value);
            oForm.DataSources.UserDataSources.Item("TXTYEAR").Value = Convert.ToString(rss.Fields.Item("PERIODO").Value);
            DATOSPUBLICOS.PERIODO =  Convert.ToString(rss.Fields.Item("PERIODO").Value);
            oForm.DataSources.UserDataSources.Item("TXTNIVEL").Value = Convert.ToString("1");


            DATOSPUBLICOS.tipocambio = oForm.DataSources.UserDataSources.Item("TXTTC").Value;


        }

        CerrarRecordSet();
    }

    private void PARAMETRODERECAUDACIONACTIVO()
    {
        DATOSPUBLICOS.DOCENTRY = null;
        DATOSPUBLICOS.MESES = null;
        if (DATOSPUBLICOS.procesoactivo)
        {
            AsignarRecordset();
            SQL = "EXEC SPA13_FS_ParametroRecaudacionActivo; ";
            rss.DoQuery(SQL);
            if (!rss.EoF)
            {
                DATOSPUBLICOS.DOCENTRY = Convert.ToString(rss.Fields.Item("DOCENTRY").Value);
                DATOSPUBLICOS.MESES = Convert.ToString(rss.Fields.Item("MESES").Value);

                //     
                rss.MoveNext();
            }
            else
            {
                DATOSPUBLICOS.MESES = "8";
                oForm.DataSources.UserDataSources.Item("TXTMP").Value = "8";
            }
            CerrarRecordSet();
        }
    }


    private void HandleComboSelect(SAPbouiCOM.Application SBO_Application, SAPbouiCOM.Form oForm,  string comboId)
    {
        try
        {
            oForm.Freeze(true);
            SAPbouiCOM.Item item = oForm.Items.Item(comboId);
            SAPbouiCOM.ComboBox comboBox = (SAPbouiCOM.ComboBox)item.Specific;
            string dataSourceId = $"UC_3_{(string)typeof(FormDesign).GetField(comboId).GetValue(null)}";
            string dataSourceValue = oForm.DataSources.UserDataSources.Item(dataSourceId).ValueEx;
            oForm.DataSources.UserDataSources.Item(dataSourceId).ValueEx = dataSourceValue;
            SBO_Application.StatusBar.SetText("Combo box selection: " + oForm.DataSources.UserDataSources.Item(dataSourceId).ValueEx, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText("Error handling combo box selection: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
            
        }
    }


    private void HandleChooseFromList(SAPbouiCOM.Application SBO_Application, SAPbouiCOM.Form oForm, ItemEvent pVal, string itemId)
    {
        if (!(pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST && pVal.ActionSuccess))
        {
            return;
        }

        SAPbouiCOM.IChooseFromListEvent oCFLEvent = (SAPbouiCOM.IChooseFromListEvent)pVal;

   
      //  SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item(oCFLEvent.ChooseFromListUID);
        if (oCFLEvent.BeforeAction == false)
        {



            try
            {
                oForm.Freeze(true);
                SAPbouiCOM.DataTable oDT = oCFLEvent.SelectedObjects;
                if (oDT != null)
                {
                    var AcctCode = oDT.GetValue("AcctCode", 0).ToString();
                    string dataSourceId = $"UD_3_{(string)typeof(FormDesign).GetField(itemId).GetValue(null)}";
                    oForm.DataSources.UserDataSources.Item(dataSourceId).ValueEx = AcctCode;
                    SBO_Application.StatusBar.SetText($"Seleccionada cuenta contable: {AcctCode}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
               //     RefreshChooseFromList(pVal);
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText("Error handling choose from list: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                oForm.Freeze(false);
            }
        }
        else
        {


        }

    }


    private void RefreshChooseFromList(SAPbouiCOM.ItemEvent pVal)
    {
        try
        {
            // Obtener el FormUID desde el evento pVal
            string formUID = pVal.FormUID;

            // Obtenemos el evento CFL
            SAPbouiCOM.ChooseFromListEvent oCFL = (SAPbouiCOM.ChooseFromListEvent)pVal;
            string cflId = oCFL.ChooseFromListUID;
            oForm = SBO_Application.Forms.Item(formUID);
            SAPbouiCOM.ChooseFromList oChooseFromList = oForm.ChooseFromLists.Item(cflId);

            // Configuramos las condiciones dependiendo del CFL ID
            switch (oChooseFromList.UniqueID)
            {
                case "CFL_3_1":
                    ApplyConditions(oChooseFromList, "1131", null, "Y");
                    break;

                case "CFL_3_2":
                    ApplyConditions(oChooseFromList, "4", "I", "Y");
                    break;

                case "CFL_3_3":
                    ApplyConditions(oChooseFromList, "1144", null, "Y");
                    break;

                case "CFL_3_4":
                    ApplyConditions(oChooseFromList, "2122", null, "Y");
                    break;

                case "CFL_3_5":
                    ApplyConditions(oChooseFromList, "2121", null, "Y");
                    break;

                case "CFL_3_6":
                    ApplyConditions(oChooseFromList, "1131", null, "Y");
                    break;

                case "CFL_3_7":
                    ApplyConditions(oChooseFromList, "1131", null, "Y");
                    break;

                case "CFL_3_8":
                    ApplyConditions(oChooseFromList, "1132", null, "Y");
                    break;

                default:
                    SBO_Application.MessageBox("ChooseFromList ID no reconocido.");
                    break;
            }
            oForm.Refresh();
        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox("Error en RefreshChooseFromList: " + ex.Message);
        }
    }

    // Método reutilizable para aplicar condiciones a ChooseFromList
    private void ApplyConditions(SAPbouiCOM.ChooseFromList oChooseFromList, string acctCode, string actType, string validFor)
    {
        try
        {
            // Creamos nuevas condiciones
            SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();

            // Condición para filtrar por el código de cuenta
            SAPbouiCOM.Condition oCondition = oConditions.Add();
            oCondition.Alias = "AcctCode";
            oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
            oCondition.CondVal = acctCode;
            oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;

            // Si se proporciona actType, agregamos la condición
            if (!string.IsNullOrEmpty(actType))
            {
                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ActType";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = actType;
                oCondition1.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;
            }

            // Condición para filtrar por "ValidFor"
            if (!string.IsNullOrEmpty(validFor))
            {
                SAPbouiCOM.Condition oCondition2 = oConditions.Add();
                oCondition2.Alias = "ValidFor";
                oCondition2.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition2.CondVal = validFor;
            }

            // Establecemos las condiciones
            oChooseFromList.SetConditions(oConditions);
           
        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox("Error al aplicar condiciones: " + ex.Message);
        }
    }



    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;


        try
        {
            _eventRouter?.HandleItemEvent(FormUID, ref pVal, out BubbleEvent);
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText(
                $"❌ Error en enrutamiento de evento: {ex.Message}",
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Error);
        }



  
  //      oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);


        if (!pVal.BeforeAction)
        {
            switch (pVal.EventType)
            {
                case BoEventTypes.et_COMBO_SELECT:
                    if (pVal.FormTypeEx == "FormP") // Asegúrate que el ID del formulario es correcto.
                    {
                        if (pVal.ItemUID == "Combo3_1" || pVal.ItemUID == "Combo3_2" ||
                            pVal.ItemUID == "Combo3_3" || pVal.ItemUID == "Combo3_4" ||
                            pVal.ItemUID == "Combo3_5" || pVal.ItemUID == "Combo3_6")
                        {
                            SAPbouiCOM.Form oForm = this.SBO_Application.Forms.Item(FormUID);
                            HandleComboSelect(this.SBO_Application, oForm, pVal.ItemUID);
                        }
                    }
                    break;

                case BoEventTypes.et_CHOOSE_FROM_LIST:
                    if (pVal.FormTypeEx == "FormP") // Asegúrate que el ID del formulario es correcto.
                    {
                        if (pVal.ItemUID == "Item3_1" || pVal.ItemUID == "Item3_2" ||
                            pVal.ItemUID == "Item3_3" || pVal.ItemUID == "Item3_4" ||
                            pVal.ItemUID == "Item3_5" || pVal.ItemUID == "Item3_6" ||
                            pVal.ItemUID == "Item3_7" || pVal.ItemUID == "Item3_8")
                        {
                            SAPbouiCOM.Form oForm = this.SBO_Application.Forms.Item(FormUID);
                            HandleChooseFromList(this.SBO_Application, oForm, pVal, pVal.ItemUID);
                        }
                    }
                    break;
            }
        }


        if (pVal.FormTypeEx != "Form10" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF10_1" || pVal.BeforeAction != false)
        {
        }
        else
        {
      /*      if (valoresModificados.Count == 0)
                return;

            GrabarGrillaOG_F10(valoresModificados, SBO_Application, oCompany);
            VerGrillaOG_F10(oForm, SBO_Application);
      */
        }



        if ((pVal.FormTypeEx == "FormP") && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST && pVal.BeforeAction)
        {
            SAPbouiCOM.ChooseFromListEvent oCFL = (SAPbouiCOM.ChooseFromListEvent)pVal;
            string cflId = oCFL.ChooseFromListUID;

            SAPbouiCOM.Form oForm = SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.ChooseFromList oChooseFromList = oForm.ChooseFromLists.Item(cflId);

            if (oChooseFromList.UniqueID == "CFL_3_1" && BChooseFromListCFL["CFL_3_1"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "1131"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_1"] = false;
            }

            if (oChooseFromList.UniqueID == "CFL_3_2" && BChooseFromListCFL["CFL_3_2"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "4"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;

                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ActType";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "I";

                oCondition1.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;

                SAPbouiCOM.Condition oCondition2 = oConditions.Add();
                oCondition2.Alias = "ValidFor";
                oCondition2.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition2.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_2"] = false;
            }


            if (oChooseFromList.UniqueID == "CFL_3_3" && BChooseFromListCFL["CFL_3_3"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "1144"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_3"] = false;
            }

            if (oChooseFromList.UniqueID == "CFL_3_4" && BChooseFromListCFL["CFL_3_4"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "2122"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_4"] = false;
            }

            if (oChooseFromList.UniqueID == "CFL_3_5" && BChooseFromListCFL["CFL_3_5"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "2121"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_5"] = false;
            }

            if (oChooseFromList.UniqueID == "CFL_3_6" && BChooseFromListCFL["CFL_3_6"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "1131"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_6"] = false;
            }


            if (oChooseFromList.UniqueID == "CFL_3_7" && BChooseFromListCFL["CFL_3_7"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "1131"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_7"] = false;
            }


            if (oChooseFromList.UniqueID == "CFL_3_8" && BChooseFromListCFL["CFL_3_8"])
            {
                SAPbouiCOM.Conditions oConditions = oChooseFromList.GetConditions();
                SAPbouiCOM.Condition oCondition = oConditions.Add();
                oCondition.Alias = "AcctCode";
                oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_START;
                oCondition.CondVal = "1132"; // Filtrar por cuentas que comienzan con 4

                oCondition.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                SAPbouiCOM.Condition oCondition1 = oConditions.Add();
                oCondition1.Alias = "ValidFor";
                oCondition1.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oCondition1.CondVal = "Y";

                oChooseFromList.SetConditions(oConditions);
                BChooseFromListCFL["CFL_3_8"] = false;
            }

        }







        /*
        if ((pVal.FormTypeEx == "Form09") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT) & (pVal.ItemUID == "CBXF916") & (pVal.Before_Action == false))
        {

            try
            {

                try
                {
                    // Acceder al formulario "FormP"
                    SAPbouiCOM.Form targetForm = SBO_Application.Forms.Item("FormP");

                    if (targetForm != null)
                    {
                        // Acceder a la grilla "GRDATOS" en el formulario "FormP"
                        Grid targetGrid = (Grid)targetForm.Items.Item("GRDATOS").Specific;

                        // Limpiar las filas de la grilla
                        targetGrid.DataTable.Rows.Clear();

                        // Refrescar la grilla después de limpiarla
                        targetForm.Items.Item("GRDATOS").Refresh();
                    }
                    else
                    {
                        // Mostrar un mensaje si no se encuentra el formulario "FormP"
                        SBO_Application.StatusBar.SetText("Formulario 'FormP' no encontrado.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
                catch (Exception ex)
                {
                    // Manejar cualquier error
                    SBO_Application.StatusBar.SetText("Error: " + ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }


                SAPbouiCOM.ComboBox comboBox = (SAPbouiCOM.ComboBox)oForm.Items.Item(pVal.ItemUID).Specific;

                string selectedValue = comboBox.Selected.Value;
                string keydata = null;
                // Lógica basada en el valor seleccionado
                SAPbouiCOM.Grid grid = (SAPbouiCOM.Grid)oForm.Items.Item("G_DFF9").Specific;

                // Asegúrate de que el DataTable del Grid tiene datos
                if (grid.DataTable.Rows.Count > 0)
                {
                    // Obtener el valor de la primera fila y primera columna
                    keydata = grid.DataTable.GetValue(0, 0).ToString(); // 0, 0 indica la primera columna de la primera fila

                    // Mostrar el valor en la barra de estado de SAP
                }
                else
                {
                    SBO_Application.StatusBar.SetText("La grilla esta vacia", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }
                UserTable oUserTable = oCompany.UserTables.Item("ZDISDEUCA");

                if (oUserTable.GetByKey(keydata))
                {
                    // Modificar el campo deseado
                    oUserTable.UserFields.Fields.Item("U_APLICAR").Value = selectedValue;

                    // Actualizar el registro en la base de datos
                    int updateResult = oUserTable.Update();
                    if (updateResult == 0)
                    {
                        // Mostrar mensaje de éxito
                        string message = selectedValue == "N" ? "Se desactivó la distribución de deuda"
                                                        : selectedValue == "S" ? "Se activó la distribución de deuda"
                                                        : "Se actualizó el dato a: " + selectedValue;  // Para otros valores inesperados

                        // Mostrar el mensaje en la barra de estado
                        SBO_Application.StatusBar.SetText(message + " del registro activo N°" + keydata, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                    }
                    else
                    {
                        // Mostrar mensaje de error
                        Console.WriteLine("Error updating record: " + oCompany.GetLastErrorDescription());
                    }
                }

                if (oUserTable != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserTable);
                    oUserTable = null;
                }
                GC.Collect();  // Optional: Force .NET garbage collection
                GC.WaitForPendingFinalizers(); // Wait for the release of COM objects

            }
            catch (Exception ex)
            {
                this.SBO_Application.StatusBar.SetText("Error handling combo box selection: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }
        */


        if (pVal.FormUID == "Form12" && pVal.ItemUID == "OG_F12" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN && pVal.BeforeAction == false)
        {
            try
            {
                oForm.Freeze(true);

                if (pVal.ColUID == "Valor" && (pVal.CharPressed == 9 || pVal.CharPressed == 13))  // Tab = 9, Enter = 13
                {
                    // Reasignar el foco a la misma columna
                    try
                    {
                        SAPbouiCOM.Form oForm = SBO_Application.Forms.Item(FormUID);
                        SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oForm.Items.Item("OG_F12").Specific;
                        oGrid.Rows.SelectedRows.Add(pVal.Row);
                        oGrid.Columns.Item(pVal.ColUID).Click(pVal.Row, false);
                    }
                    catch (Exception ex)
                    {
                        SBO_Application.StatusBar.SetText($"Error al manejar el foco: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText($"Error al manejar el foco: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
            finally
            { oForm.Freeze(false); }
        }


        if (pVal.FormUID == "Form12" && pVal.ItemUID == "OG_F12" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_LOST_FOCUS && pVal.BeforeAction == false)
        {
            try
            {
                oForm.Freeze(true);

                // Verificar si estamos en la columna específica (por ejemplo, "Monto")
                if (pVal.ColUID == "Valor")  // Reemplaza "ColumnaMonto" con el ID de tu columna
                {
                    // Reasignar el foco a la misma celda (misma fila y columna)
                    try
                    {
                        // Obtener el formulario
                        SAPbouiCOM.Form oForm = SBO_Application.Forms.Item(FormUID);
                        SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oForm.Items.Item("OG_F12").Specific;

                        // Mantener el foco en la misma columna
                        oGrid.Rows.SelectedRows.Add(pVal.Row);
                        oGrid.Columns.Item(pVal.ColUID).Click(pVal.Row, false);
                    }
                    catch (Exception ex)
                    {
                        SBO_Application.StatusBar.SetText($"Error al manejar el foco: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText($"Error al manejar el foco: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
            finally
            { oForm.Freeze(false); }
        }



        if (CEJECUTA &&
      pVal.FormTypeEx == "Form14" &&
      pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED &&
      pVal.ItemUID == "Item14_6" &&
      !pVal.Before_Action)
        {
            try
            {
                string texto = oForm.DataSources.UserDataSources.Item("UD14_1").ValueEx;
#pragma warning disable IDE0300, IDE0305
                string[] split = texto.Split(new char[] { '-' }, 14);
#pragma warning restore IDE0300, IDE0305
                if (split.Length > 0 && int.TryParse(split[0], out int documentoId))
                {
                    CargarDocumentos(documentoId);
                    LimpiarGrillas();
                    BloquearBoton14_6();
                }
                else
                {
                    Console.WriteLine("Error: El valor proporcionado no es un número válido.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Excepción capturada: {ex.Message}");
            }
        }

        if ((pVal.FormTypeEx == "Form14") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.Before_Action == true) & (pVal.ItemUID == "Item14_5"))
        {
            try
            {
                ERROR = false;
                Directorio = oForm.DataSources.UserDataSources.Item("UD14_3").Value;

                int puntocoma = Directorio.IndexOf(".");
                if (FileName == "")
                { }
                else
                {
                    EXT = Directorio.Substring(puntocoma + 1, 3);
                }

                EXT = EXT.ToLower();
                if (EXT == "csv")
                {
                    EXT = "txt";
                }

                if ((EXT != "txt"))
                {
                    SAPbouiCOM.BoStatusBarMessageType mt;
                    mt = SAPbouiCOM.BoStatusBarMessageType.smt_Warning;
                    SBO_Application.StatusBar.SetText("El archivo no es un documento de texto", SAPbouiCOM.BoMessageTime.bmt_Short, (SAPbouiCOM.BoStatusBarMessageType)mt);
                }
                else
                {
                    CARGAR_ARCHIVO(Directorio);
                    //    MostrarDatosEnConsola();
                    CargarDatosEnGrid(oForm);


                    string texto2;
                    int Nlineas = 0;
                    using (System.IO.StreamReader sr = System.IO.File.OpenText(Directorio))
                    {
                        while ((texto2 = sr.ReadLine()) != null)
                        {
                            Nlineas++;
                        }
                    }

                    if (!System.IO.File.Exists(Directorio))
                    {
                        SAPbouiCOM.BoStatusBarMessageType mt;
                        mt = SAPbouiCOM.BoStatusBarMessageType.smt_Error;
                        SBO_Application.StatusBar.SetText("Verifique que el archivo exista en la ruta:[" + Directorio + "]", SAPbouiCOM.BoMessageTime.bmt_Short, (SAPbouiCOM.BoStatusBarMessageType)mt);
                        System.Windows.Forms.Application.Exit();
                    }
                    else
                    {
                    }
                }
            }

            catch (Exception ex)
            {
                ERROR = true;
                oForm.Freeze(false);
                MessageBox.Show(ex.Message);
            }
            finally
            {
                oForm.Freeze(false);

                if (ERROR)
                {
                    BloquearBoton14_6();

                }
                else
                {
                    DesBloquearBoton14_6();

                }
            }
        }




        if ((pVal.FormTypeEx == "Form14") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.Before_Action == true) & (pVal.ItemUID == "Item14_4"))
        {
            try
            {
                strValue = null;
                GetFile();
                if (oForm.DataSources.UserDataSources.Item("UD14_3").Value != "")
                {
                    Directorio = oForm.DataSources.UserDataSources.Item("UD14_3").Value;
                    int puntocoma = Directorio.IndexOf(".");
                    if (oForm.DataSources.UserDataSources.Item("UD14_3").Value.Equals(""))
                    { }
                    else
                    {
                        EXT = Directorio.Substring(puntocoma + 1, 3);

                    }
                }
                else
                {
                    Directorio = oForm.DataSources.UserDataSources.Item("UD14_3").Value;
                    int puntocoma = Directorio.IndexOf(".");
                    if (oForm.DataSources.UserDataSources.Item("UD14_3").Value.Equals(""))
                    { }
                    else
                    {
                        EXT = Directorio.Substring(puntocoma + 1, 3);
                    }
                }
            }
            catch
            { }
        }



        if ((pVal.Row != -1) & (pVal.ColUID == "Otros mov") & (pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "GSIMULA") & (pVal.Before_Action == true))
        {
            //      int ColumnaGrilla = pVal.Row;

            oItem = oForm.Items.Item("GSIMULA");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


            DATOSPUBLICOS.ID = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);
            DATOSPUBLICOS.MES = Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);
            DATOSPUBLICOS.PERIODO = Convert.ToString(oGrid.DataTable.Columns.Item(2).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);
            DATOSPUBLICOS.TXTMONTOT = Convert.ToString(oGrid.DataTable.Columns.Item(8).Cells.Item(oGrid.GetDataTableRowIndex(pVal.Row)).Value);



            oForm = oFormO;
            string temp_Adicional = "Form00.xml";
            AddFormXML(ref temp_Adicional);
            oFormO = oForm;

        }



        if ((pVal.FormTypeEx == "FormP") && (pVal.ItemUID == "FD03") && (pVal.EventType == BoEventTypes.et_ITEM_PRESSED) && (pVal.BeforeAction == false))
        {

            try
            {
                oForm.Freeze(true);

                switch (pVal.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        oForm.PaneLevel = 3;
                        oForm.Freeze(true);
                        oForm.Freeze(false);
                        break;
                    case SAPbouiCOM.BoEventTypes.et_FORM_RESIZE:
                        oForm.Freeze(true);
                        oForm.Freeze(false);
                        oForm.Update();
                        break;
                    case SAPbouiCOM.BoEventTypes.et_FORM_CLOSE:
                        System.Windows.Forms.Application.Exit();
                        break;
                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }
        }


        if ((pVal.FormTypeEx == "FormP") & (pVal.ItemUID == "FD02") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {

            try
            {
                oForm.PaneLevel = 2;
                oForm.Freeze(true);

                switch (pVal.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        oForm.PaneLevel = 2;
                        oForm.Freeze(true);
                        oForm.Freeze(false);
                        break;
                    case SAPbouiCOM.BoEventTypes.et_FORM_RESIZE:
                        oForm.Freeze(true);
                        oForm.Freeze(false);
                        oForm.Update();
                        break;
                    case SAPbouiCOM.BoEventTypes.et_FORM_CLOSE:
                        System.Windows.Forms.Application.Exit();
                        break;
                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }
        }


        if ((pVal.FormTypeEx == "FormP") & (pVal.ItemUID == "FD01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.BeforeAction == false))
        {
            try
            {
                oForm.Freeze(true);

                switch (pVal.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        oForm.PaneLevel = 1;
                        oForm.Freeze(true);
                        oForm.Freeze(false);
                        break;
                    case SAPbouiCOM.BoEventTypes.et_FORM_RESIZE:
                        oForm.Freeze(true);
                        oForm.Freeze(false);
                        oForm.Update();
                        break;
                    case SAPbouiCOM.BoEventTypes.et_FORM_CLOSE:
                        System.Windows.Forms.Application.Exit();
                        break;

                }
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }
        }







        if ((pVal.FormTypeEx == "FormP") & DATOSPUBLICOS.ACTIVATEBOOL & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE) & (pVal.Before_Action == false))
        {
            try
            {
                oForm.Freeze(true);
                DATOSPUBLICOS.ACTIVATEBOOL = false;
                PARAMETRODERECAUDACIONACTIVO();
                oForm.DataSources.UserDataSources.Item("TXTMP").Value = DATOSPUBLICOS.MESES;
                PARAMETRODERECAUDACIONHISTORICO();
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }
        }


        if ((pVal.Row != -1) & (pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "GRDATOS") & (pVal.Before_Action == true))
        {

            DATOSPUBLICOS.tipogrupo = null;

            oItem = oForm.Items.Item("GRDATOS");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;

            if (!oGrid.DataTable.IsEmpty)
            {
                int rowIndex = oGrid.GetDataTableRowIndex(pVal.Row);

                if (rowIndex != -1)
                {
                    // Obtén el valor de la celda seleccionada
                    string cellValue = Convert.ToString(oGrid.DataTable.Columns.Item(pVal.ColUID).Cells.Item(rowIndex).Value);

                    // Verifica si la celda tiene un valor válido
                    if (!string.IsNullOrEmpty(cellValue) && cellValue != "0" && cellValue != "0.00" && cellValue != "0,00")
                    {
                        // Obtén el título de la columna seleccionada y el valor de la primera columna en la fila seleccionada
                        DATOSPUBLICOS.TituloGrilla = oGrid.Columns.Item(pVal.ColUID).TitleObject.Caption;
                        DATOSPUBLICOS.Grupocuentas = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(rowIndex).Value);

                        SAPbobsCOM.Recordset oRecordset = null;
                        try
                        {
                            // Consulta el tipo de grupo
                            oRecordset = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            string query = $"SELECT U_TIPO FROM [@ZREGLAPRE] WHERE U_NOMBRE = '{DATOSPUBLICOS.Grupocuentas}'";
                            oRecordset.DoQuery(query);

                            if (oRecordset.RecordCount > 0)
                            {
                                DATOSPUBLICOS.tipogrupo = oRecordset.Fields.Item("U_TIPO").Value.ToString();
                            }
                            else
                            {
                                Console.WriteLine("No se encontró ningún registro con el nombre especificado.");
                            }
                        }
                        finally
                        {
                            if (oRecordset != null)
                            {
                                System.Runtime.InteropServices.Marshal.ReleaseComObject(oRecordset);
                            }
                        }

                        // Verifica el título de la grilla y agrega el formulario si es necesario
                        if (!DATOSPUBLICOS.TituloGrilla.Equals("Real", StringComparison.OrdinalIgnoreCase) &&
                            !DATOSPUBLICOS.TituloGrilla.Equals("Nombre", StringComparison.OrdinalIgnoreCase))
                        {

                            try
                            {
                                FormLoader.CargarFormulario(SBO_Application, "Form04");

                            }
                            catch (Exception ex)
                            {
                                // Manejo de errores
                                SBO_Application.StatusBar.SetText("Error al cargar el formulario: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }



                         /*   string temp_DetalleFlujo = "Form04.xml";
                            AddFormXML(ref temp_DetalleFlujo);
                          oForm4 = oForm;
                         */
                        }
                    }
                }
            }
        }


        



        if (pVal.Row != -1 &&                 pVal.FormTypeEx == "Form04" &&                 pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED &&                 pVal.ItemUID == "GDFM" &&                 pVal.Before_Action)
        {
       /*     oForm.PaneLevel = 1;
            oItem = oForm.Items.Item("GDFM");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;

            if (!oGrid.DataTable.IsEmpty && oGrid.GetDataTableRowIndex(pVal.Row) != -1)
            {
                DATOSPUBLICOS.Cuentas = oGrid.DataTable.GetValue(0, oGrid.GetDataTableRowIndex(pVal.Row)).ToString();
                DATOSPUBLICOS.CuentasMonto = oGrid.DataTable.GetValue(2, oGrid.GetDataTableRowIndex(pVal.Row)).ToString();
                DATOSPUBLICOS.NombreCuenta = oGrid.DataTable.GetValue(1, oGrid.GetDataTableRowIndex(pVal.Row)).ToString();

                try
                {
                    if (DATOSPUBLICOS.TituloGrilla != "Real" && DATOSPUBLICOS.TituloGrilla != "Nombre" && DATOSPUBLICOS.tipogrupo == "Fórmula")
                    {

                        string temp_DetalleFlujoxcuenta = "Form05.xml";
                        AddFormXML(ref temp_DetalleFlujoxcuenta);
                        oForm5 = oForm;
                        oForm.Visible = true;
                        if (oForm != null)
                        {
                            oForm.PaneLevel = 1;
                        }
                        else
                        {
                            string errorMessage = "Error: oForm es nulo.";
                            Console.WriteLine(errorMessage);
                            SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        }
                    }
                }
                catch (Exception ex)
                {
                    string errorMessage = $"Se ha producido un error: {ex.Message}";
                    Console.WriteLine(errorMessage);
                    SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }
       */
        }



        if (pVal.Row != -1 &&
                pVal.FormTypeEx == "Form05" &&
                pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED &&
                pVal.ItemUID == "OG_F05" &&
                pVal.Before_Action)
        {
            oForm.PaneLevel = 1;
            oItem = oForm.Items.Item("OG_F05");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;

            if (!oGrid.DataTable.IsEmpty && oGrid.GetDataTableRowIndex(pVal.Row) != -1)
            {
                DATOSPUBLICOS.TituloGrilla5 = oGrid.Columns.Item(pVal.ColUID).TitleObject.Caption;
                try
                {
                    if (DATOSPUBLICOS.TituloGrilla5 != "TOTAL DEUDA"
                        && DATOSPUBLICOS.TituloGrilla5 != "PRESUPUESTO"
                        && DATOSPUBLICOS.TituloGrilla5 != "MARGEN APLICADO"
                        && DATOSPUBLICOS.TituloGrilla5 != "DEUDA"
                        && DATOSPUBLICOS.TituloGrilla5 != "GLOSA"
                        && DATOSPUBLICOS.tipogrupo == "Fórmula"
                        && DATOSPUBLICOS.Cuentas != "411101")
                    {
                        if (DATOSPUBLICOS.Grupocuentas != "AGENTES DE ADUANA")
                        {
                            string TEMP = "Form06.xml";
                            AddFormXML(ref TEMP);
                            oForm6 = oForm;

                            if (oForm != null)
                            {
                                oForm.PaneLevel = 1;
                            }
                            else
                            {
                                string errorMessage = "Error: oForm es nulo.";
                                Console.WriteLine(errorMessage);
                                SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    string errorMessage = $"Se ha producido un error: {ex.Message}";
                    Console.WriteLine(errorMessage);
                    SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }
        }


        // Verificar si se cumple la condición del evento
        if (pVal.Row != -1 &&
            pVal.FormTypeEx == "Form06" &&
            pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED &&
            pVal.ItemUID == "OG_F06" &&
            pVal.Before_Action)
        {
            // Establecer el nivel de panel del formulario principal
            oForm.PaneLevel = 1;

            // Obtener el objeto del Grid
            oItem = oForm.Items.Item("OG_F06");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;

            // Verificar si la tabla de datos no está vacía y si la fila seleccionada es válida
            int selectedRowIndex = oGrid.GetDataTableRowIndex(pVal.Row);
            if (!oGrid.DataTable.IsEmpty && selectedRowIndex != -1)
            {
                // Obtener el valor de la primera columna de la fila seleccionada
                DATOSPUBLICOS.Objeto6 = oGrid.DataTable.GetValue(0, selectedRowIndex).ToString();

                // Validar si el valor es "22" o "18"
                if (DATOSPUBLICOS.Objeto6 == "22" || DATOSPUBLICOS.Objeto6 == "18")
                {
                    try
                    {
                        // Cargar el formulario XML
                        string formPath = "Form07.xml";
                        AddFormXML(ref formPath);
                        oForm7 = oForm; // Asignar el formulario cargado

                        // Verificar si el formulario ha sido cargado correctamente
                        if (oForm7 != null)
                        {
                            oForm7.PaneLevel = 1;  // Establecer el nivel de panel del nuevo formulario
                        }
                        else
                        {
                            // Manejar el caso en que oForm7 sea nulo
                            string errorMessage = "Error: oForm7 es nulo.";
                            Console.WriteLine(errorMessage);
                            SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        }
                    }
                    catch (Exception ex)
                    {
                        // Manejo de excepciones y registro de errores
                        string errorMessage = $"Se ha producido un error: {ex.Message}";
                        Console.WriteLine(errorMessage);
                        SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
            }
            else
            {
                // Manejo en caso de que la tabla esté vacía o la fila no sea válida
                string errorMessage = "Error: La tabla de datos está vacía o la fila seleccionada no es válida.";
                Console.WriteLine(errorMessage);
                SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }



/*
        if ((pVal.FormTypeEx == "Form09") &&
     (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) &&
     (pVal.ItemUID == "BTNGCF9") &&
     (pVal.Before_Action == false) && DATOSPUBLICOS.chkResult)
        {

            oItem = oForm.Items.Item("GRDATOS");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;
            if (oGrid.DataTable.IsEmpty)
            {
                oGrid.DataTable.Clear();
                return;
            }

            string secureRandomKey = GenerateRandomKey(4);

            // Obtenemos el objeto de la tabla de usuario
            UserTable oUserTable = oCompany.UserTables.Item("ZDISDEUCA");

            // Consultamos el último código
            Recordset oRecordset = (Recordset)oCompany.GetBusinessObject(BoObjectTypes.BoRecordset);
            oRecordset.DoQuery("SELECT Code FROM [@ZDISDEUCA] WHERE U_ACTIVO = 'S'");
            if (!oRecordset.EoF)
            {
                string OLDCode = Convert.ToString(oRecordset.Fields.Item("Code").Value);
                try
                {
                    bool exists = oUserTable.GetByKey(OLDCode);
                    oUserTable.UserFields.Fields.Item("U_ACTIVO").Value = "N";  // Cambiado a string si U_ACTIVO es varchar/nvarchar
                    oUserTable.UserFields.Fields.Item("U_APLICAR").Value = "N";
                    int result = exists ? oUserTable.Update() : oUserTable.Add();
                    HandleUDTResult(result, oCompany, SBO_Application);
                }
                catch (Exception ex)
                {
                    SBO_Application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }

            // Verifica que secureRandomKey no sea nulo o vacío
            if (!string.IsNullOrEmpty(secureRandomKey))
            {
                oUserTable.Name = secureRandomKey; // Asignamos el valor correspondiente
            }
            else
            {
                throw new Exception("La clave generada es nula o vacía.");
            }

            oUserTable.UserFields.Fields.Item("U_CLAVE").Value = secureRandomKey;
            oUserTable.UserFields.Fields.Item("U_MES01").Value = oForm.DataSources.UserDataSources.Item("UD_01").ValueEx;
            oUserTable.UserFields.Fields.Item("U_MES02").Value = oForm.DataSources.UserDataSources.Item("UD_02").ValueEx;
            oUserTable.UserFields.Fields.Item("U_MES03").Value = oForm.DataSources.UserDataSources.Item("UD_03").ValueEx;
            oUserTable.UserFields.Fields.Item("U_MES04").Value = oForm.DataSources.UserDataSources.Item("UD_04").ValueEx;
            oUserTable.UserFields.Fields.Item("U_MES05").Value = oForm.DataSources.UserDataSources.Item("UD_05").ValueEx;
            oUserTable.UserFields.Fields.Item("U_MES06").Value = oForm.DataSources.UserDataSources.Item("UD_06").ValueEx;
            oUserTable.UserFields.Fields.Item("U_APLICAR").Value = oForm.DataSources.UserDataSources.Item("UD_16").ValueEx;

            // Añadimos el registro a la tabla de usuario
            if (oUserTable.Add() != 0)
            {
                string errorMessage = oCompany.GetLastErrorDescription();
                throw new Exception($"Error al agregar el registro: {errorMessage}");
            }
            else
            {
                SBO_Application.StatusBar.SetText("Registro agregado con éxito.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
            }

            if (oUserTable != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserTable);
            }
            GC.Collect();  // Optional: Force .NET garbage collection
            GC.WaitForPendingFinalizers(); // Wait for the release of COM objects

        }
        */




        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "BT_VERTABL") & (pVal.Before_Action == false))
        {
            oForm = oForm2;
            string temp_Simulador = "Form02.xml";
            AddFormXML(ref temp_Simulador);
            oForm2 = oForm;

        }

        

        if ((pVal.FormTypeEx == "FormP") &&
    (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) &&
    (pVal.ItemUID == "Boton_0") &&
    !pVal.Before_Action)
        {
            bool grabarBtno = true;

            // Validación de campos obligatorios
            if (!ValidateMandatoryFields(oForm))
            {
                SBO_Application.StatusBar.SetText("Existen datos en la configuración que están vacíos. Revisar antes de proceder.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                return;
            }

            ProcessFormUpdateConsultas(oForm, oCompany, SBO_Application);

            // Función principal que procesa el formulario
            void ProcessFormUpdateConsultas(SAPbouiCOM.Form oForm, SAPbobsCOM.Company sbo_company, SAPbouiCOM.Application sbo_application)
            {
                try
                {
                    UserTable oUDT = sbo_company.UserTables.Item("ZCONPRED");
                    bool exists = oUDT.GetByKey("1");

                    SetUpUDTFields(oForm, ref oUDT, sbo_application);

                    if (grabarBtno)
                    {
                        int result = exists ? oUDT.Update() : oUDT.Add();
                        HandleUDTResult(result, sbo_company, sbo_application);
                    }
                    else
                    {
                        sbo_application.StatusBar.SetText("Existe un error en los datos, revisar antes de volver a grabar.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }

            // Configuración de los campos del UDT
            void SetUpUDTFields(SAPbouiCOM.Form oForm, ref UserTable oUDT, SAPbouiCOM.Application sbo_application)
            {
                try
                {
                    // Llamada a función auxiliar para asignar valores de forma clara y reutilizable
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_VBO").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_1}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_VNA").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_2}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_AAD").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_3}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_PEX").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_4}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_PNA").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_5}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_CLN").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_6}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_CLE").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_7}");
                    oUDT.UserFields.Fields.Item("U_PRE_CTA_CHE").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_8}");
                    oUDT.UserFields.Fields.Item("U_PRE_FAC_AAD").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_9}");
                    oUDT.UserFields.Fields.Item("U_PRE_FAC_APL").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_10}");
                    oUDT.UserFields.Fields.Item("U_PRE_FAC_IVA").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_11}");
                    oUDT.UserFields.Fields.Item("U_PRE_FAC_INC").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_12}");
                    oUDT.UserFields.Fields.Item("U_PRE_MES_INI").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_13}");
                    oUDT.UserFields.Fields.Item("U_PRE_MES_FIN").Value = GetFormFieldValue(oForm, $"UC_3_{FormDesign.Combo3_1}");
                    oUDT.UserFields.Fields.Item("U_PRE_MES_CAL").Value = GetFormFieldValue(oForm, $"UC_3_{FormDesign.Combo3_2}");
                    oUDT.UserFields.Fields.Item("U_PRE_COD_PRD").Value = GetFormFieldValue(oForm, $"UC_3_{FormDesign.Combo3_3}");

                    // Manejo de fecha
                    var valorFecha = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_14}");
                    if (!string.IsNullOrWhiteSpace(valorFecha))
                    {
                        try
                        {
                            CultureInfo provider = CultureInfo.CreateSpecificCulture("es-CL");
                            DateTime fecha = DateTime.ParseExact(valorFecha, "yyyyMMdd", provider);
                            oUDT.UserFields.Fields.Item("U_PRE_FEC_ITR").Value = fecha.ToString("dd/MM/yyyy");
                        }
                        catch (Exception ex)
                        {
                            sbo_application.StatusBar.SetText($"Error con la fecha: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                            grabarBtno = false;
                        }
                    }

                    oUDT.UserFields.Fields.Item("U_PRE_IDE_VTA").Value = GetFormFieldValue(oForm, $"UC_3_{FormDesign.Combo3_4}");
                    oUDT.UserFields.Fields.Item("U_PRE_COD_PRE").Value = GetFormFieldValue(oForm, $"UC_3_{FormDesign.Combo3_5}");
                    oUDT.UserFields.Fields.Item("U_PRE_COD_PSG").Value = GetFormFieldValue(oForm, $"UD_3_{FormDesign.Item3_15}");
                    oUDT.UserFields.Fields.Item("U_PRE_COD_TCB").Value = GetFormFieldValue(oForm, $"UC_3_{FormDesign.Combo3_6}");
                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText($"Error al configurar los campos: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    grabarBtno = false;
                }
            }

            // Función auxiliar para obtener valores del formulario
            string GetFormFieldValue(SAPbouiCOM.Form oForm, string fieldId)
            {
                return oForm.DataSources.UserDataSources.Item(fieldId).ValueEx;
            }

            // Manejo del resultado de la operación de actualización o inserción
            void HandleUDTResult(int result, SAPbobsCOM.Company sbo_company, SAPbouiCOM.Application sbo_application)
            {
                if (result != 0)
                {
                    string errorMessage = sbo_company.GetLastErrorDescription();
                    sbo_application.StatusBar.SetText($"Error al guardar los datos: {errorMessage}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
                else
                {
                    sbo_application.StatusBar.SetText("Datos guardados exitosamente.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                }
            }
        }



        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "BTN_FORMA") & (pVal.Before_Action == false))
        {
            try
            {
                // Suspender el redibujo del formulario
                oForm.Freeze(true);

                // Establecer el nivel del panel
                oForm.PaneLevel = 1;

                // Obtener el botón y actualizar su etiqueta y el dato global correspondiente
                oButton = (SAPbouiCOM.Button)oForm.Items.Item("BTN_FORMA").Specific;
                bool esDolar = oButton.Caption.Equals("$");

                oButton.Caption = esDolar ? "USD" : "$";
                DATOSPUBLICOS.Dolar = esDolar ? "SI" : "NO";
            }
            catch (Exception ex)
            {
                // Manejar excepciones y mostrar un mensaje de error en la barra de estado
                SBO_Application.StatusBar.SetText($"Error: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                // Reanudar el redibujo del formulario
                oForm.Freeze(false);
            }

        }



        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "Boton_4") & (pVal.Before_Action == false))
        {


            try
            {
                FormLoader.CargarFormulario(SBO_Application, "Form10");
               // AbrirForm10();

                /*
                // Cargar el archivo XML del formulario
                string temp_Cambiar = "Form10.xml";
                AddFormXML(ref temp_Cambiar);  // Cargar el formulario desde el archivo XML

                // Luego de cargar el XML, obtenemos el formulario por su FormUID
                SAPbouiCOM.Form oForm = SBO_Application.Forms.Item("Form10");  // Reemplaza "Form10" por el FormUID correcto
                oForm10 = oForm;

                // Hacemos visible el formulario
                oForm.Visible = true;
                */
            }
            catch (Exception ex)
            {
                // Manejo de errores
                SBO_Application.StatusBar.SetText("Error al cargar el formulario: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }


        if ((pVal.FormTypeEx == "FormP") && (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) && (pVal.ItemUID == "BTNDIS") && (pVal.BeforeAction == false))
        {

            FormLoader.CargarFormulario(SBO_Application, "Form09");
            /*
                        SAPbouiCOM.Form oForm = SBO_Application.Forms.Item(pVal.FormUID);

                        oForm.PaneLevel = 1;

                        string temp_Cambiar = "Form09.xml";
                        AddFormXML(ref temp_Cambiar);

                        oForm9 = oForm;
                        oForm.PaneLevel = 1;
            */
        }


        if ((pVal.FormTypeEx == "FormP") &&
    (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) &&
    (pVal.ItemUID == "Boton_3") &&
    (pVal.BeforeAction == false))
        {
            try
            {
                // Cargar el archivo XML del formulario
                string temp_Cambiar = "Form13.xml";
                AddFormXML(ref temp_Cambiar);

                // Buscar el formulario recién abierto
                SAPbouiCOM.Form oForm = null;
                for (int i = 0; i < SBO_Application.Forms.Count; i++)
                {
                    SAPbouiCOM.Form tmpForm = SBO_Application.Forms.Item(i);
                    if (tmpForm.TypeEx == "Form13")  // Verifica que coincida con el FormType del XML
                    {
                        oForm = tmpForm;
                        break;
                    }
                }

                if (oForm != null)
                {
                    oForm13 = oForm;
                    oForm.Visible = true;
                }
            }
            catch (Exception ex)
            {
                SBO_Application.StatusBar.SetText(
                    "Error al cargar el formulario: " + ex.Message,
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );
            }
        }




        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "Boton_5") & (pVal.Before_Action == false))
        {


            try
            {
                // Cargar el archivo XML del formulario
                string temp_Cambiar = "Form14.xml";
                AddFormXML(ref temp_Cambiar);  // Cargar el formulario desde el archivo XML

                // Luego de cargar el XML, obtenemos el formulario por su FormUID
                SAPbouiCOM.Form oForm = SBO_Application.Forms.Item("Form14");  // Reemplaza "Form10" por el FormUID correcto
                oForm14 = oForm;

                // Hacemos visible el formulario
                oForm.Visible = true;
            }
            catch (Exception ex)
            {
                // Manejo de errores
                SBO_Application.StatusBar.SetText("Error al cargar el formulario: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }


        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "Boton_2") & (pVal.Before_Action == false))
        {


            try
            {
                // Cargar el archivo XML del formulario
                string temp_Cambiar = "Form12.xml";
                AddFormXML(ref temp_Cambiar);  // Cargar el formulario desde el archivo XML

                // Luego de cargar el XML, obtenemos el formulario por su FormUID
                SAPbouiCOM.Form oForm = SBO_Application.Forms.Item("Form12");  // Reemplaza "Form10" por el FormUID correcto
                oForm12 = oForm;

                // Hacemos visible el formulario
                oForm.Visible = true;
            }
            catch (Exception ex)
            {
                // Manejo de errores
                SBO_Application.StatusBar.SetText("Error al cargar el formulario: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }


        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "Boton_1") & (pVal.Before_Action == false))
        {


            try
            {
                // Cargar el archivo XML del formulario
                string temp_Cambiar = "Form11.xml";
                AddFormXML(ref temp_Cambiar);  // Cargar el formulario desde el archivo XML

                // Luego de cargar el XML, obtenemos el formulario por su FormUID
                SAPbouiCOM.Form oForm = SBO_Application.Forms.Item("Form11");  // Reemplaza "Form10" por el FormUID correcto
                oForm11 = oForm;

                // Hacemos visible el formulario
                oForm.Visible = true;
            }
            catch (Exception ex)
            {
                // Manejo de errores
                SBO_Application.StatusBar.SetText("Error al cargar el formulario: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }


        


       


        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "BTNVISTA") & (pVal.Before_Action == false))
        {
            oForm.PaneLevel = 1;
            MOSTRARDATOSFLUJOSISTEMICO();
            oForm.PaneLevel = 1;
        }

        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "BTNAUT") & (pVal.Before_Action == false))
        {
            oForm = oForm1;
            string temp_Simulador = "Form01.xml";
            AddFormXML(ref temp_Simulador);
            oForm1 = oForm;

        }

        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "CB01") & (pVal.Before_Action == true))
        {
            oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB01");
            oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
            if (oCheckBox.Checked)
            {
                oForm.Items.Item("TXT_001").Enabled = true;
            }
            else
            {
                oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB01");
                oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
                oCheckBox.Checked = false;
            }
        }

        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "CB01") & (pVal.Before_Action == false))
        {
            oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB01");
            oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
            if (!oCheckBox.Checked)
            {
                oForm.Items.Item("TXT_001").Enabled = false;
            }
        }





        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "CB02") & (pVal.Before_Action == true))
        {
            oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB02");
            oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
            if (oCheckBox.Checked)
            {
                if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("TXT_001").Value))
                {
                    oCheckBox.Checked = false;
                    return;
                }
                else
                {
                    oForm.Items.Item("BT_GRABAR").Enabled = true;
                }
            }
            else
            {
                oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB02");
                oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
                oCheckBox.Checked = false;
            }
        }

        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "CB02") & (pVal.Before_Action == false))
        {
            oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB02");
            oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
            if (!oCheckBox.Checked)
            {
                oForm.Items.Item("BT_GRABAR").Enabled = false;
            }
        }



        if (pVal.FormTypeEx == "Form01" && pVal.ItemUID == "TXT_001" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN && pVal.BeforeAction)
        {
            Modificar = false;

            // Asignar directamente el valor de Modificar según la tecla presionada
            switch (pVal.CharPressed)
            {
                case 8:   // BCKSPC
                case 13:  // Enter
                case 46:  // .
                case 44:  // ,
                    Modificar = false;
                    break;

                case 9:   // TAB
                case 35:  // End
                case 36:  // Home
                case 37:  // Right arrow
                case 38:  // Up arrow
                case 39:  // Left arrow
                case 40:  // Down arrow
                case 45:  // Insert (asumiendo que es lo que querías para 45)
                    Modificar = true;
                    break;

                default:
                    if (!char.IsLetterOrDigit(char.ConvertFromUtf32(pVal.CharPressed), 0))
                    {
                        BubbleEvent = false;
                    }
                    break;
            }
        }

        if (pVal.FormTypeEx == "Form01" && Modificar && pVal.ItemUID == "TXT_001" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN && !pVal.BeforeAction)
        {
            string txtValue = oForm.DataSources.UserDataSources.Item("TXT_001").Value;

            if (!string.IsNullOrEmpty(txtValue))
            {
                if (txtValue.Equals("0"))
                {
                    oForm.Items.Item("BT_SIMULAM").Enabled = false;
                    oForm.DataSources.UserDataSources.Item("TXT_001").Value = null;
                    oForm.DataSources.UserDataSources.Item("TXT_002").Value = null;
                    oForm.DataSources.UserDataSources.Item("TXT_003").Value = null;
                }
                else
                {
                    CALCULARVALORES();
                }
            }
        }


        if (pVal.FormTypeEx == "Form01" && pVal.ItemUID == "TXT_00" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN && pVal.BeforeAction)
        {
            Modificar = false;

            // Teclas que permiten modificación
            switch (pVal.CharPressed)
            {
                case 9:   // TAB
                case 35:  // End
                case 36:  // Home
                case 37:  // Right arrow
                case 38:  // Up arrow
                case 39:  // Left arrow
                case 40:  // Down arrow
                case 45:  // Insert
                    Modificar = true;
                    break;
                case 8:   // Backspace
                case 13:  // Enter
                case 46:  // .
                case 44:  // ,
                    Modificar = false;
                    break;
                default:
                    // Si no es una letra o dígito, cancelar el evento
                    if (!char.IsLetterOrDigit(char.ConvertFromUtf32(pVal.CharPressed), 0))
                    {
                        BubbleEvent = false;
                    }
                    break;
            }
        }

        if (pVal.FormTypeEx == "Form01" && Modificar && pVal.ItemUID == "TXT_00" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN && !pVal.BeforeAction)
        {
            string txtValue = oForm.DataSources.UserDataSources.Item("TXT_00").Value;

            if (string.IsNullOrEmpty(txtValue))
            {
                return;
            }

            if (int.TryParse(txtValue, out int meses))
            {
                if (meses == 0)
                {
                    SBO_Application.MessageBox("El valor ingresado no es valido, el rango de meses fluctúa entre 8 a 24 meses", 1, "Ok", "", "");
                    oForm.DataSources.UserDataSources.Item("TXT_00").Value = DATOSPUBLICOS.MESES;
                }
                else if (meses >= 8 && meses <= 24)
                {
                    DATOSPUBLICOS.MESES = txtValue;
                }
                else
                {
                    SBO_Application.MessageBox("El valor ingresado no es valido, el rango de meses fluctúa entre 8 a 24 meses", 1, "Ok", "", "");
                    oForm.DataSources.UserDataSources.Item("TXT_00").Value = DATOSPUBLICOS.MESES;
                }
            }
            else
            {
                SBO_Application.MessageBox("El valor ingresado no es válido", 1, "Ok", "", "");
                oForm.DataSources.UserDataSources.Item("TXT_00").Value = DATOSPUBLICOS.MESES;
            }
        }


        /*
        if (pVal.FormTypeEx == "Form01" & pVal.ItemUID == "TXT_00" & pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &
      pVal.BeforeAction)
        {
            Modificar = false;

            switch (pVal.CharPressed)
            {
                case 8:   //BCKSPC
                    Modificar = false;
                    return;
                case 9:   //TAB
                    Modificar = true;
                    return;
                case 13:  //Enter
                    Modificar = false;
                    return;
                case 35:  //End
                    Modificar = true;
                    return;
                case 36:  //Home, Canc
                    Modificar = true;
                    return;
                case 37:  //Right arrow
                    Modificar = true;
                    return;
                case 38:  //Up arrow
                    Modificar = true;
                    return;
                case 39:  //Left arrow
                    Modificar = true;
                    return;
                case 40:  //Down arrow
                    Modificar = true;
                    return;
                case 45:  //Down arrow
                    Modificar = true;
                    return;
                case 46:  //.
                    Modificar = false;
                    return;
                case 44:  //,
                    Modificar = false;
                    return;
            }

            if (!char.IsLetterOrDigit(char.ConvertFromUtf32(pVal.CharPressed), 0))
                BubbleEvent = false;
        }

        if (pVal.FormTypeEx == "Form01" && Modificar == true && pVal.ItemUID == "TXT_00" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_KEY_DOWN &&
         !pVal.BeforeAction)
        {
            if (Modificar)
            {
                if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("TXT_00").Value))
                {
                    return;
                }
                else
                {
                    if (oForm.DataSources.UserDataSources.Item("TXT_00").Value.Equals("0"))
                    {
                        SBO_Application.MessageBox("El valor ingresado no es valido, el rango de meses fluctua entre 8 a 24 meses", 1, "Ok", "", "");
                        oForm.DataSources.UserDataSources.Item("TXT_00").Value = DATOSPUBLICOS.MESES;
                    }
                    else
                    {
                        if ((Convert.ToInt32(oForm.DataSources.UserDataSources.Item("TXT_00").Value) >= 8) && (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("TXT_00").Value) <= 24))
                        {

                            DATOSPUBLICOS.MESES = oForm.DataSources.UserDataSources.Item("TXT_00").Value;
                        
                        }
                        else
                        {
                            SBO_Application.MessageBox("El valor ingresado no es valido, el rango de meses fluctua entre 8 a 24 meses", 1, "Ok", "", "");
                            oForm.DataSources.UserDataSources.Item("TXT_00").Value = DATOSPUBLICOS.MESES; 
                           
                        }
                    }
                }
            }
        }

        */




        if (pVal.FormTypeEx == "Form01" && pVal.ItemUID == "BT_GRABAR" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED && !pVal.BeforeAction)
        {
            if (oForm.Items.Item("BT_GRABAR").Enabled)
            {
                PARAMETRODERECAUDACIONACTIVO();
                DATOSPUBLICOS.CORRELATIVO = Convert.ToInt32(DATOSPUBLICOS.DOCENTRY) + 1;

                oCompService = oCompany.GetCompanyService();

                try
                {
                    oCompany.StartTransaction();

                    oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PREC001");
                    oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);

                    // Configuración de propiedades
                    oDocGeneralData.SetProperty("U_CLAVE", DateTime.Today.ToString("ddMMyyyy") + "-" + DATOSPUBLICOS.CORRELATIVO);
                    oDocGeneralData.SetProperty("U_ACTIVO", "S");
                    oDocGeneralData.SetProperty("U_MESES", oForm.DataSources.UserDataSources.Item("TXT_00").Value);
                    oDocGeneralData.SetProperty("U_PROANUAL", oForm.DataSources.UserDataSources.Item("TXT_001").Value.Replace(",", "."));
                    oDocGeneralData.SetProperty("U_PROMENSUAL", oForm.DataSources.UserDataSources.Item("TXT_003").Value.Replace(",", "."));
                    oDocGeneralData.SetProperty("U_DISTRIBUCION", oForm.DataSources.UserDataSources.Item("TXT_002").Value.Replace(",", "."));

                    // Ejecutar primer recordset
                    AsignarRecordset();
                    EjecutarCargaDatosHistoricos(oDocGeneralData);

                    // Ejecutar segundo recordset
                    AsignarRecordset();
                    EjecutarVisualizaTablaPromedioReal(oDocGeneralData);

                    // Guardar los datos
                    oDocGeneralService.Add(oDocGeneralData);

                    // Confirmar la transacción
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                    LimpiarDatosFormulario(oForm);
                    SBO_Application.MessageBox("Datos actualizados en el sistema", 1, "Ok", "", "");
                }
                catch (Exception ex)
                {
                    // Rollback de la transacción en caso de error
                    if (oCompany.InTransaction)
                    {
                        oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                    }

                    MessageBox.Show("Error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    // Liberar recursos
                    LiberarRecursos();
                }
            }
        }

        // Métodos adicionales para simplificar el código principal
        void EjecutarCargaDatosHistoricos(SAPbobsCOM.GeneralData oDocGeneralData)
        {
            string SQL = "EXEC SPA13_FS_CargaDatosHistoricosVentaReal; ";
            rss.DoQuery(SQL);

            while (!rss.EoF)
            {
                var oDocLinesCollection = oDocGeneralData.Child("ZCALPEHIS");
                var oDocLineGeneralData = oDocLinesCollection.Add();

                oDocLineGeneralData.SetProperty("U_CLAVE", DateTime.Today.ToString("ddMMyyyy") + "-" + DATOSPUBLICOS.CORRELATIVO);
                oDocLineGeneralData.SetProperty("U_MES", rss.Fields.Item("MES").Value);
                oDocLineGeneralData.SetProperty("U_PERIODO", Convert.ToInt32(rss.Fields.Item("PERIODO").Value));
                oDocLineGeneralData.SetProperty("U_CMES", Convert.ToInt32(rss.Fields.Item("CMES").Value));
                oDocLineGeneralData.SetProperty("U_CMESA", Convert.ToInt32(rss.Fields.Item("CMESA").Value));
                oDocLineGeneralData.SetProperty("U_TIPO", rss.Fields.Item("TIPO").Value);
                oDocLineGeneralData.SetProperty("U_MONTO", rss.Fields.Item("MONTO").Value);
                rss.MoveNext();
            }
            CerrarRecordSet();
        }

        void EjecutarVisualizaTablaPromedioReal(SAPbobsCOM.GeneralData oDocGeneralData)
        {
            string SQL = "EXEC SPA13_FS_DetalleCuenta; ";
            rss.DoQuery(SQL);

            while (!rss.EoF)
            {
                var oDocLinesCollection = oDocGeneralData.Child("ZTFACPE");
                var oDocLineGeneralData = oDocLinesCollection.Add();

                oDocLineGeneralData.SetProperty("U_Indice", rss.Fields.Item("Id").Value);
                oDocLineGeneralData.SetProperty("U_Dias", Convert.ToInt32(rss.Fields.Item("Dias").Value));
                oDocLineGeneralData.SetProperty("U_FPSD", rss.Fields.Item("% PSD").Value.Replace(",", "."));
                oDocLineGeneralData.SetProperty("U_FPRD", rss.Fields.Item("% PRD").Value.Replace(",", "."));
                rss.MoveNext();
            }
            CerrarRecordSet();
        }

        void LimpiarDatosFormulario(SAPbouiCOM.Form oForm)
        {
            oForm.Items.Item("GSIMULA").Specific.DataTable = null;
            oForm.Items.Item("GSIMULAM").Specific.DataTable = null;
            oForm.Items.Item("BT_SIMULAM").Enabled = false;
            oForm.DataSources.UserDataSources.Item("TXT_001").Value = null;
            oForm.DataSources.UserDataSources.Item("TXT_002").Value = null;
            oForm.DataSources.UserDataSources.Item("TXT_003").Value = null;
        }

        void LiberarRecursos()
        {
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralData);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralService);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLinesCollection);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLineGeneralData);

            oDocGeneralData = null;
            oDocGeneralService = null;
            oDocLinesCollection = null;
            oDocLineGeneralData = null;
        }
    

      
        if (pVal.FormTypeEx == "Form01" && Modificar == true && pVal.ItemUID == "BT_SIMULAM" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED &&
       !pVal.BeforeAction)
        {
            oItem = oForm.Items.Item("BT_SIMULAM");
            oButton = ((SAPbouiCOM.Button)(oItem.Specific));
            if (oForm.Items.Item("BT_SIMULAM").Enabled)
            {
                if (String.IsNullOrEmpty(oForm.DataSources.UserDataSources.Item("TXT_001").Value))
                {
                    return;
                }

                else
                {
                    if (oForm.DataSources.UserDataSources.Item("TXT_001").Value.Equals("0"))
                    {
                        return;
                    }
                    else
                    {
                        CALCULARVALORES();
                        SBO_Application.MessageBox("Iniciando proceso de simulación , puede tardar algunos minutos ......", 1, "Ok", "", "");
                        oProgBar = SBO_Application.StatusBar.CreateProgressBar("Generando simulación de predictor de cobranza", 100, false);
                        oProgBar.Value = 50;
                        MOSTRARDATOSDESIMULACION();
                        oProgBar.Value = 100;
                        oProgBar.Stop();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
                        SBO_Application.MessageBox("Fin de la simulación con los nuevos parametros......", 1, "Ok", "", "");
                    }
                }
            }
        }



        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "BT_INICIO") & (pVal.Before_Action == false))
        {
            oForm.Items.Item("BT_VERTABL").Enabled = false;
            SBO_Application.MessageBox("Iniciando proceso de simulación , puede tardar algunos minutos ......", 1, "Ok", "", "");
            oProgBar = SBO_Application.StatusBar.CreateProgressBar("Generando simulación de predictor de cobranza", 100, false);
            oProgBar.Value = 25;
            try
            {
                oForm.Freeze(true);

                oItem = oForm.Items.Item("TXT_002");
                oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditText.Active = true;

                oForm.Items.Item("TXT_001").Enabled = false;
                oForm.DataSources.UserDataSources.Item("TXT_001").Value = null;
                oItem = (SAPbouiCOM.Item)oForm.Items.Item("CB01");
                oCheckBox = ((SAPbouiCOM.CheckBox)oItem.Specific);
                oCheckBox.Checked = false;

                oForm.Freeze(true);
                oForm.Items.Item("GSIMULA").Enabled = false;
                oItem = oForm.Items.Item("GSIMULA");

                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_SimulaDatosHistoricosPredictorNew ");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

                if (oGrid.DataTable.IsEmpty)
                {
                    oGrid.DataTable.Clear();
                    return;
                }
                else
                {

                    oForm.Freeze(false);
                    oProgBar.Value = 50;
                    if (oGrid.Columns.Count != 0)
                    {
                        oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
                        oGrid.Columns.Item(0).RightJustified = true;
                        for (int COL = 3; COL <= 10; COL++)
                        {
                            oGrid.Columns.Item(COL).Width = 120;
                            oGrid.Columns.Item(COL).RightJustified = true;
                        }
                        oGrid.Columns.Item(0).Width = 20;
                        oGrid.Columns.Item(6).Width = 140;
                        oGrid.Columns.Item(10).Width = 60;
                        for (int COL = 0; COL <= 1; COL++)
                        {
                            EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                            EdiColGrid.TitleObject.Sortable = true;
                        }
                    }
                }
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {

                try
                {
                    oForm.Freeze(false);
                    oForm.Refresh();
                    oProgBar.Value = 75;


                    decimal MONTOAVG = 0;
                    oItem = oForm.Items.Item("GSIMULA");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    for (int row = 0; row < oGrid.Rows.Count; row++)
                    {
                        MONTOAVG += Convert.ToDecimal(oGrid.DataTable.Columns.Item(10).Cells.Item(oGrid.GetDataTableRowIndex(row)).Value);

                    }

                    if (MONTOAVG != 0)
                    {
                        string PROMEDIO = Convert.ToString(((Math.Round(MONTOAVG / oGrid.Rows.Count, 2))));
                        decimal RESTOT = Math.Round((100 - (MONTOAVG / oGrid.Rows.Count)), 2);


                        int RESTOMESES = Convert.ToInt32(oForm.DataSources.UserDataSources.Item("TXT_00").Value);
                        decimal RESTOOM = Math.Round((RESTOT / (RESTOMESES - 1)), 2);

                        oForm.DataSources.UserDataSources.Item("TXT_001").Value = Convert.ToString(PROMEDIO);
                        DATOSPUBLICOS.MAXIMOVALOR = Math.Round(MONTOAVG / oGrid.Rows.Count, 2);
                        oForm.DataSources.UserDataSources.Item("TXT_002").Value = Convert.ToString(RESTOT);
                        oForm.DataSources.UserDataSources.Item("TXT_003").Value = Convert.ToString(RESTOOM);
                    }

                }
                catch
                { oForm.Freeze(false); }
    
                oProgBar.Value = 85;



                MOSTRARDATOSDESIMULACION();

                oForm.Items.Item("BT_VERTABL").Enabled = true;
                oProgBar.Value = 100;
                oProgBar.Stop();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
                oProgBar = null;
            }

        }


        if ((pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "BTN_ACT") & (pVal.Before_Action == false))
        {
            DATOSPUBLICOS.CAL_EXITO = false;
            CultureInfo ci = new("es-ES");

            DateTime fecha = DateTime.Now;

            string FechaFormateada = fecha.ToString("MMMM", ci) + " del " + fecha.ToString("yyyy");
            _ = $"{char.ToUpper(FechaFormateada[0])}{FechaFormateada.Substring(1)}";

            PROCESOVALIDARCALCULO();
            if (DATOSPUBLICOS.CAL_EXITO)
            {
                DATOSPUBLICOS.CORRELATIVO = Convert.ToInt32(DATOSPUBLICOS.DOCENTRY) + 1;
                oCompService = oCompany.GetCompanyService();
                try
                {
                    oCompany.StartTransaction();
                    oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PREC01");
                    oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                    oDocGeneralData.SetProperty("U_CLAVE", System.DateTime.Today.ToString("ddMMyyyy") + "-" + Convert.ToString(DATOSPUBLICOS.CORRELATIVO));
                    oDocGeneralData.SetProperty("U_MESES", Convert.ToString(oForm.DataSources.UserDataSources.Item("TXT_00").Value));
                    oDocGeneralData.SetProperty("U_ACTIVO", "S");
                    oDocGeneralData.SetProperty("U_PROANUAL", Convert.ToString(oForm.DataSources.UserDataSources.Item("TXT_001").Value).Replace(".", ","));
                    oDocGeneralData.SetProperty("U_PROMENSUAL", Convert.ToString(oForm.DataSources.UserDataSources.Item("TXT_003").Value).Replace(".", ","));
                    oDocGeneralData.SetProperty("U_DISTRIBUCION", Convert.ToString(oForm.DataSources.UserDataSources.Item("TXT_002").Value).Replace(".", ","));


                    oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("ZDPARRE");
                    oItem = oForm.Items.Item("GACTUAL");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    oDocLineGeneralData = oDocLinesCollection.Add();
                    oDocLineGeneralData.SetProperty("U_MORIGEN", DATOSPUBLICOS.CON_MES);
                    oDocLineGeneralData.SetProperty("U_PERIODO", DATOSPUBLICOS.CON_PERIODO);
                    oDocLineGeneralData.SetProperty("U_MES01", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(0).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES02", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(1).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES03", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(2).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES04", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(3).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES05", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(4).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES06", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(5).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES07", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(6).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES08", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(7).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES09", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(6).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES10", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(7).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES11", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(6).Value).Replace(".", ","));
                    oDocLineGeneralData.SetProperty("U_MES12", Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(7).Value).Replace(".", ","));

                    oDocGeneralService.Add(oDocGeneralData);
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                    SBO_Application.MessageBox("Datos actualizados en el sistema", 1, "Ok", "", "");

                }
                catch (Exception ex)
                {
                    if (oCompany.InTransaction)
                    {
                        oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                    }
                    MessageBox.Show(ex.ToString());
                }
                finally
                {
                    // Liberar objetos COM en el bloque finally para asegurar que siempre se ejecuten
                    if (oDocGeneralData != null)
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralData);
                    }

                    if (oDocLineGeneralData != null)
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLineGeneralData);
                    }

                    if (oDocGeneralService != null)
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralService);
                    }

                    if (oDocLinesCollection != null)
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLinesCollection);
                    }

                    oDocLinesCollection = null;
                    oDocGeneralData = null;
                    oDocLineGeneralData = null;
                    oDocGeneralService = null;
                }


                PARAMETRODERECAUDACIONBLOQUEAR();
                PARAMETRODERECAUDACIONHISTORICO();
                PARAMETRODERECAUDACIONACTIVO();
            }
        }


        if ((pVal.ColUID == "RowsHeader") & (pVal.FormTypeEx == "FormP") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED) & (pVal.ItemUID == "GCAMBIO") & (pVal.Before_Action == false))
        {
            try
            {
                oForm.Freeze(true);
                oItem = oForm.Items.Item("GCAMBIO");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                object dataValue = oGrid.DataTable.GetValue(0, 0);
                string selectedData = dataValue != null ? Convert.ToString(dataValue) : string.Empty;
                UPDATDATEGCAMBIO(selectedData);
            }
            catch (Exception ex)
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false);
            }
        }


     

        if ((pVal.FormTypeEx == "Form01") & (pVal.EventType == BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            DATOSPUBLICOS.ACTIVATEBOOL = true;
            oForm1 = null;
        }


       

      /*  if (pVal.FormTypeEx != "Form10" || pVal.EventType != BoEventTypes.et_FORM_CLOSE || pVal.BeforeAction != true)
        {
        }
        else
        {
            oForm10 = null;
        }
      */

        if (pVal.FormTypeEx != "Form12" || pVal.EventType != BoEventTypes.et_FORM_CLOSE || pVal.BeforeAction != true)
        {
        }
        else
        {
            oForm12 = null;
        }


        if (pVal.FormTypeEx != "Form13" || pVal.EventType != BoEventTypes.et_FORM_CLOSE || pVal.BeforeAction != true)
        {
        }
        else
        {
            oForm13 = null;
        }

        if (pVal.FormTypeEx != "Form14" || pVal.EventType != BoEventTypes.et_FORM_CLOSE || pVal.BeforeAction != true)
        {
        }
        else
        {
            oForm14 = null;
        }

        if (pVal.FormTypeEx != "Form11" || pVal.EventType != BoEventTypes.et_FORM_CLOSE || pVal.BeforeAction != true)
        {
        }
        else
        {
            oForm11 = null;
        }

      /*  if (pVal.FormTypeEx != "Form10" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF10_0" || pVal.BeforeAction != false)
        {
        }
        else
        {
            oForm10?.Close();
            oForm10 = null;
        }
      */
       
        if (pVal.FormTypeEx != "Form13" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF13_0" || pVal.BeforeAction != false)
        {
        }
        else
        {

            oForm13?.Close();
            oForm13 = null;
        }


        if (pVal.FormTypeEx != "Form14" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF14_0" || pVal.BeforeAction != false)
        {
        }
        else
        {

            oForm14?.Close();
            oForm14 = null;
        }



        if (pVal.FormTypeEx != "Form12" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF12_0" || pVal.BeforeAction != false)
        {
        }
        else
        {

            oForm12?.Close();
            oForm12 = null;
        }


        if (pVal.FormTypeEx != "Form11" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF11_0" || pVal.BeforeAction != false)
        {
        }
        else
        {
            
            oForm11?.Close();
            oForm11 = null;
        }


        


        if (pVal.FormTypeEx != "Form11" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF11_1" || pVal.BeforeAction != false)
        {
        }
        else
        {
            if (valoresModificados.Count == 0)
            {
                return;
            }

            GrabarGrillaOG_F11(SBO_Application, oCompany, oForm);
            VerGrillaOG_F11(oForm, SBO_Application);
        }



        if (pVal.FormTypeEx != "Form12" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF12_1" || pVal.BeforeAction != false)
        {
        }
        else
        {
            if (valoresModificados.Count == 0)
            {
                return;
            }

            GrabarGrillaOG_F12(valoresModificados, SBO_Application, oCompany,oForm);
            VerGrillaOG_F12(oForm, SBO_Application);
            valoresModificados.Clear();
        }

        if (pVal.FormTypeEx != "Form13" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF13_1" || pVal.BeforeAction != false)
        {
        }
        else
        {
            if (valoresModificados.Count == 0)
            {
                return;
            }

            GrabarGrillaOG_F13(valoresModificados, SBO_Application, oCompany);
            VerGrillaOG_F13(oForm, SBO_Application);
            valoresModificados.Clear();
        }


        if ((pVal.FormTypeEx == "Form06") && (pVal.EventType == BoEventTypes.et_FORM_CLOSE) && (pVal.BeforeAction))
        {
            oForm6 = null;
        }

        if ((pVal.FormTypeEx == "Form07") && (pVal.EventType == BoEventTypes.et_FORM_CLOSE) && (pVal.BeforeAction))
        {
            oForm7 = null;
        }

        if ((pVal.FormTypeEx == "Form05") && (pVal.EventType == BoEventTypes.et_FORM_CLOSE) && (pVal.BeforeAction))
        {
            oForm5 = null;
        }

      /*  if (pVal.FormTypeEx != "Form09" || pVal.EventType != BoEventTypes.et_FORM_CLOSE || pVal.BeforeAction != true)
        {
        }
        else
        {
            oForm9 = null;
        }
      */
       /* if (pVal.FormTypeEx != "Form09" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTNSALF9" || pVal.BeforeAction != false)
        {
        }
        else
        {
            oForm9?.Close();
            oForm9 = null;
        }
       */

        if ((pVal.FormTypeEx == "Form04") && (pVal.EventType == BoEventTypes.et_FORM_CLOSE) && (pVal.BeforeAction))
        {
            oForm4 = null;
        }

       

        if (pVal.FormTypeEx != "Form04" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTNSALIR" || pVal.BeforeAction != false)
        {
        }
        else
        {
            oForm4?.Close();
            oForm4 = null;
        }



        if (pVal.FormTypeEx != "Form05" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF05_0" || pVal.BeforeAction)
        {
        }
        else
        {
            oForm5?.Close();
            oForm5 = null;
        }


        if (pVal.FormTypeEx != "Form06" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF06_0" || pVal.BeforeAction)
        {
        }
        else
        {
            oForm6?.Close();
            oForm6 = null;
        }

        if (pVal.FormTypeEx != "Form07" || pVal.EventType != BoEventTypes.et_ITEM_PRESSED || pVal.ItemUID != "BTF07_0" || pVal.BeforeAction)
        {
        }
        else
        {
            oForm7?.Close();
            oForm7 = null;
        }




        if (pVal.EventType == BoEventTypes.et_FORM_LOAD && pVal.BeforeAction)
        {
            if (formMapping.ContainsKey(pVal.FormTypeEx))
            {
                formMapping[pVal.FormTypeEx] = oForm;
            }
        }


        

        if (pVal.FormTypeEx != "Form02" | pVal.EventType != BoEventTypes.et_ITEM_PRESSED | pVal.ItemUID != "BT_SALIR02" | pVal.Before_Action != false)
        {
        }
        else
        {
            oForm2?.Close();
            oForm2 = null;



        }

        if (pVal.FormTypeEx != "FormO" | pVal.EventType != BoEventTypes.et_ITEM_PRESSED | pVal.ItemUID != "BTF00_0" | pVal.Before_Action)
        {
        }
        else
        {
            oFormO?.Close();
            oFormO = null;

        }


        if (pVal.FormTypeEx != "Form03" | pVal.EventType != BoEventTypes.et_ITEM_PRESSED | pVal.ItemUID != "BT_SALIR03" | pVal.Before_Action != false)
        {
        }
        else
        {
            oForm3?.Close();
            oForm3 = null;

        }

        if ((pVal.FormTypeEx == "Form02") & (pVal.EventType == BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            oForm2 = null;
        }


       


        if ((pVal.FormTypeEx == "Form03") & (pVal.EventType == BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            oForm3 = null;
        }


      

        if ((pVal.FormTypeEx == "FormO") & (pVal.EventType == BoEventTypes.et_FORM_CLOSE) & (pVal.BeforeAction == true))
        {
            oFormO = null;
        }



       


        if ((pVal.FormTypeEx == "FormP") && (pVal.EventType == BoEventTypes.et_FORM_CLOSE) && (pVal.BeforeAction == true))
        {
            try
            {
                // Obtener el Application de SAP Business One
                SAPbouiCOM.Forms forms = SBO_Application.Forms;

                // Lista de IDs de formularios a cerrar
                var formIDs = new List<string> { "Form04", "Form05", "Form06", "Form07" };

                // Recorrer todos los formularios abiertos
                for (int i = forms.Count - 1; i >= 0; i--)
                {
                    SAPbouiCOM.Form form = forms.Item(i);
                    if (formIDs.Contains(form.UniqueID))
                    {
                        form.Close();
                    }
                }

                // Limpiar la referencia al formulario principal
                oFormC = null;
            }
            catch (Exception ex)
            {
                string errorMessage = $"Se produjo un error al cerrar los formularios: {ex.Message}";
                SBO_Application.StatusBar.SetText(errorMessage, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                Console.WriteLine(errorMessage);
            }
            finally
            { oFormC = null; }

        }





    }


    /*
    private void AbrirForm10()
    {
        try
        {
            string xmlPath = System.IO.Path.Combine(
                System.Windows.Forms.Application.StartupPath, "frm\\Form10.srf"
            );

            if (!System.IO.File.Exists(xmlPath))
            {
                SBO_Application.StatusBar.SetText(
                    "❌ No se encontró el archivo Form10.srf",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error);
                return;
            }

            // Crear el formulario desde el XML
            SAPbouiCOM.FormCreationParams creationParams =
                (SAPbouiCOM.FormCreationParams)SBO_Application.CreateObject(
                    BoCreatableObjectType.cot_FormCreationParams);

            creationParams.XmlData = System.IO.File.ReadAllText(xmlPath);
            creationParams.UniqueID = "Form10";

            SAPbouiCOM.Form oForm = SBO_Application.Forms.AddEx(creationParams);
            oForm.Visible = true;

            SBO_Application.StatusBar.SetText(
                "✅ Formulario 'Asignación de Cuentas para Cartas de Crédito' cargado correctamente.",
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Success);
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText(
                "❌ Error al abrir Form10: " + ex.Message,
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Error);
        }
    }

    */
    /*
    private void RegistrarCambioEnGrilla(SAPbouiCOM.ItemEvent pVal, string FormUID)
    {
        try
        {
            SAPbouiCOM.Form oForm = SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oForm.Items.Item(pVal.ItemUID).Specific;



            string formulario = pVal.FormTypeEx;
            int rowIndex = pVal.Row;
            if (rowIndex < 0 || rowIndex >= oGrid.DataTable.Rows.Count)
                return;

            // Obtención de valores
            string colName = pVal.ColUID;
            string id = oGrid.DataTable.GetValue("Id", rowIndex).ToString();
            string cuenta = "";
            try { cuenta = oGrid.DataTable.GetValue("Cuenta", rowIndex).ToString(); } catch { cuenta = ""; }
            string valor = oGrid.DataTable.GetValue(colName, rowIndex).ToString();
      



            // Clave única (Id_Cuenta_Formulario)
            string key = $"{pVal.FormTypeEx}_{id}_{cuenta}";

            if (valoresModificados.ContainsKey(key))
            {
                valoresModificados[key].Valor = valor;
                valoresModificados[key].Tipo = colName;
               }
            else
            {
                valoresModificados.Add(key, new Modificacion(id, colName, valor, cuenta));
            }

            // Mensaje opcional
            SBO_Application.StatusBar.SetText(
                $"[{pVal.FormTypeEx}] Cambio en cuenta {cuenta} ({colName} = {valor})",
                SAPbouiCOM.BoMessageTime.bmt_Short,
                SAPbouiCOM.BoStatusBarMessageType.smt_Success
            );
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText(
                $"Error registrando cambio en grilla: {ex.Message}",
                SAPbouiCOM.BoMessageTime.bmt_Short,
                SAPbouiCOM.BoStatusBarMessageType.smt_Error
            );
        }
    }

    */
    private double ParseCurrencyValue(string value)
    {
        // Eliminar símbolos de moneda y separadores de miles
        string cleanedValue = System.Text.RegularExpressions.Regex.Replace(value, @"[^\d.-]", "");

        // Intentar convertir el valor limpio a double
        if (double.TryParse(cleanedValue, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double result))
        {
            return result;
        }
        else
        {
            throw new FormatException("No se pudo convertir el valor a un número.");
        }
    }



   

    private void CargarDocumentos(int idPresupuesto)
    {
        try
        {
            Thread.CurrentThread.CurrentCulture = new CultureInfo("es-CL");
            Thread.CurrentThread.CurrentCulture.NumberFormat.CurrencyDecimalDigits = 0;
            Thread.CurrentThread.CurrentCulture.NumberFormat.NumberDecimalDigits = 0;
            Thread.CurrentThread.CurrentCulture.NumberFormat.NumberDecimalSeparator = ",";

            // Cargar los presupuestos existentes con el ID convertido
            List<Clase_Budget> listaPresupuestos = CargarPresupuestosExistentes(idPresupuesto);
            // Barra de progreso (cantidad de elementos en `datos`)
            oProgBar = SBO_Application.StatusBar.CreateProgressBar("Procesando datos de presupuesto", datos.Count, false);

            // Recorrer la lista `datos` en lugar de la grilla
#pragma warning disable IDE0042, IDE0028
            foreach (var item in datos)
#pragma warning restore IDE0042, IDE0028
            {
                oProgBar.Value += 1;
                string cuenta = item.C_CUENTA;
                double total = (double)item.C_ACUM; // Total acumulado
                double[] montosMensuales =
                                             [
                                                (double)item.CMES_ENE,
                                                (double)item.CMES_FEB,
                                                (double)item.CMES_MAR,
                                                (double)item.CMES_ABR,
                                                (double)item.CMES_MAY,
                                                (double)item.CMES_JUN,
                                                (double)item.CMES_JUL,
                                                (double)item.CMES_AGO,
                                                (double)item.CMES_SEP,
                                                (double)item.CMES_OCT,
                                                (double)item.CMES_NOV,
                                                (double)item.CMES_DIC
                                            ];


                // Buscar si la cuenta ya tiene un presupuesto creado
                Clase_Budget presupuestoExistente = listaPresupuestos.FirstOrDefault(p => p.AcctCode == cuenta);

                if (presupuestoExistente != null)
                {
                    // Actualizar el presupuesto existente
                    ActualizarPresupuesto(presupuestoExistente.BudgId, cuenta, total, montosMensuales);
                }
                else
                {
                    // Crear un nuevo presupuesto
                    CrearPresupuesto(cuenta, idPresupuesto, total, montosMensuales);
                }
            }

            FinalizarCarga();

            // Finalizar barra de progreso y mostrar mensaje de éxito
            oProgBar.Stop();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
            //	SBO_Application.MessageBox("Actualización de presupuesto completada", 1, "OK", "", "");
        }
        catch (Exception ex)
        {
            oProgBar.Stop();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
            //		SBO_Application.MessageBox($"Error al actualizar el presupuesto: {ex.Message}", 1, "OK", "", "");
        }
    }


    private List<Clase_Budget> CargarPresupuestosExistentes(int idPresupuesto)
    {
#pragma warning disable IDE0079, IDE0028
        List<Clase_Budget> listaPresupuestos = new();
#pragma warning restore IDE0079, IDE0028   
        try
        {
            AsignarRecordset();
            string SQL = $"EXEC SPA13_CONTAB_LISTADATAXPRESUPUESTO '{idPresupuesto}'";
            rss.DoQuery(SQL);

            while (!rss.EoF)
            {
                listaPresupuestos.Add(new Clase_Budget
                {
                    BudgId = rss.Fields.Item(0).Value,  // BudgId
                    AcctCode = rss.Fields.Item(1).Value // AcctCode
                });
                rss.MoveNext();
            }
            CerrarRecordSet();
        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox($"Error al cargar presupuestos existentes: {ex.Message}", 1, "OK", "", "");
        }

        return listaPresupuestos;
    }

    private void ActualizarPresupuesto(int budgId, string cuenta, double total, double[] montosMensuales)
    {
        SAPbobsCOM.Budget Budget = (SAPbobsCOM.Budget)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oBudget);

        if (Budget.GetByKey(budgId))
        {

            bool esCuentaActivo = cuenta.StartsWith("1");
            bool esCuentaPasivo = cuenta.StartsWith("2");
            bool esCuentaPatrimonio = cuenta.StartsWith("3");
            bool esCuentaIngreso = cuenta.StartsWith("4");
            _ = cuenta.StartsWith("5");
            _ = cuenta.StartsWith("6");
            bool esCuentaOtrosI = cuenta.StartsWith("7");
            _ = cuenta.StartsWith("8");



            bool esCredito = esCuentaActivo || esCuentaPasivo || esCuentaPatrimonio ||
                 esCuentaIngreso || esCuentaOtrosI;

            if (esCredito)
            {
                Budget.TotalAnnualBudgetCreditLoc = total;
            }
            else
            {
                Budget.TotalAnnualBudgetDebitLoc = total;
            }

            for (int i = 0; i < 12; i++)
            {
                Budget.Lines.SetCurrentLine(i);
                if (esCredito)
                {
                    Budget.Lines.BudgetTotCredit = montosMensuales[i];
                    Budget.Lines.BudgetTotDebit = 0;
                }
                else
                {
                    Budget.Lines.BudgetTotCredit = 0;
                    Budget.Lines.BudgetTotDebit = montosMensuales[i];
                }
            }

            if (Budget.Update() != 0)
            {
                oCompany.GetLastError(out int errorCode, out string errorMsg);
                //     SBO_Application.MessageBox($"Error al actualizar presupuesto: {errorCode} {errorMsg}", 1, "OK", "", "");
                listaErrores.Add(new ErrorCarga
                {
                    IdPresupuesto = budgId,
                    Cuenta = cuenta,
                    CodigoError = errorCode,
                    DescripcionError = $"Error general en cuenta {cuenta}: {errorMsg}"
                });

            }
        }
    }


    private void CrearPresupuesto(string cuenta, int idPresupuesto, double total, double[] montosMensuales)
    {
        SAPbobsCOM.Budget oBudget = (SAPbobsCOM.Budget)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oBudget);
        oBudget.AccountCode = cuenta;
        oBudget.BudgetScenario = idPresupuesto;
        oBudget.DivisionCode = -1;


        bool esCuentaActivo = cuenta.StartsWith("1");
        bool esCuentaPasivo = cuenta.StartsWith("2");
        bool esCuentaPatrimonio = cuenta.StartsWith("3");
        bool esCuentaIngreso = cuenta.StartsWith("4");
        _ = cuenta.StartsWith("5");
        _ = cuenta.StartsWith("6");
        bool esCuentaOtrosI = cuenta.StartsWith("7");
        _ = cuenta.StartsWith("8");



        bool esCredito = esCuentaActivo || esCuentaPasivo || esCuentaPatrimonio ||
             esCuentaIngreso || esCuentaOtrosI;

        if (esCredito)
        {
            oBudget.TotalAnnualBudgetCreditLoc = total;
        }
        else
        {
            oBudget.TotalAnnualBudgetDebitLoc = total;
        }

        for (int i = 0; i < 12; i++)
        {
            oBudget.Lines.SetCurrentLine(i);
            if (esCredito)
            {
                oBudget.Lines.BudgetTotCredit = montosMensuales[i];
                oBudget.Lines.BudgetTotDebit = 0;
            }
            else
            {
                oBudget.Lines.BudgetTotCredit = 0;
                oBudget.Lines.BudgetTotDebit = montosMensuales[i];
            }
            oBudget.Lines.Add();
        }

        if (oBudget.Add() != 0)
        {
            oCompany.GetLastError(out int errorCode, out string errorMsg);
            //   SBO_Application.MessageBox($"Error al crear presupuesto:{errorCode} {errorMsg}", 1, "OK", "", "");

            listaErrores.Add(new ErrorCarga
            {
                IdPresupuesto = idPresupuesto,
                Cuenta = cuenta,
                CodigoError = errorCode,
                DescripcionError = $"Error general en cuenta {cuenta}: {errorMsg}"
            });
        }
    }


    public void FinalizarCarga()
    {
        if (listaErrores.Count > 0)
        {
            GenerarArchivoErrores();

            SBO_Application.MessageBox($"Carga de presupuesto incompleta. Se generó un archivo de errores en la siguiente ruta:\n{rutaArchivoErrores}", 1, "OK", "", "");
            listaErrores.Clear();
        }
        else
        {
            SBO_Application.MessageBox("Carga de presupuesto completada sin errores.", 1, "OK", "", "");
        }
    }

    private void GenerarArchivoErrores()
    {
        try
        {
            using StreamWriter writer = new(rutaArchivoErrores);
            writer.WriteLine("ID Presupuesto | Cuenta | Código de Error | Descripción");
            writer.WriteLine("-------------------------------------------------------");

            foreach (var error in listaErrores)
            {
                writer.WriteLine($"{error.IdPresupuesto} | {error.Cuenta} | {error.CodigoError} | {error.DescripcionError}");
            }
        }
        catch (Exception ex)
        {
            SBO_Application.MessageBox($"No se pudo generar el archivo de errores: {ex.Message}", 1, "OK", "", "");
        }
    }

    /*
    private void CARGAR_ARCHIVO(string filePath)
    {
        //   string filePath = "Presupuesto_2025_Anwo.csv"; // Cambia esto por la ruta real de tu archivo

        // Lista de tuplas para almacenar los datos


        datos = new List<(string, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal)>();

        try
        {
            using StreamReader sr = new(filePath);
            string line;
            bool isHeader = true; // Para omitir la cabecera

            while ((line = sr.ReadLine()) != null)
            {
                if (isHeader)
                {
                    isHeader = false; // Saltar la cabecera
                    continue;
                }

                string[] values = line.Split(';'); // Usa ',' si el CSV usa coma como separador

                if (values.Length == 14) // Validar que tenga la cantidad de columnas esperada
                {
                    // Validación y asignación de valores con TryParse, deteniendo el proceso en caso de error
                    if (!decimal.TryParse(values[1], out decimal cmes_ene)) { Console.WriteLine($"Error en CMES_ENE: {values[1]}"); return; }
                    if (!decimal.TryParse(values[2], out decimal cmes_feb)) { Console.WriteLine($"Error en CMES_FEB: {values[2]}"); return; }
                    if (!decimal.TryParse(values[3], out decimal cmes_mar)) { Console.WriteLine($"Error en CMES_MAR: {values[3]}"); return; }
                    if (!decimal.TryParse(values[4], out decimal cmes_abr)) { Console.WriteLine($"Error en CMES_ABR: {values[4]}"); return; }
                    if (!decimal.TryParse(values[5], out decimal cmes_may)) { Console.WriteLine($"Error en CMES_MAY: {values[5]}"); return; }
                    if (!decimal.TryParse(values[6], out decimal cmes_jun)) { Console.WriteLine($"Error en CMES_JUN: {values[6]}"); return; }
                    if (!decimal.TryParse(values[7], out decimal cmes_jul)) { Console.WriteLine($"Error en CMES_JUL: {values[7]}"); return; }
                    if (!decimal.TryParse(values[8], out decimal cmes_ago)) { Console.WriteLine($"Error en CMES_AGO: {values[8]}"); return; }
                    if (!decimal.TryParse(values[9], out decimal cmes_sep)) { Console.WriteLine($"Error en CMES_SEP: {values[9]}"); return; }
                    if (!decimal.TryParse(values[10], out decimal cmes_oct)) { Console.WriteLine($"Error en CMES_OCT: {values[10]}"); return; }
                    if (!decimal.TryParse(values[11], out decimal cmes_nov)) { Console.WriteLine($"Error en CMES_NOV: {values[11]}"); return; }
                    if (!decimal.TryParse(values[12], out decimal cmes_dic)) { Console.WriteLine($"Error en CMES_DIC: {values[12]}"); return; }
                    if (!decimal.TryParse(values[13], out decimal c_acum)) { Console.WriteLine($"Error en C_ACUM: {values[13]}"); return; }

                    // Si todo está correcto, agregamos los valores en una tupla
                    var tuple = (
                        C_CUENTA: values[0],
                        CMES_ENE: cmes_ene,
                        CMES_FEB: cmes_feb,
                        CMES_MAR: cmes_mar,
                        CMES_ABR: cmes_abr,
                        CMES_MAY: cmes_may,
                        CMES_JUN: cmes_jun,
                        CMES_JUL: cmes_jul,
                        CMES_AGO: cmes_ago,
                        CMES_SEP: cmes_sep,
                        CMES_OCT: cmes_oct,
                        CMES_NOV: cmes_nov,
                        CMES_DIC: cmes_dic,
                        C_ACUM: c_acum

                    );

                    datos.Add(tuple);
                }
            }

            Console.WriteLine("Carga de datos terminada correctamente.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error al leer el archivo: {ex.Message}");
        }
    }
    */

    private void CARGAR_ARCHIVO(string filePath)
    {
#pragma warning disable IDE0042, IDE0028
        datos = new List<(string, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal, decimal)>();
#pragma warning restore IDE0042, IDE0028
        try
        {
            using StreamReader sr = new(filePath);
            bool isHeader = true;
            string line;
            while ((line = sr.ReadLine()) != null)
            {
                if (isHeader)
                {
                    isHeader = false;
                    continue;
                }

                var values = line.Split(';');

                if (values.Length != 14)
                {
                    Console.WriteLine($"Línea con columnas inválidas: {line}");
                    continue;
                }

                // Parseo masivo (EVITA 12 TryParse repetidos)
                var numeros = new decimal[13];

                for (int i = 1; i <= 13; i++)
                {
                    if (!decimal.TryParse(values[i], out numeros[i - 1]))
                    {
                        Console.WriteLine($"Error al convertir columna {i}: {values[i]}");
                        return;
                    }
                }

                datos.Add((
                    values[0],     // CUENTA
                    numeros[0],    // ENE
                    numeros[1],    // FEB
                    numeros[2],    // MAR
                    numeros[3],    // ABR
                    numeros[4],    // MAY
                    numeros[5],    // JUN
                    numeros[6],    // JUL
                    numeros[7],    // AGO
                    numeros[8],    // SEP
                    numeros[9],    // OCT
                    numeros[10],   // NOV
                    numeros[11],   // DIC
                    numeros[12]    // ACUM
                ));
            }

            Console.WriteLine("Carga de datos completada.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error al leer archivo: {ex.Message}");
        }
    }


    private void CALCULARVALORES()
    {


        int RESTOMESES = Convert.ToInt32(oForm.DataSources.UserDataSources.Item("TXT_00").Value);
        decimal RESTOT = Math.Round((100 - Convert.ToDecimal(Convert.ToString(oForm.DataSources.UserDataSources.Item("TXT_001").Value).Replace(",", "."))), 2);
        decimal RESTOOM = Math.Round((RESTOT / (RESTOMESES - 1)), 2);


        oForm.Items.Item("BT_SIMULAM").Enabled = true;
        oForm.DataSources.UserDataSources.Item("TXT_002").Value = Convert.ToString(RESTOT);
        oForm.DataSources.UserDataSources.Item("TXT_003").Value = Convert.ToString(RESTOOM);
    
    }

    private void MOSTRARDATOSOTROSMOVIMIENTOS()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("OG_F00").Enabled = false;
            oItem = oForm.Items.Item("OG_F00");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            string ddddd = "EXEC SPA13_FS_SimulacionDatosOtrosMovimientos '" + DATOSPUBLICOS.MES + "','"
                    + DATOSPUBLICOS.PERIODO + "','" + DATOSPUBLICOS.TXTMONTOT + "'";
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_SimulacionDatosOtrosMovimientos '" + DATOSPUBLICOS.MES+ "','"
                + DATOSPUBLICOS.PERIODO + "','" + DATOSPUBLICOS.TXTMONTOT + "'");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

            if (oGrid.DataTable.IsEmpty)
            {
                oGrid.DataTable.Clear();
                return;
            }
            else
            {

                oGrid.Columns.Item(1).RightJustified = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
                oGrid.CommonSetting.SeparateLine(3, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
            }
        }
        catch (Exception ex)
        { oForm.Freeze(false); }
        finally
        {
            oForm.Freeze(false);
            oForm.Refresh();
        }
    }

    private static void GrabarGrillaOG_F11(SAPbouiCOM.Application SBO_Application, SAPbobsCOM.Company sbo_company, SAPbouiCOM.Form form)
    {
        SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("ZRECAREPRE");
        SAPbobsCOM.UserTable oUDT2 = sbo_company.UserTables.Item("ZTIPREGPRE");

        bool exito = true;

        try
        {
            // Obtener el valor del EditText
            SAPbouiCOM.EditText oEditText = (SAPbouiCOM.EditText)form.Items.Item("Item11_2").Specific;
            string valueAsString = oEditText.Value;

            oEditText = (SAPbouiCOM.EditText)form.Items.Item("Item11_1").Specific;
            string valueglosaAsString = oEditText.Value;

            if (string.IsNullOrEmpty(valueAsString) || !double.TryParse(valueAsString, out double value) || value == 0)
            {
                // Si el valor es nulo, vacío o 0, mostrar un mensaje y salir
                SBO_Application.StatusBar.SetText("El valor del campo Item11_2 no puede estar vacío o ser 0.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                return;  // Salir de la función para no grabar nada
            }

            // Validar que el valor de la glosa no sea nulo o vacío
            if (string.IsNullOrEmpty(valueglosaAsString))
            {
                // Si el valor de la glosa es nulo o vacío, mostrar un mensaje y salir
                SBO_Application.StatusBar.SetText("El campo de glosa (Item11_1) no puede estar vacío.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                return;  // Salir de la función para no grabar nada
            }


                oUDT2.Code = valueglosaAsString;
                oUDT2.Name = valueglosaAsString;
                if (oUDT2.Add() != 0)
                {
                    exito = false;
                    SBO_Application.StatusBar.SetText(sbo_company.GetLastErrorDescription(), BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }

                oUDT.Name = default;
                oUDT.UserFields.Fields.Item("U_PRE_TIPO").Value = valueglosaAsString;
                oUDT.UserFields.Fields.Item("U_FACTOR").Value = value.ToString();
            
                if (oUDT.Add() != 0)
                {
                    exito = false;
                    SBO_Application.StatusBar.SetText(sbo_company.GetLastErrorDescription(), BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }

        }
        catch (Exception ex)
        {
            exito = false;
            SBO_Application.StatusBar.SetText($"Error al agregar nuevo registro: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
        }

        SAPbouiCOM.Item oItem = form.Items.Item("OG_F11");
        SAPbouiCOM.Grid oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

        try
        {
            for (int i = 0; i < oGrid.Rows.Count; i++)
            {
                // Obtener los valores de cada columna en la fila actual
                string id = oGrid.DataTable.GetValue("Id", i).ToString();  // Reemplaza "ColumnaID" con el nombre real de la columna
                string valor1 = oGrid.DataTable.GetValue("Tipo", i).ToString();  // Reemplaza con el nombre real de la columna
                string valor2 = oGrid.DataTable.GetValue("Factor", i).ToString();  // Reemplaza con el nombre real de la columna

                // Verificar si el registro ya existe en la tabla
                if (oUDT.GetByKey(id))
                {
                    // Actualizar los campos en la tabla de usuario
                    oUDT.UserFields.Fields.Item("U_PRE_TIPO").Value = valor1;  // Reemplaza "U_Valor1" con el campo real de la tabla de usuario
                    oUDT.UserFields.Fields.Item("U_FACTOR").Value = valor2;  // Reemplaza "U_Valor2" con el campo real de la tabla de usuario

                    // Actualizar el registro en la base de datos
                    int updateResult = oUDT.Update();
                    if (updateResult != 0)
                    {
                        exito = false;
                        string errorMessage = sbo_company.GetLastErrorDescription();
                        SBO_Application.StatusBar.SetText($"Error al actualizar el registro con ID {id}: {errorMessage}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    }
                }
                else
                {
                    exito = false;
                    SBO_Application.StatusBar.SetText($"Registro con ID {id} no encontrado en la tabla.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
            }
        }
        catch (Exception ex)
        {
            exito = false;
            SBO_Application.StatusBar.SetText($"Error al recorrer la grilla y actualizar los datos: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }

        // Mensaje final indicando el éxito o fracaso de la operación
        if (exito)
        {
            SBO_Application.StatusBar.SetText("Los valores han sido actualizados correctamente", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
        }
    }


    private static void GrabarGrillaOG_F12(
        Dictionary<string, Modificacion> valoresModificados,
        SAPbouiCOM.Application SBO_Application,
        SAPbobsCOM.Company sbo_company,
    SAPbouiCOM.Form form)
{
    bool exito = true;
    UserTable oUDT = sbo_company.UserTables.Item("ZIMADME");
    CultureInfo culturaUS = new("en-US"); // ✅ miles = ',', decimales = '.'

    try
    {
        //------------------------------------------------------------
        // 1️⃣ AGREGAR NUEVO REGISTRO DESDE Item12_1
        //------------------------------------------------------------
        try
        {
            EditText oEditText = (EditText)form.Items.Item("Item12_1").Specific;
            string valueAsString = oEditText.Value.Trim();

              
            if (!string.IsNullOrEmpty(valueAsString))
            {
                if (double.TryParse(valueAsString, NumberStyles.Any, culturaUS, out double value) && value > 0)
                {
                        if (value > 0)
                        {
                            oUDT.Name = DATOSPUBLICOS.CT_MESES.ToString();
                            oUDT.UserFields.Fields.Item("U_MES").Value = DATOSPUBLICOS.CT_MESES;
                            oUDT.UserFields.Fields.Item("U_MONEDA").Value = "USD";
                            oUDT.UserFields.Fields.Item("U_MONTO").Value = value.ToString("0.00", culturaUS); // ✅ formato americano
                            oUDT.UserFields.Fields.Item("U_ACTIVO").Value = "S";

                            int result = oUDT.Add();
                            if (result != 0)
                            {
                                exito = false;
                                string error = sbo_company.GetLastErrorDescription();
                                SBO_Application.StatusBar.SetText(
                                    $"Error al agregar registro: {error}",
                                    BoMessageTime.bmt_Short,
                                    BoStatusBarMessageType.smt_Error
                                );
                            }
                            else
                            {
                                SBO_Application.StatusBar.SetText(
                                    $"Monto agregado correctamente: {value.ToString("N2", culturaUS)}",
                                    BoMessageTime.bmt_Short,
                                    BoStatusBarMessageType.smt_Success
                                );
                            }
                        }
                }
                else
                {
                    exito = false;
                    SBO_Application.StatusBar.SetText(
                        "El valor ingresado no es válido. Use formato US (1,234.56).",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error
                    );
                }
            }
        }
        catch (Exception ex)
        {
            exito = false;
            SBO_Application.StatusBar.SetText(
                $"Error al crear nuevo registro: {ex.Message}",
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Error
            );
        }

        //------------------------------------------------------------
        // 2️⃣ ACTUALIZAR / ELIMINAR REGISTROS EXISTENTES
        //------------------------------------------------------------
        foreach (var kv in valoresModificados)
        {
            Modificacion mod = kv.Value;

            string id = mod.Id?.Trim();
            string tipo = mod.Tipo?.Trim().ToUpperInvariant();
            string valor = mod.Valor?.Trim() ?? "";

            if (string.IsNullOrEmpty(id))
                {
                    continue;
                }

                try
            {
                if (!oUDT.GetByKey(id))
                    {
                        continue;
                    }

                    switch (tipo)
                {
                    case "VALOR":
                    case "U_MONTO":
                        if (double.TryParse(valor, NumberStyles.Any, culturaUS, out double monto))
                        {
                            oUDT.UserFields.Fields.Item("U_MONTO").Value =
                                monto.ToString("0.00", culturaUS);
                            if (oUDT.Update() != 0)
                            {
                                exito = false;
                                string error = sbo_company.GetLastErrorDescription();
                                SBO_Application.StatusBar.SetText(
                                    $"Error al actualizar U_MONTO (ID {id}): {error}",
                                    BoMessageTime.bmt_Short,
                                    BoStatusBarMessageType.smt_Error
                                );
                            }
                        }
                        else
                        {
                            exito = false;
                            SBO_Application.StatusBar.SetText(
                                $"Valor inválido en U_MONTO (ID {id}): {valor}",
                                BoMessageTime.bmt_Short,
                                BoStatusBarMessageType.smt_Error
                            );
                        }
                        break;

                    case "ACTIVO":
                    case "U_ACTIVO":
                        string estado = valor.Equals("Y", StringComparison.OrdinalIgnoreCase) ? "S" : "N";
                        oUDT.UserFields.Fields.Item("U_ACTIVO").Value = estado;
                        if (oUDT.Update() != 0)
                        {
                            exito = false;
                            string error = sbo_company.GetLastErrorDescription();
                            SBO_Application.StatusBar.SetText(
                                $"Error al actualizar U_ACTIVO (ID {id}): {error}",
                                BoMessageTime.bmt_Short,
                                BoStatusBarMessageType.smt_Error
                            );
                        }
                        break;

                    case "ELIMINAR":
                    case "U_ELIMINAR":
                        if (!string.IsNullOrEmpty(id))
                        {
                            if (oUDT.Remove() != 0)
                            {
                                exito = false;
                                string error = sbo_company.GetLastErrorDescription();
                                SBO_Application.StatusBar.SetText(
                                    $"Error al eliminar registro (ID {id}): {error}",
                                    BoMessageTime.bmt_Short,
                                    BoStatusBarMessageType.smt_Error
                                );
                            }
                        }
                        break;

                    default:
                        SBO_Application.StatusBar.SetText(
                            $"Campo de modificación no reconocido: {mod.Tipo}",
                            BoMessageTime.bmt_Short,
                            BoStatusBarMessageType.smt_Warning
                        );
                        break;
                }
            }
            catch (Exception ex)
            {
                exito = false;
                SBO_Application.StatusBar.SetText(
                    $"Error procesando registro ID {id}: {ex.Message}",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error
                );
            }
        }

        //------------------------------------------------------------
        // 3️⃣ LIMPIAR Y NOTIFICAR
        //------------------------------------------------------------
        valoresModificados.Clear();

        if (exito)
        {
            SBO_Application.StatusBar.SetText(
                "✅ Los valores de la grilla OG_F12 fueron actualizados correctamente (formato US).",
                BoMessageTime.bmt_Short,
                BoStatusBarMessageType.smt_Success
            );
        }
    }
    catch (Exception ex)
    {
        SBO_Application.StatusBar.SetText(
            $"Error general en GrabarGrillaOG_F12: {ex.Message}",
            BoMessageTime.bmt_Short,
            BoStatusBarMessageType.smt_Error
        );
    }
}



private static void GrabarGrillaOG_F13(
    Dictionary<string, Modificacion> valoresModificados,
    SAPbouiCOM.Application SBO_Application,
    SAPbobsCOM.Company sbo_company)
    {
        try
        {
            bool exito = true;

            // Tabla de usuario donde se almacenan las cuentas de cartas de crédito
            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("ZTCTACARCRE");

            // Recordset para operaciones SQL directas (opcional)
            SAPbobsCOM.Recordset oRecordset =
                (SAPbobsCOM.Recordset)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            //------------------------------------------------------------
            // 1️⃣ Iterar los registros modificados
            //------------------------------------------------------------
            foreach (var fila in valoresModificados)
            {
                string key = fila.Key; // clave compuesta (Form13_ID_Cuenta)
                Modificacion modificacion = fila.Value;

                string id = modificacion.Id?.Trim() ?? "0";
                string tipo = modificacion.Tipo?.Trim() ?? "";
                string valor = modificacion.Valor?.Trim()?.Replace("Y", "S") ?? "N";
                string cuenta = modificacion.Cuenta?.Trim() ?? "";

                try
                {
                    switch (tipo.ToUpperInvariant())
                    {
                        //------------------------------------------------
                        // ➕ Agregar nueva cuenta de carta de crédito
                        //------------------------------------------------
                        case "AGREGAR":
                        case "U_AGREGAR":
                            if (id == "0" || string.IsNullOrEmpty(id))
                            {
                                oUDT.Name = "Default";
                                oUDT.UserFields.Fields.Item("U_CUENTA").Value = cuenta;
                                oUDT.UserFields.Fields.Item("U_ACTIVO").Value = valor;

                                int result = oUDT.Add();
                                if (result != 0)
                                {
                                    string error = sbo_company.GetLastErrorDescription();
                                    SBO_Application.StatusBar.SetText(
                                        $"Error al agregar registro (Cuenta {cuenta}): {error}",
                                        SAPbouiCOM.BoMessageTime.bmt_Short,
                                        SAPbouiCOM.BoStatusBarMessageType.smt_Error
                                    );
                                    exito = false;
                                }
                                else
                                {
                                    SBO_Application.StatusBar.SetText(
                                        $"Cuenta {cuenta} agregada correctamente",
                                        SAPbouiCOM.BoMessageTime.bmt_Short,
                                        SAPbouiCOM.BoStatusBarMessageType.smt_Success
                                    );
                                }
                            }
                            break;

                        //------------------------------------------------
                        // ✅ Actualizar estado activo/inactivo
                        //------------------------------------------------
                        case "ACTIVO":
                        case "U_ACTIVO":
                            if (oUDT.GetByKey(id))
                            {
                                oUDT.UserFields.Fields.Item("U_ACTIVO").Value = valor;
                                int result = oUDT.Update();
                                if (result != 0)
                                {
                                    string error = sbo_company.GetLastErrorDescription();
                                    SBO_Application.StatusBar.SetText(
                                        $"Error al actualizar U_ACTIVO ({cuenta}): {error}",
                                        SAPbouiCOM.BoMessageTime.bmt_Short,
                                        SAPbouiCOM.BoStatusBarMessageType.smt_Error
                                    );
                                    exito = false;
                                }
                                else
                                {
                                    SBO_Application.StatusBar.SetText(
                                        $"Cuenta {cuenta} actualizada correctamente (Activo = {valor})",
                                        SAPbouiCOM.BoMessageTime.bmt_Short,
                                        SAPbouiCOM.BoStatusBarMessageType.smt_Success
                                    );
                                }
                            }
                            break;

                        //------------------------------------------------
                        // ❌ Eliminar registro
                        //------------------------------------------------
                        case "ELIMINAR":
                        case "U_ELIMINAR":
                            if (!string.IsNullOrEmpty(id) && id != "0")
                            {
                                if (oUDT.GetByKey(id))
                                {
                                    int result = oUDT.Remove();
                                    if (result != 0)
                                    {
                                        string error = sbo_company.GetLastErrorDescription();
                                        SBO_Application.StatusBar.SetText(
                                            $"Error al eliminar registro ({cuenta}): {error}",
                                            SAPbouiCOM.BoMessageTime.bmt_Short,
                                            SAPbouiCOM.BoStatusBarMessageType.smt_Error
                                        );
                                        exito = false;
                                    }
                                    else
                                    {
                                        SBO_Application.StatusBar.SetText(
                                            $"Cuenta {cuenta} eliminada correctamente",
                                            SAPbouiCOM.BoMessageTime.bmt_Short,
                                            SAPbouiCOM.BoStatusBarMessageType.smt_Success
                                        );
                                    }
                                }
                            }
                            break;

                        //------------------------------------------------
                        // 🚫 Tipo no reconocido
                        //------------------------------------------------
                        default:
                            SBO_Application.StatusBar.SetText(
                                $"Tipo no reconocido en Form13: {tipo}",
                                SAPbouiCOM.BoMessageTime.bmt_Short,
                                SAPbouiCOM.BoStatusBarMessageType.smt_Warning
                            );
                            exito = false;
                            break;
                    }
                }
                catch (Exception ex)
                {
                    SBO_Application.StatusBar.SetText(
                        $"Error procesando registro ID {id}: {ex.Message}",
                        SAPbouiCOM.BoMessageTime.bmt_Short,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Error
                    );
                    exito = false;
                }
            }

            //------------------------------------------------------------
            // 2️⃣ Limpieza y mensaje final
            //------------------------------------------------------------
            valoresModificados.Clear();

            if (exito)
            {
                SBO_Application.StatusBar.SetText(
                    "✅ Registros actualizados correctamente en ZTCTACARCRE",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Success
                );
            }
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText(
                $"Error general en GrabarGrillaOG_F13: {ex.Message}",
                SAPbouiCOM.BoMessageTime.bmt_Short,
                SAPbouiCOM.BoStatusBarMessageType.smt_Error
            );
        }
    }

    /*

    private static void GrabarGrillaOG_F10(
    Dictionary<string, Modificacion> valoresModificados,
    SAPbouiCOM.Application SBO_Application,
    SAPbobsCOM.Company sbo_company)
    {
        try
        {
            bool mensaje = true;
            string template = null;

            // Obtener el valor del template solo una vez
            SAPbobsCOM.UserTable oUDT0 = sbo_company.UserTables.Item("ZCONPRED");
            if (oUDT0.GetByKey("1"))
            {
                template = oUDT0.UserFields.Fields.Item("U_PRE_COD_PRD").Value.ToString();
            }

            // Inicializar fuera del bucle
            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("ZREGLAPRE");
            SAPbobsCOM.Recordset oRecordset =
                (SAPbobsCOM.Recordset)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            // Iterar las modificaciones registradas
            foreach (var fila in valoresModificados)
            {
                string key = fila.Key; // Ahora es una clave compuesta, ej: "13_218001"
                Modificacion modificacion = fila.Value;
                string id = modificacion.Id;
                string tipo = modificacion.Tipo;
                string valor = modificacion.Valor?.Trim() ?? "";
                valor = valor.Replace("'", "''"); // Evita errores SQL

                try
                {
                    // Buscar el registro
                    if (oUDT.GetByKey(id))
                    {
                        // Actualizar campos según columna modificada
                        switch (tipo.ToUpperInvariant())
                        {
                            case "TIPO":
                            case "U_TIPO":
                                oUDT.UserFields.Fields.Item("U_TIPO").Value = valor;
                                break;
                            case "NIVEL":
                            case "U_POSICION":
                                oUDT.UserFields.Fields.Item("U_POSICION").Value = valor;
                                break;

                            default:
                                SBO_Application.StatusBar.SetText(
                                    $"Columna no reconocida: {tipo}",
                                    SAPbouiCOM.BoMessageTime.bmt_Short,
                                    SAPbouiCOM.BoStatusBarMessageType.smt_Warning
                                );
                                continue;
                        }

                        // Guardar cambios en ZREGLAPRE
                        int result = oUDT.Update();
                        if (result != 0)
                        {
                            string errorMessage = sbo_company.GetLastErrorDescription();
                            SBO_Application.StatusBar.SetText(
                                $"Error al actualizar registro {id}: {errorMessage}",
                                SAPbouiCOM.BoMessageTime.bmt_Short,
                                SAPbouiCOM.BoStatusBarMessageType.smt_Error
                            );
                            mensaje = false;
                        }

                        // Sincronizar con OFRC
                        if (!string.IsNullOrEmpty(template))
                        {
                            string query = $@"
                            UPDATE [OFRC]
                            SET FrgnName = '{valor}'
                            WHERE CatId = '{id}'
                            AND TemplateId = '{template}'";
                            oRecordset.DoQuery(query);
                        }
                    }
                    else
                    {
                        SBO_Application.StatusBar.SetText(
                            $"No se encontró el registro con ID {id} en ZREGLAPRE",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Warning
                        );
                        mensaje = false;
                    }
                }
                catch (Exception ex)
                {
                    SBO_Application.StatusBar.SetText(
                        $"Error procesando registro {id}: {ex.Message}",
                        SAPbouiCOM.BoMessageTime.bmt_Short,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Error
                    );
                    mensaje = false;
                }
            }

            // Limpiar el registro de cambios
            valoresModificados.Clear();

            // Mensaje final
            if (mensaje)
            {
                SBO_Application.StatusBar.SetText(
                    "✅ Valores actualizados correctamente",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Success
                );
            }
        }
        catch (Exception ex)
        {
            SBO_Application.StatusBar.SetText(
                $"Error general en GrabarGrillaOG_F10: {ex.Message}",
                SAPbouiCOM.BoMessageTime.bmt_Short,
                SAPbouiCOM.BoStatusBarMessageType.smt_Error
            );
        }
    }

    */

  


    private static void VerGrillaOG_F11(SAPbouiCOM.Form oForm, SAPbouiCOM.Application sbo_application)
    {
        try
        {
            oForm.Freeze(true);
            oForm.Left = 980;
            oForm.Top = 274;
            oForm.PaneLevel = 3;



            SAPbouiCOM.Item oItem = oForm.Items.Item("OG_F11");
            SAPbouiCOM.Grid oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

            // Limpiar DataTable antes de ejecutar la consulta
            oGrid.DataTable.Clear();

            // Ejecutar la consulta
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_RepartoCostoRemuneraciones");

            // Asegurarse de que hay al menos 3 columnas
            if (oGrid.Columns.Count >= 2)
            {
                // Configurar las primeras dos columnas como no editables
                oGrid.Columns.Item(0).Editable = false;
                oGrid.Columns.Item(1).Editable = false;
                oGrid.Columns.Item(2).Editable = true;
                oGrid.Columns.Item(2).RightJustified = true;
                SAPbouiCOM.EditTextColumn EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(2));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid.ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;

            }
            double totalSuma = 0;
            for (int i = 0; i < oGrid.DataTable.Rows.Count; i++)
            {
                // Obtener el valor de la celda como cadena
                string valorString = oGrid.DataTable.GetValue("Factor", i).ToString();
                // Convertir el valor a un número (double) y agregarlo a la suma total
                if (double.TryParse(valorString, out double valor))
                {
                    totalSuma += valor;
                }
            }

            try
            {
            // Obtener el botón BTF11_1
                SAPbouiCOM.Item oButtonItem = oForm.Items.Item("BTF11_1");  // Obtener el Item del formulario
                SAPbouiCOM.Button oButton = (SAPbouiCOM.Button)oButtonItem.Specific;  // Obtener el control Button

                // Verificar si la suma es exactamente 100
                if (totalSuma == 100)
                {
                    oButtonItem.Enabled = true;  // Activar el botón
                }
                else
                {
                    oButtonItem.Enabled = false;  // Desactivar el botón
                    string mensajeAlerta = totalSuma > 100 ? "La suma es mayor a 100." : "La suma es menor a 100.";
                    sbo_application.StatusBar.SetText($"{mensajeAlerta} El botón ha sido desactivado.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
            }
            catch (Exception ex)
            {
                sbo_application.StatusBar.SetText($"Error al verificar la suma automática: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oGrid.Rows.SelectedRows.Add(0);
        }
        catch (Exception ex)
        {
            sbo_application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }
        finally
        {
            oForm.Freeze(false);
            oForm.Refresh();
        }


    }

    private static void VerGrillaOG_F12(SAPbouiCOM.Form oForm, SAPbouiCOM.Application sbo_application)
    {
        try
        {
            oForm.Freeze(true);
            oForm.Left = 980;
            oForm.Top = 274;
            oForm.PaneLevel = 3;

            SAPbouiCOM.Item oItem = oForm.Items.Item("OG_F12");
            SAPbouiCOM.Grid oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

            // Limpiar DataTable antes de ejecutar la consulta
            oGrid.DataTable.Clear();

            // Ejecutar la consulta
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_ImportesAdicionalesMensuales");

            // Asegurarse de que hay al menos 3 columnas
            if (oGrid.Columns.Count >= 4)
            {
                // Configurar las primeras dos columnas como no editables
                oGrid.Columns.Item(0).Editable = false;
                oGrid.Columns.Item(1).Editable = false;
                oGrid.Columns.Item(2).Editable = false;
                oGrid.Columns.Item(3).Editable = true;
                oGrid.Columns.Item(3).RightJustified = true;
                SAPbouiCOM.EditTextColumn EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(2));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(3));
                EdiColGrid.TitleObject.Sortable = true;

                /*
                SAPbouiCOM.GridColumn oGridColumn2 = oGrid.Columns.Item(1);
                oGridColumn2.Type = BoGridColumnType.gct_ComboBox;
                SAPbouiCOM.ComboBoxColumn oComboBoxColumn = (SAPbouiCOM.ComboBoxColumn)(oGrid.Columns.Item(1));

                for (int i = 1; i <= 12; i++)
                {
                    oComboBoxColumn.ValidValues.Add(i.ToString(), i.ToString());
                    
                }
                */
                SAPbouiCOM.GridColumn oGridColumnCheckBox4 = oGrid.Columns.Item(4);
                oGridColumnCheckBox4.Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                SAPbouiCOM.CheckBoxColumn oCheckBoxColumn4 = (SAPbouiCOM.CheckBoxColumn)(oGrid.Columns.Item(4));
                oCheckBoxColumn4.Editable = true;
                DATOSPUBLICOS.CT_MESES = oGrid.Rows.Count + 0b1;
                for (int i = 0; i < oGrid.Rows.Count; i++)
                {
                     string valorColumna = oGrid.DataTable.GetValue(4, i).ToString(); // Obtener el valor de la columna 3

                    if (valorColumna == "S")
                    {
                        // Activar el checkbox
                        oCheckBoxColumn4.Check(i, true);
                    }
                    else if (valorColumna == "N")
                    {
                        // Desactivar el checkbox
                        oCheckBoxColumn4.Check(i, false);
                    }

                }

                // Preseleccionar la primera fila
    //            oGrid.Rows.SelectedRows.Add(0);
            }
            oGrid.CommonSetting.SeparateLine(4, 0, SAPbouiCOM.BoSeparateLineType.slt_Top, true);
            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
       //     oGrid.Rows.SelectedRows.Add(0);
        }
        catch (Exception ex)
        {
            sbo_application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            oForm.Freeze(false);
        }
        finally
        {
            oForm.Freeze(false);
            oForm.Refresh();
        }


    }


    private static void VerGrillaOG_F13(SAPbouiCOM.Form oForm, SAPbouiCOM.Application sbo_application)
    {
        try
        {
            oForm.Freeze(true);
            oForm.Left = 980;
            oForm.Top = 274;
            oForm.Width = 700;
            oForm.PaneLevel = 3;
            oForm.Items.Item("OG_F13").Width = 650;


            SAPbouiCOM.Item oItem = oForm.Items.Item("OG_F13");
            SAPbouiCOM.Grid oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
     
            // Limpiar DataTable antes de ejecutar la consulta
            oGrid.DataTable.Clear();

            // Ejecutar la consulta
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_AsignaciónCuentasCartasCrédito");

            // Asegurarse de que hay al menos 3 columnas
            if (oGrid.Columns.Count >= 6)
            {
                // Configurar las primeras dos columnas como no editables
                oGrid.Columns.Item(0).Editable = false;
                oGrid.Columns.Item(1).Editable = false;
                oGrid.Columns.Item(2).Editable = false;
                oGrid.Columns.Item(3).Editable = true;
                oGrid.Columns.Item(4).Editable = true;
                SAPbouiCOM.EditTextColumn EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(2));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(3));
                EdiColGrid.TitleObject.Sortable = true;

                SAPbouiCOM.GridColumn oGridColumnCheckBox3 = oGrid.Columns.Item(3);
                oGridColumnCheckBox3.Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                SAPbouiCOM.CheckBoxColumn oCheckBoxColumn3 = (SAPbouiCOM.CheckBoxColumn)(oGrid.Columns.Item(3));
                oCheckBoxColumn3.Editable = true;

                SAPbouiCOM.GridColumn oGridColumnCheckBox4 = oGrid.Columns.Item(4);
                oGridColumnCheckBox4.Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                SAPbouiCOM.CheckBoxColumn oCheckBoxColumn4 = (SAPbouiCOM.CheckBoxColumn)(oGrid.Columns.Item(4));
                oCheckBoxColumn4.Editable = true;

                for (int i = 0; i < oGrid.Rows.Count; i++)
                {
                    string valorColumna = oGrid.DataTable.GetValue(4, i).ToString(); // Obtener el valor de la columna 3

                    if (valorColumna == "S")
                    {
                        // Activar el checkbox
                        oCheckBoxColumn4.Check(i, true);
                    }
                    else if (valorColumna == "N")
                    {
                        // Desactivar el checkbox
                        oCheckBoxColumn4.Check(i, false);
                    }

                }
            


                SAPbouiCOM.GridColumn oGridColumnCheckBox5 = oGrid.Columns.Item(5);
                oGridColumnCheckBox5.Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;
                SAPbouiCOM.CheckBoxColumn oCheckBoxColumn5 = (SAPbouiCOM.CheckBoxColumn)(oGrid.Columns.Item(5));
                oCheckBoxColumn5.Editable = true;


                // Preseleccionar la primera fila
             //   oGrid.Rows.SelectedRows.Add(0);

            }

            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
           oGrid.Rows.SelectedRows.Add(0);
        }
        catch (Exception ex)
        {
            sbo_application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            oForm.Freeze(false);
        }
        finally
        {
           
            oForm.Freeze(false);
            oForm.Refresh();
        }


    }


    





private static void VerGrillaOG_F10(SAPbouiCOM.Form oForm, SAPbouiCOM.Application sbo_application)
    {
        try
        {
            oForm.Freeze(true);
            oForm.Left = 540;
            oForm.Top = 150;
            oForm.PaneLevel = 3;



            SAPbouiCOM.Item oItem = oForm.Items.Item("OG_F10");
            SAPbouiCOM.Grid  oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

            // Limpiar DataTable antes de ejecutar la consulta
            oGrid.DataTable.Clear();

            // Ejecutar la consulta
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_Modelosinformefinanciero");

            // Asegurarse de que hay al menos 3 columnas
            if (oGrid.Columns.Count >= 4)
            {
                // Configurar las primeras dos columnas como no editables
                oGrid.Columns.Item(0).Editable = false;
                oGrid.Columns.Item(1).Editable = false;
                oGrid.Columns.Item(2).Editable = true;
                oGrid.Columns.Item(3).Editable = true;
                oGrid.Columns.Item(4).Editable = false;
                if (DATOSPUBLICOS.usuariosap == "manager")
                {
                    oGrid.Columns.Item(4).Editable = true;
                }
                  
                SAPbouiCOM.EditTextColumn EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(2));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(3));
                EdiColGrid.TitleObject.Sortable = true;
                EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(4));
                EdiColGrid.TitleObject.Sortable = true;

                SAPbouiCOM.GridColumn oGridColumn2 = oGrid.Columns.Item(2);
                oGridColumn2.Type = BoGridColumnType.gct_ComboBox;
                SAPbouiCOM.ComboBoxColumn oComboBoxColumn = (SAPbouiCOM.ComboBoxColumn)(oGrid.Columns.Item(2));
                oComboBoxColumn.ValidValues.Add("Normal", "Normal");
                oComboBoxColumn.ValidValues.Add("Fórmula", "Fórmula");
                oComboBoxColumn.ValidValues.Add("CalculoR", "CalculoR");


                oGridColumn2 = oGrid.Columns.Item(3);
                oGridColumn2.Type = BoGridColumnType.gct_ComboBox;
                oComboBoxColumn = (SAPbouiCOM.ComboBoxColumn)(oGrid.Columns.Item(3));
                for (int i = 1; i <= 50; i++)
                {
                    oComboBoxColumn.ValidValues.Add(i.ToString(), i.ToString());
                }
                // Preseleccionar la primera fila
                oGrid.Rows.SelectedRows.Add(0);

                oGridColumn2 = oGrid.Columns.Item(4);
                oGridColumn2.Type = BoGridColumnType.gct_ComboBox;
                oComboBoxColumn = (SAPbouiCOM.ComboBoxColumn)(oGrid.Columns.Item(4));
                for (int i = 1; i <= 6; i++)
                {
                    oComboBoxColumn.ValidValues.Add(i.ToString(), i.ToString());
                }
                // Preseleccionar la primera fila
                oGrid.Rows.SelectedRows.Add(1);
            }

            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oGrid.Rows.SelectedRows.Add(0);
        }
        catch (Exception ex)
        {
            sbo_application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            oForm.Freeze(false);
        }
        finally
        {
            oForm.Freeze(false);
            oForm.Refresh();
        }


    }


    private static void HandleUDTResult(int result, SAPbobsCOM.Company sbo_company, SAPbouiCOM.Application sbo_application)
    {
        if (result != 0)
        {
            sbo_application.StatusBar.SetText(sbo_company.GetLastErrorDescription(), BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
        }
        else
        {
            sbo_application.StatusBar.SetText("Operacion finalizada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
        }
    }



   

    private void NUEWPERIODOPARAMETROS()
    {

        /*BOTON INICIO*/

        SBO_Application.MessageBox("Iniciando proceso de simulación , puede tardar algunos minutos ......", 1, "Ok", "", "");
        oProgBar = SBO_Application.StatusBar.CreateProgressBar("Generando simulación de predictor de cobranza", 100, false);
        oProgBar.Value = 25;
        try
        {
            oForm.Freeze(true);
            PARAMETRODERECAUDACIONACTIVO();
            DATOSPUBLICOS.CORRELATIVO = Convert.ToInt32(DATOSPUBLICOS.DOCENTRY) + 1;
            ;

            AsignarRecordset();
            SQL = "EXEC SPA13_FS_SimulaDatosHistoricosPredictorNew ";
            rss.DoQuery(SQL);
            int registro = rss.RecordCount;

            decimal MONTOAVG = 0;
            while (!rss.EoF)
            {
                MONTOAVG += Convert.ToDecimal(rss.Fields.Item("% Rec").Value);

                rss.MoveNext();
            }

            if (MONTOAVG != 0)
            {
                string PROMEDIO = Convert.ToString(((Math.Round(MONTOAVG / registro, 2))));
                decimal RESTOT = Math.Round((100 - (MONTOAVG / registro)), 2);


                int RESTOMESES = Convert.ToInt32(DATOSPUBLICOS.MESES);
                decimal RESTOOM = Math.Round((RESTOT / (RESTOMESES - 1)), 2);
                DATOSPUBLICOS.TXT_001 = Convert.ToString(PROMEDIO);

                DATOSPUBLICOS.MAXIMOVALOR = Math.Round(MONTOAVG / registro, 2);
                DATOSPUBLICOS.TXT_002 = Convert.ToString(RESTOT);
                DATOSPUBLICOS.TXT_003 = Convert.ToString(RESTOOM);
            }
            CerrarRecordSet();

            SPA13_FS_SimulacionDatosPredictorXMesesNew(DATOSPUBLICOS.TXT_001, DATOSPUBLICOS.TXT_002, DATOSPUBLICOS.TXT_003, DATOSPUBLICOS.MESES);
        }
        catch (Exception ex)
        { oForm.Freeze(false); }
        finally
        {

            oProgBar.Value = 85;

            /*BOTON GRABAR*/


            oCompService = oCompany.GetCompanyService();
            try
            {
                oCompany.StartTransaction();
                oDocGeneralService = (SAPbobsCOM.GeneralService)oCompService.GetGeneralService("PREC001");
                oDocGeneralData = (SAPbobsCOM.GeneralData)oDocGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                oDocGeneralData.SetProperty("U_CLAVE", System.DateTime.Today.ToString("ddMMyyyy") + "-" + Convert.ToString(DATOSPUBLICOS.CORRELATIVO));
                oDocGeneralData.SetProperty("U_ACTIVO", "S");
                oDocGeneralData.SetProperty("U_MESES", DATOSPUBLICOS.MESES);
                oDocGeneralData.SetProperty("U_PROANUAL", DATOSPUBLICOS.TXT_001.Replace(",", "."));
                oDocGeneralData.SetProperty("U_PROMENSUAL", DATOSPUBLICOS.TXT_003.Replace(",", "."));
                oDocGeneralData.SetProperty("U_DISTRIBUCION", DATOSPUBLICOS.TXT_002.Replace(",", "."));


                oProgBar.Value = 90;
                AsignarRecordset();
                SQL = "EXEC SPA13_FS_CargaDatosHistoricosVentaReal ";
                rss.DoQuery(SQL);
                while (!rss.EoF)
                {
                    oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("ZCALPEHIS");
                    oDocLineGeneralData = oDocLinesCollection.Add();
                    oDocLineGeneralData.SetProperty("U_CLAVE", System.DateTime.Today.ToString("ddMMyyyy") + "-" + Convert.ToString(DATOSPUBLICOS.CORRELATIVO));
                    oDocLineGeneralData.SetProperty("U_MES", Convert.ToString(rss.Fields.Item("MES").Value));
                    oDocLineGeneralData.SetProperty("U_PERIODO", Convert.ToInt32(rss.Fields.Item("PERIODO").Value));
                    oDocLineGeneralData.SetProperty("U_CMES", Convert.ToInt32(rss.Fields.Item("CMES").Value));
                    oDocLineGeneralData.SetProperty("U_CMESA", Convert.ToInt32(rss.Fields.Item("CMESA").Value));
                    oDocLineGeneralData.SetProperty("U_TIPO", Convert.ToString(rss.Fields.Item("TIPO").Value));
                    oDocLineGeneralData.SetProperty("U_MONTO", Convert.ToString(rss.Fields.Item("MONTO").Value));
                    rss.MoveNext();
                }
                CerrarRecordSet();


                AsignarRecordset();
                SQL = "EXEC SPA13_FS_VisualizaTablaPromedioReal;";
                rss.DoQuery(SQL);
                while (!rss.EoF)
                {
                    oDocLinesCollection = (SAPbobsCOM.GeneralDataCollection)oDocGeneralData.Child("ZTFACPE");
                    oDocLineGeneralData = oDocLinesCollection.Add();
                    oDocLineGeneralData.SetProperty("U_Indice", Convert.ToString(rss.Fields.Item("Id").Value));
                    oDocLineGeneralData.SetProperty("U_Dias", Convert.ToInt32(rss.Fields.Item("Dias").Value));
                    oDocLineGeneralData.SetProperty("U_FPSD", Convert.ToString(rss.Fields.Item("% PSD").Value).Replace(",", "."));
                    oDocLineGeneralData.SetProperty("U_FPRD", Convert.ToString(rss.Fields.Item("% PRD").Value).Replace(",", "."));
                    rss.MoveNext();
                }
                oProgBar.Value = 95;
                CerrarRecordSet();
                oDocGeneralService.Add(oDocGeneralData);
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                SBO_Application.MessageBox("Datos actualizados en el sistema", 1, "Ok", "", "");
            }
            catch (Exception ex)
            {
                if (oCompany.InTransaction)
                {
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                }
                MessageBox.Show(ex.ToString());
            }
            finally
            {
                // Liberación de recursos y limpieza de variables
                if (oDocGeneralData != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralData);
                }

                if (oDocGeneralService != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocGeneralService);
                }

                if (oDocLinesCollection != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLinesCollection);
                }

                if (oDocLineGeneralData != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocLineGeneralData);
                }

                oDocLinesCollection = null;
                oDocGeneralData = null;
                oDocLineGeneralData = null;
                oDocGeneralService = null;

                if (DATOSPUBLICOS.CORRELATIVO != 1)
                {
                    PARAMETRODERECAUDACIONBLOQUEAR();
                }
                //  PARAMETRODERECAUDACIONHISTORICO();
                PARAMETRODERECAUDACIONACTIVO();

                // Limpieza de variables globales
                DATOSPUBLICOS.TXT_001 = null;
                DATOSPUBLICOS.TXT_002 = null;
                DATOSPUBLICOS.TXT_003 = null;

                oProgBar.Value = 100;
                oProgBar.Stop();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
                oProgBar = null;
            }
        }
    }


    private void SPA13_FS_SimulacionDatosPredictorXMesesNew(string TXT1, string TXT2, string TXT3, string MESES)
    {
        if (string.IsNullOrEmpty(MESES))
        {
            throw new ArgumentException($"'{nameof(MESES)}' no puede ser nulo ni estar vacío.", nameof(MESES));
        }
        else
        {

            AsignarRecordset();
            SQL = $"EXEC SPA13_FS_SimulacionDatosPredictorXMesesNew '{TXT1}','{TXT3}','{TXT2}','{MESES}'";
            rss.DoQuery(SQL);
            CerrarRecordSet();
        }
    }

    private void LIMPIANDOGRILLA()
    {
        oItem = oForm.Items.Item("GRDATOS");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
     
        oGrid.DataTable.Clear();
            return;
        
    }


    private void CargarAddOn()
    {
        // Simulación de carga del Add-On (puedes reemplazar con tu código de carga real)
        System.Threading.Thread.Sleep(3000); // Simula 3 segundos de espera
    }


    private void MOSTRARDATOSFLUJOSISTEMICO()
    {
      try
        {
           
            LIMPIANDOGRILLA();
            SBO_Application.MessageBox(
            "El proceso ha comenzado. Esto puede tardar algunos minutos dependiendo del volumen de datos. " +
            "Por favor, espere mientras el sistema completa la operación.",
            1, "Ok", "", "");
            oProgBar = SBO_Application.StatusBar.CreateProgressBar("Generando flujo anwo", 100, false);
            oProgBar.Value = 50;

            string PROMEDIOCOBRO = null;
            string PORDISTRIBUIR = null;


            try
            {
                // Mostrar mensaje en la barra de estado de SAP Business One
                SBO_Application.SetStatusBarMessage("Se esta procesando la información, por favor espere...", SAPbouiCOM.BoMessageTime.bmt_Short, false);
                // Aquí va el código para cargar el Add-On
                CargarAddOn();
                SBO_Application.SetStatusBarMessage("Solo falta algunos calculos que debe hacer el sistema para comenzar...", SAPbouiCOM.BoMessageTime.bmt_Medium, false);
                // Una vez finalizada la carga
                CargarAddOn();
                SBO_Application.SetStatusBarMessage("Información generada correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, false);
                
            }
            catch (Exception ex)
            {
                // Si hay algún error, mostrarlo en la barra de estado
                SBO_Application.SetStatusBarMessage("Error al cargar el sistema: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Long, true);
            }

            AsignarRecordset();
            DATOSPUBLICOS.SQL = "EXEC SPA13_FS_ParametrosFlujoSistemico";
            rss.DoQuery(DATOSPUBLICOS.SQL);

            while (!rss.EoF)
            {
                PROMEDIOCOBRO = FormatSAP(rss.Fields.Item("PROMEDIOCOBRO").Value);
                PORDISTRIBUIR = FormatSAP(rss.Fields.Item("PORDISTRIBUIR").Value);
              //  PROMEDIOCOBRO = Convert.ToString(rss.Fields.Item("PROMEDIOCOBRO").Value);
               // PORDISTRIBUIR = Convert.ToString(rss.Fields.Item("PORDISTRIBUIR").Value);
                rss.MoveNext();
            }
         
             string query = string.Format("EXEC SPA13_FS_ResultadoCalculoFlujoSistemico {0}, {1}, '{2}'", PROMEDIOCOBRO, PORDISTRIBUIR, DATOSPUBLICOS.Dolar);
            //string query = $"EXEC SPA13_FLUJOSISTEMICO {promedioCobro},{porDistribuir},'{dolar}'";
         
            oForm.Freeze(true);
            oForm.Items.Item("GRDATOS").Enabled = false;
                
            oItem = oForm.Items.Item("GRDATOS");
            oGrid = (SAPbouiCOM.Grid)oItem.Specific;
            oGrid.DataTable.ExecuteQuery(query);

            if (oGrid.DataTable.IsEmpty)
            {
                oGrid.DataTable.Clear();
                return;
            }
            else
            {
                

                // Configuración de las columnas
                if (oGrid.Columns.Count != 0)
                {
                    oGrid.Columns.Item(oGrid.Columns.Count - 1).Width = 110;
                    oGrid.Columns.Item(0).RightJustified = false;
                    oGrid.Columns.Item(0).Width = 250;

                    var EdiColGrid = (SAPbouiCOM.EditTextColumn)oGrid.Columns.Item(0);
                    EdiColGrid.TitleObject.Sortable = true;

                    // Configurar el estilo de las columnas
                    for (int col = 0; col < oGrid.Columns.Count; col++)
                    {
                        if (col == 1)
                        {
                            // Aplicar color verde a la columna 2 (índice 1)
                            oGrid.Columns.Item(col).RightJustified = true;
                            EdiColGrid = (SAPbouiCOM.EditTextColumn)oGrid.Columns.Item(col);
                            EdiColGrid.TitleObject.Sortable = true;
                        }
                        else if (col >= 2)
                        {
                            oGrid.Columns.Item(col).RightJustified = true;
                            EdiColGrid = (SAPbouiCOM.EditTextColumn)oGrid.Columns.Item(col);
                            EdiColGrid.TitleObject.Sortable = true;
                        }
                        else if (col >= 4)
                        {
                            // Configurar las columnas a partir de la columna 4 (índice 3) a blanco
                            oGrid.Columns.Item(col).RightJustified = true;
                            EdiColGrid = (SAPbouiCOM.EditTextColumn)oGrid.Columns.Item(col);
                            EdiColGrid.TitleObject.Sortable = true;
                        }
                    }

                    int celeste = (0) + (191 * 256) + (255 * 65536);
                    //     int colorPersonalizado = 9885242;
                    //int colorPersonalizado = 9440777;
                    int ROSADO = 10033407;
                    int Amarillo = 10092543;
                    int colorPlomoAzulado = 9260084;
                    int colorCelesteClaro = 16770774;
                    // Aplicar el color de fondo a las celdas de acuerdo a la columna
                    for (int row = 0; row < oGrid.Rows.Count; row++)
                    {
                        for (int col = 0; col < oGrid.Columns.Count; col++)
                        {

                            if (col == 0)
                            {
                                // Columna 2 (índice 1) - fondo verde
                                oGrid.CommonSetting.SetCellBackColor(row + 1, col + 1, celeste);
                            }
                            else if (col == 1)
                            {
                                // Columna 2 (índice 1) - fondo verde
                              oGrid.CommonSetting.SetCellBackColor(row + 1, col + 1, greenColor);
                            }
                            else if (col >= 3)
                            {
                                // Columnas a partir de la columna 4 (índice 3) - fondo blanco
                                oGrid.CommonSetting.SetCellBackColor(row + 1, col + 1, colorCelesteClaro);
                            }
                            else
                            {
                                // Columna 1 (índice 0) - fondo normal (sin cambios)
                                oGrid.CommonSetting.SetCellBackColor(row + 1, col + 1, grayColorclaro); // Puedes ajustar el color si es necesario
                            }
                        }
                    }


                }
            }
           
            

        

            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        }
        catch (Exception ex)
        {
            oForm.Freeze(false);
            oForm.Refresh();
        }
        finally
        {

           
            oForm.Freeze(false);
            oForm.Refresh();

            oProgBar.Value = 100;
            oProgBar.Stop();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oProgBar);
            SBO_Application.MessageBox("✅ Proceso finalizado", 1, "Ok", "", "");
        }

    }

    // Función para mostrar el formulario de progreso
    // Mostrar un formulario de progreso
  


    





    // Función para cerrar el formulario de progreso
  

    private void UPDATDATEGCAMBIO(string datakey)
    {

        AsignarRecordset();
        SQL = "EXEC SPA13_FS_ParametroRecaudacionSeleccion '" + datakey + "'";
        rss.DoQuery(SQL);
        if (!rss.EoF)
        {
            oForm.DataSources.UserDataSources.Item("TXTMP").Value = Convert.ToString(rss.Fields.Item("MESES").Value);
            oForm.DataSources.UserDataSources.Item("TXTPC").Value = FormatSAP(rss.Fields.Item("PROANUAL").Value);
            oForm.DataSources.UserDataSources.Item("TXTAD").Value = FormatSAP(rss.Fields.Item("DISTRIBUCION").Value);
            oForm.DataSources.UserDataSources.Item("TXTMR").Value = FormatSAP(rss.Fields.Item("PROMENSUAL").Value);
        }
        CerrarRecordSet();

    }

    private void MOSTRARDATOSDESIMULACION()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("GSIMULAM").Enabled = false;
            oItem = oForm.Items.Item("GSIMULAM");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            string SSSSS = "EXEC SPA13_FS_SimulacionDatosPredictorXMesesNew '" + oForm.DataSources.UserDataSources.Item("TXT_001").Value + "','"
                + oForm.DataSources.UserDataSources.Item("TXT_003").Value + "','" + oForm.DataSources.UserDataSources.Item("TXT_002").Value
                + "','" + oForm.DataSources.UserDataSources.Item("TXT_00").Value
                + "'";
            oGrid.DataTable.ExecuteQuery("EXEC SPA13_FS_SimulacionDatosPredictorXMesesNew '" + oForm.DataSources.UserDataSources.Item("TXT_001").Value + "','"
                + oForm.DataSources.UserDataSources.Item("TXT_003").Value + "','" + oForm.DataSources.UserDataSources.Item("TXT_002").Value
                + "','" + oForm.DataSources.UserDataSources.Item("TXT_00").Value 
                + "'");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));

            if (oGrid.DataTable.IsEmpty)
            {
                oGrid.DataTable.Clear();
                return;
            }
            else
            {
                oItem = oForm.Items.Item("GSIMULAM");
                oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                if (oGrid.Columns.Count != 0)
                {
                    
                    oGrid.Columns.Item(oGrid.Columns.Count - 1).Width = 110;
                    oGrid.Columns.Item(0).RightJustified = false;
                    oGrid.Columns.Item(0).Width = 80;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(0));
                    EdiColGrid.TitleObject.Sortable = true;
                    for (int COL = 1; COL < oGrid.Columns.Count; COL++)
                    {
                        oGrid.Columns.Item(COL).RightJustified = true;
                        EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(COL));
                        EdiColGrid.TitleObject.Sortable = true;
                    }
   
                }
            }
            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        }
        catch (Exception ex)
        { oForm.Freeze(false); }
        finally
        {
            oForm.Freeze(false);
            oForm.Refresh();

        }
    }
    private void PROCESOVALIDARCALCULO()
    {
        oItem = oForm.Items.Item("GACTUAL");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
        decimal SUMARPOR = Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(0).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(1).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(2).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(3).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(4).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(5).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(6).Value).Replace(",", "."));
        SUMARPOR += Convert.ToDecimal(Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(7).Value).Replace(",", "."));

        if (Math.Round(SUMARPOR,0) == 100)
        {
            DATOSPUBLICOS.CAL_EXITO = true;
        }
    }

    


    private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
        if ((pVal.MenuUID == "FormP") & (pVal.BeforeAction == true))
        {
            oForm = oFormC;
            string temp_string = "FormP.xml";
            AddFormXML(ref temp_string);

            oFormC = oForm;
            oFormC.Visible = true;
        }
    }





    private void CerrarRecordSet()
    {
        if (rss != null) //Liberamos el Recordset haya habido o no excepción
        {
            System.Runtime.InteropServices.Marshal.ReleaseComObject(rss);
        }
    }


    public static string GenerateRandomKey(int length)
    {
        using var rng = new RNGCryptoServiceProvider();
        var byteArray = new byte[length];
        rng.GetBytes(byteArray);

        StringBuilder result = new(length);
        foreach (byte b in byteArray)
        {
            // Convertimos el byte en un carácter que está dentro del rango de caracteres alfanuméricos
            result.Append((b % 62).ToString("X2"));
        }

        return result.ToString();
    }



    private void LimpiarGrillas()
    {
        oItem = oForm.Items.Item("G_PRESTO");
        oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
        oGrid.DataTable.Clear();
        oForm.DataSources.UserDataSources.Item("UD14_3").Value = null;
        datos.Clear();
    }

    private void DesBloquearBoton14_6()
    {
        oForm.Items.Item("Item14_6").Enabled = true;
        oForm.Items.Item("Item14_6").Visible = true;
        CEJECUTA = true;
    }


    private void BloquearBoton14_6()
    {
        oForm.Items.Item("Item14_6").Enabled = false;
        oForm.Items.Item("Item14_6").Visible = false;
        CEJECUTA = false;

    }
 

    


    private void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
    {
        switch (EventType)
        {
            case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                System.Environment.Exit(0);
                break;
        }
    }
    /*
    public AddingMenuItems()
        : base()
    {

        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }

        SetFilters();
        AddMenuItems();

        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
    }
    */

    public AddingMenuItems()
    : base()
    {
        // ✅ Forzar configuración regional decimal: punto (.) y miles: coma (,)
        CultureInfo customCulture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        customCulture.NumberFormat.NumberDecimalSeparator = ".";
        customCulture.NumberFormat.NumberGroupSeparator = ",";
        Thread.CurrentThread.CurrentCulture = customCulture;
        Thread.CurrentThread.CurrentUICulture = customCulture;

        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }
        _eventRouter = new EventRouter(SBO_Application, oCompany);
        SetFilters();
        AddMenuItems();

        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
    }

}

