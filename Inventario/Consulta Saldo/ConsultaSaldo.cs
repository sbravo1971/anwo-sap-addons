
using System;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing;
using System.Collections;
using System.ComponentModel;

class ConsultaSaldoSAP
{
    public SAPbobsCOM.Message oMessage;
    private SAPbouiCOM.Application SBO_Application;
    private SAPbouiCOM.Form oForm;
    private SAPbouiCOM.Form oFormSaldo;
    private SAPbouiCOM.Form oFormPicture;
    private SAPbouiCOM.Form oFormRegistra;
    private SAPbouiCOM.Form oFormDocumentos;
    private SAPbouiCOM.Form oFormAdicional;
    public SAPbobsCOM.Company oCompany;
    public SAPbobsCOM.MessageHeader oMensajeC;
    public SAPbouiCOM.EventFilters oFilters;
    public SAPbouiCOM.EventFilter oFilter;

    public string s_Picture = null;
    private SAPbouiCOM.Item oItem = null;
    private SAPbouiCOM.Item oItemAux = null;
    private SAPbouiCOM.EditText oEditText = null;
    private SAPbouiCOM.ComboBox oComboBox = null;
    private SAPbouiCOM.ComboBoxColumn oCmbBoxCol = null;
    public SAPbouiCOM.EditTextColumn EdiColGrid = null;
    private SAPbouiCOM.Column oColumn = null;
    private SAPbouiCOM.PictureBox oPicture = null;
    private SAPbouiCOM.Columns oColumns;
    private SAPbouiCOM.Grid oGrid;
    private SAPbouiCOM.Cell oCell;
    private SAPbouiCOM.Matrix oMatrix;
    private SAPbouiCOM.UserDataSource userDS;
    public DateTime FechaDate = DateTime.Now;
    private SAPbouiCOM.Button oButton;
    private SAPbouiCOM.CheckBox oCheckBox;
    //-------------------''''
    private SAPbobsCOM.Recordset rss, rss1 = null;
    public string psSQL, DocNo, Cantidad, s_Mensaje = null;
    private SAPbouiCOM.EditText oText;
    private SAPbouiCOM.Item oItem1 = null;
    private SAPbouiCOM.Grid oGrid1;
    public string s_Estado = null;
    public int ColorVerde, ColorBeige, ColorRojo = 0;
    public string Cliente, NombreCliente = null;
    public string s_CodArticulo, s_DesArticulo, s_FormaCompra, s_Comentario = null;
    public string SQL, SQL1, Empresa = null;
    public int Docentry = 0;
    public bool bloqueo = false;
    //----------------------------------

    public int SetConnectionContext()
    {
        int setConnectionContextReturn = 0;

        SAPbouiCOM.SboGuiApi SboGuiApi;
        SAPbobsCOM.BusinessPartners bp;
        string sConnectionString;
        string cookie;
        string connInfo;
        int ret;
        string errStr;

        sConnectionString = System.Convert.ToString(Environment.GetCommandLineArgs().GetValue(1));

        SboGuiApi = new SAPbouiCOM.SboGuiApi();
        SboGuiApi.Connect(sConnectionString);

        SBO_Application = SboGuiApi.GetApplication(-1);

        oCompany = new SAPbobsCOM.Company();
        cookie = oCompany.GetContextCookie();

        connInfo = SBO_Application.Company.GetConnectionContext(cookie);

        ret = oCompany.SetSboLoginContext(connInfo);
        if (ret != 0)
        {
            System.Windows.Forms.MessageBox.Show("DI Connection failed!");
            oCompany.GetLastError(out ret, out errStr);
            System.Windows.Forms.MessageBox.Show("SetSboLoginContext has failed (Error " + ret.ToString() + ": " + errStr + ")");
            setConnectionContextReturn = 1;
        }
        ret = oCompany.Connect();
        if (ret != 0)
        {
            System.Windows.Forms.MessageBox.Show("DI Connection failed!");
            oCompany.GetLastError(out ret, out errStr);
            System.Windows.Forms.MessageBox.Show("Connect has failed (Error " + ret.ToString() + ": " + errStr + ")");
            setConnectionContextReturn = 1;
        }
        else
        {
            setConnectionContextReturn = 0;
        }
        return setConnectionContextReturn;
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
        catch (Exception ex)
        {
            int temp_int;
            string temp_string;
            oCompany.GetLastError(out temp_int, out temp_string);
            SBO_Application.MessageBox("Failed setting a connection to DI API " + temp_string, 1, "Ok", "", "");
            return false;
        }
    }




    private void SetFilters()
    {
        oFilters = new SAPbouiCOM.EventFilters();
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK);
        oFilter.AddEx("ConsultaSaldo");
        oFilter.AddEx("Adicional");
        oFilter.AddEx("Documentos");
        oFilter.AddEx("Registrar");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);
        oFilter.AddEx("ConsultaSaldo");
        oFilter.AddEx("FormFoto");
        oFilter.AddEx("Documentos");
        oFilter.AddEx("Adicional");
        oFilter.AddEx("Registrar");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);
        oFilter.AddEx("FormFoto");
        oFilter.AddEx("Documentos");
        oFilter.AddEx("Adicional");
        oFilter.AddEx("Registrar");
        oFilter.AddEx("ConsultaSaldo");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED);
        oFilter.AddEx("Documentos");
        oFilter.AddEx("139");
        oFilter.AddEx("169");
        oFilter.AddEx("1210020003");
        oFilter.AddEx("142");
        oFilter.AddEx("179");
        oFilter.AddEx("149");
        oFilter.AddEx("140");
        oFilter.AddEx("180");
        oFilter.AddEx("133");
        oFilter.AddEx("65303");
        oFilter.AddEx("65304");
        oFilter.AddEx("143");
        oFilter.AddEx("182");
        oFilter.AddEx("65309");
        oFilter.AddEx("65301");
        oFilter.AddEx("65300");
        oFilter.AddEx("65306");
        oFilter.AddEx("60092");
        oFilter.AddEx("60091");
        oFilter.AddEx("992");
        oFilter.AddEx("141");
        oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED);
        oFilter.AddEx("frmGrid");
        oFilter.AddEx("Documentos");

        //------------------------------------------

        SBO_Application.SetFilter(oFilters);

    }





    private void AddFormXML(ref string formulario)
    {

        if (formulario == "SaldoBodega.xml")
        {
            if (oFormSaldo != null)
            {
                if (oFormPicture != null)
                {
                    oFormPicture.Close();
                }
                if (oFormRegistra != null)
                {
                    oFormRegistra.Close();
                }

                if (oFormAdicional != null)
                {
                    oFormAdicional.Close();
                }

                if (oFormDocumentos != null)
                {
                    oFormDocumentos.Close();
                }
                oFormSaldo.Close();
            }
        }

        if (formulario == "Documentos.xml")
        {
            if (oFormDocumentos != null)
            {
                oFormDocumentos.Close();
            }
        }


        string Path = System.Windows.Forms.Application.StartupPath;
        //Path = Path.Remove(Path.Length - 9, 9); //comentar al hacer el instalador
        string xmlData;
        System.Xml.XmlDocument oXML = null;
        oXML = new System.Xml.XmlDocument();
        //oXML.Load(Path + formulario);
        oXML.Load(Path + "\\" + formulario);
        xmlData = oXML.InnerXml.ToString();
        SAPbouiCOM.FormCreationParams oCreationPackage1 = null;
        oCreationPackage1 = ((SAPbouiCOM.FormCreationParams)(SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams)));
        oCreationPackage1.XmlData = xmlData;
        oForm = SBO_Application.Forms.AddEx(oCreationPackage1);


        if (formulario == "Documentos.xml")
        {
            Empresa = oCompany.CompanyName;
            oForm.DataSources.UserDataSources.Add("txtnombre", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);

            if (s_Estado == "C")
            {
                oForm.Title = "Documentos de Ventas    " + Empresa + "    Producto :  " + DocNo + "    " + oForm.DataSources.UserDataSources.Item("txtnombre").ValueEx;



            }
            if (s_Estado == "S")
            {
                oForm.Title = "Documentos de Compras   " + Empresa + "    Producto :  " + DocNo + "    " + oForm.DataSources.UserDataSources.Item("txtnombre").ValueEx;
            }

            oItem = oForm.Items.Item("GDocumento");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.ExecuteQuery("EXEC SPA11_CONSULTASALDODOCUMENTOS  '" + s_Estado + "','" + DocNo + "'");
            oItem = oForm.Items.Item("GDocumento");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.Columns.Item(1).Width = 60;
            EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
            EdiColGrid.LinkedObjectType = "17";
        }

        if (formulario == "Registrar.xml")
        {
            oForm.DataSources.UserDataSources.Add("RFechaI", SAPbouiCOM.BoDataType.dt_DATE, 20);
            oForm.DataSources.UserDataSources.Add("txtnomreg", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
            oForm.DataSources.UserDataSources.Add("RProducto", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 40);
            oForm.DataSources.UserDataSources.Add("RCliente", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 40);
            oForm.DataSources.UserDataSources.Add("RNombreC", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
            oForm.DataSources.UserDataSources.Add("RCantidad", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
            oItem = oForm.Items.Item("RFechaI");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "RFechaI");


            oItem = oForm.Items.Item("RProducto");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "RProducto");
            oForm.DataSources.UserDataSources.Item("RProducto").ValueEx = DocNo;


            oItem = oForm.Items.Item("RNombre");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "txtnomreg");
            oForm.DataSources.UserDataSources.Item("txtnomreg").ValueEx = s_DesArticulo;

           


            oItem = oForm.Items.Item("RCliente");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "RCliente");
            oForm.DataSources.UserDataSources.Item("RCliente").ValueEx = Cliente;
           

            oItem = oForm.Items.Item("RNombreC");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "RNombreC");
            oForm.DataSources.UserDataSources.Item("RNombreC").ValueEx = NombreCliente;

            bool btxtcantidad = string.IsNullOrEmpty(Cantidad.Trim());
            if (btxtcantidad)
            {
                Cantidad = "1";
            }
            oItem = oForm.Items.Item("RCantidad");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.DataBind.SetBound(true, "", "RCantidad");
            oForm.DataSources.UserDataSources.Item("RCantidad").ValueEx = Cantidad;
           

            try
            {


                oForm.DataSources.UserDataSources.Item("RFechaI").ValueEx = string.Format("{0:yyyyMMdd}", DateTime.Now);
                
            }
            catch (Exception ex)
            {

            }


            Actulizargrilla();
        }



        if (formulario == "Foto.xml")
        {
            oForm.Title = "Imagen    " + Empresa + "    Producto :  " + DocNo + "    ";
            //Foto
            oItem = oForm.Items.Item("1");
            oPicture = ((SAPbouiCOM.PictureBox)(oItem.Specific));
            oPicture.Picture = s_Picture;

        }

        if (formulario == "Comentario.xml")
        {
            oForm.DataSources.UserDataSources.Add("txtnomc", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);

            oForm.DataSources.UserDataSources.Item("txtnomc").ValueEx = s_DesArticulo;
            oForm.Title = "Información Adicional    " + Empresa + "    Producto :  " + DocNo + "    " + oForm.DataSources.UserDataSources.Item("txtnomc").ValueEx;
            oItem = oForm.Items.Item("Texto");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            oEditText.String = s_Comentario;



            oItem = oForm.Items.Item("GLISTA");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.ExecuteQuery("EXEC SPA11_CONSULTASALDOLISTAPRECIO '" + DocNo + "'");
            oItem = oForm.Items.Item("GLISTA");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.Columns.Item(2).BackColor = ColorBeige;
            oGrid.Columns.Item(2).RightJustified = true;

            oItem = oForm.Items.Item("GKIT");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            oGrid.DataTable.ExecuteQuery("EXEC SPA11_CONSULTASALDOCOMPONENTEKIT '" + DocNo + "'");
            oItem = oForm.Items.Item("GKIT");


        }


        if (formulario == "SaldoBodega.xml")
        {
            try
            {
                oForm.Freeze(true);

                if (oFormSaldo == null)
                {
                    ColorBeige = Color.Beige.R | (Color.Beige.G << 8) | (Color.Beige.B << 16);
                    ColorRojo = Color.Red.R | (Color.Red.G << 8) | (Color.Red.B << 16);
                    ColorVerde = Color.LimeGreen.R | (Color.LimeGreen.G << 8) | (Color.LimeGreen.B << 16);

                    oForm.DataSources.UserDataSources.Add("txtbodusu", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtsn", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtprod", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtnombre", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                    oForm.DataSources.UserDataSources.Add("txtpreciov", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtprecioo", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtformac", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                    oForm.DataSources.UserDataSources.Add("txtgrupo", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                    oForm.DataSources.UserDataSources.Add("txtstock", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtstockk", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtcom", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtsol", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtdispo", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtdispo24", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtdispoh", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 20);
                    oForm.DataSources.UserDataSources.Add("txtglosa", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);
                    oForm.DataSources.UserDataSources.Add("txtimagen", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100);

                    oItem = oForm.Items.Item("txtdispoh");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtdispoh");
                    oItem = oForm.Items.Item("txtdispo24");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtdispo24");
                    oItem = oForm.Items.Item("txtdispo");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtdispo");
                    oItem = oForm.Items.Item("txtsol");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtsol");
                    oItem = oForm.Items.Item("txtcom");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtcom");
                    oItem = oForm.Items.Item("txtstockk");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtstockk");
                    oItem = oForm.Items.Item("txtstock");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtstock");
                    oItem = oForm.Items.Item("txtprod");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtprod");
                    oItem = oForm.Items.Item("txtgrupo");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtgrupo");
                    oItem = oForm.Items.Item("txtnombre");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtnombre");


                    oItem = oForm.Items.Item("txtformac");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtformac");

                    oItem = oForm.Items.Item("txtpreciov");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtpreciov");


                    oItem = oForm.Items.Item("txtprecioo");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    oEditText.DataBind.SetBound(true, "", "txtprecioo");
                  
                  //  oEditText.Value = Proveedor;

                    
                    if (!bloqueo)
                    {
                        oForm.Items.Item("txtpreciov").Visible = true;
                    }
                    else
                    {
                        oForm.Items.Item("txtpreciov").Visible = false;
                    }
                    /*
                    string s_FamArticulo = null;
                    string s_EstArticulo = null;
                    string s_ComArticulo = null;
                    string s_SolArticulo = null;
                    string s_DisArticulo = null;
                    string s_Precioofert = null;
                    string s_Precioventa = null;
                 
                    string s_Unidad = null;
                    string s_Total = null;
                    string s_Acumula = null;
                    string s_Disponible1 = null;
                    string s_Disponible2 = null;
                    string sBodega = "";
                    */
                    int I_Stock = 0;
                    int I_Com = 0;
                    int I_Sol = 0;

                    string usuario = oCompany.UserName;
                    try
                    {
                        AsignarRecordset();
                        SQL = "EXEC SPA11_CONSULTABODPARASALDO '" + usuario + "'";
                        //    
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            rss.MoveFirst();
                            oForm.DataSources.UserDataSources.Item("txtbodusu").ValueEx =  Convert.ToString(rss.Fields.Item("BODEGA").Value);
                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }

                    finally
                    { CerrarRecordSet(); }

                    oItem = oForm.Items.Item("GBodega");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    oGrid.DataTable.ExecuteQuery("EXEC SPA11_CONSULTASALDOXBODEGA '" + DocNo + "'");
                    oItem = oForm.Items.Item("GBodega");
                    oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
                    oGrid.Columns.Item(1).Width = 60;
                    oGrid.Columns.Item(1).RightJustified = true;
                    oGrid.Columns.Item(2).Width = 80;
                    oGrid.Columns.Item(2).RightJustified = true;
                    oGrid.Columns.Item(2).BackColor = 16511180;
                    oGrid.Columns.Item(3).BackColor = 16511180;
                    oGrid.Columns.Item(3).RightJustified = true;
                    oGrid.Columns.Item(4).RightJustified = true;
                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
                    EdiColGrid.TitleObject.Sortable = true;

                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(2));
                    EdiColGrid.TitleObject.Sortable = true;

                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(3));
                    EdiColGrid.TitleObject.Sortable = true;

                    EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(4));
                    EdiColGrid.TitleObject.Sortable = true;
                    try
                    {
                        AsignarRecordset();
                        SQL = "EXEC SPA11_CONSULTASALDODATOSOITM '" + DocNo + "'";
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            rss.MoveFirst();
                         
                            oForm.DataSources.UserDataSources.Item("txtprod").ValueEx = Convert.ToString(rss.Fields.Item("Producto").Value);
                            oForm.DataSources.UserDataSources.Item("txtnombre").ValueEx = Convert.ToString(rss.Fields.Item("Nombre").Value);
                           
                            oForm.DataSources.UserDataSources.Item("txtgrupo").ValueEx = Convert.ToString(rss.Fields.Item("Grupo").Value);
                            
                            oForm.DataSources.UserDataSources.Item("txtcom").ValueEx = Convert.ToString(rss.Fields.Item("Comprometido").Value);
                            if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtcom").ValueEx) <= 0)
                            { oForm.Items.Item("txtcom").ForeColor = ColorRojo; }
                            


                            

                            oForm.DataSources.UserDataSources.Item("txtsol").ValueEx = Convert.ToString(rss.Fields.Item("Solicitado").Value);
                            if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtsol").ValueEx) <= 0)
                            { oForm.Items.Item("txtsol").ForeColor = ColorRojo; }

                            oForm.DataSources.UserDataSources.Item("txtimagen").ValueEx = Convert.ToString(rss.Fields.Item("Foto").Value);


                            oItem = oForm.Items.Item("picture");
                            oPicture = ((SAPbouiCOM.PictureBox)(oItem.Specific));
                            oPicture.Picture = Convert.ToString(rss.Fields.Item("Foto").Value);
                            s_Comentario = Convert.ToString(rss.Fields.Item("UserText").Value);
                         
                            oForm.DataSources.UserDataSources.Item("txtformac").ValueEx = Convert.ToString(rss.Fields.Item("FCompra").Value).ToUpper();

                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }
                    finally
                    {
                        oForm.Items.Item("txtcom").RightJustified = true;
                        oForm.Items.Item("txtsol").RightJustified = true;
                        CerrarRecordSet();
                    }

                    try
                    {
                        AsignarRecordset();
                        SQL = "EXEC SPA11_CONSULTASALDOSTOCKDISPO '" + DocNo + "','" + oForm.DataSources.UserDataSources.Item("txtbodusu").ValueEx + "'";
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            rss.MoveFirst();
                           
                            oForm.DataSources.UserDataSources.Item("txtdispoh").ValueEx = Convert.ToString(rss.Fields.Item("Stock").Value);

                           
                            if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtdispoh").ValueEx) <= 0)
                            { oForm.Items.Item("txtdispoh").ForeColor = ColorRojo; }


                            oForm.Items.Item("txtdispoh").RightJustified = true;
                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }
                    finally
                    {
                        CerrarRecordSet();
                    }

                    try
                    {
                        AsignarRecordset();
                        //Disponible 24
                        SQL = "EXEC SPA11_CONSULTASALDOSTOCKDISPO24 '" + DocNo + "','" + oForm.DataSources.UserDataSources.Item("txtbodusu").ValueEx + "'";
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            rss.MoveFirst();
                            oForm.DataSources.UserDataSources.Item("txtdispo24").ValueEx = Convert.ToString(rss.Fields.Item("Stock").Value);

                            if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtdispo24").ValueEx) <= 0)
                            { oForm.Items.Item("txtdispo24").ForeColor = ColorRojo; }
                            oForm.Items.Item("txtdispo24").RightJustified = true;
                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }
                    finally
                    {
                        CerrarRecordSet();
                    }
                  
                    oForm.DataSources.UserDataSources.Item("txtstock").ValueEx = Convert.ToString(Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtdispoh").ValueEx) + Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtdispo24").ValueEx));


                    if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtstock").ValueEx) <= 0)
                    {
                        oForm.Items.Item("txtstock").ForeColor = ColorRojo;
                    }
                     oForm.Items.Item("txtstock").RightJustified = true;

                    try
                    {
                        AsignarRecordset();
                        //Codigo Moneda
                        SQL = "EXEC SPA11_CONSULTASALDOLISTAADICIONAL '" + DocNo + "'";
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            rss.MoveFirst();
                            oForm.DataSources.UserDataSources.Item("txtpreciov").ValueEx = String.Format("{0:C} ", Convert.ToDecimal(rss.Fields.Item("PrecioL1").Value)).Replace("$", Convert.ToString(rss.Fields.Item("Moneda").Value));
                            oForm.DataSources.UserDataSources.Item("txtprecioo").ValueEx = String.Format("{0:C} ", Convert.ToDecimal(rss.Fields.Item("PrecioL2").Value)).Replace("$", Convert.ToString(rss.Fields.Item("Moneda").Value));
                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }
                    finally
                    {
                        CerrarRecordSet();
                    }

                    try
                    {
                        AsignarRecordset();
                        bool EsKit = false;
                        SQL = "EXEC SPA11_CONSULTASALDOEXISTEKIT '" + DocNo + "'";
                        rss.DoQuery(SQL);
                        if (!rss.EoF)
                        {
                            EsKit = true;
                        }

                        if (EsKit)
                        {
                            try
                            {
                                AsignarRecordset1();

                                SQL1 = "EXEC SPA11_CONSULTASALDOSTOCKKIT '" + DocNo + "','" + oForm.DataSources.UserDataSources.Item("txtbodusu").ValueEx + "'";
                                rss1.DoQuery(SQL1);
                                if (!rss1.EoF)
                                {
                                    rss1.MoveFirst();
                                  
                                    oForm.DataSources.UserDataSources.Item("txtstockk").ValueEx = Convert.ToString(rss1.Fields.Item("Stock").Value);
                                    if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtstockk").ValueEx) <= 0)
                                    { oForm.Items.Item("txtstockk").ForeColor = ColorRojo; }
                                  
                                }
                            }
                            catch (Exception ex)
                            { CerrarRecordSet1(); }
                            finally
                            {
                                CerrarRecordSet1();
                            }
                        }
                        else
                        {
                            oForm.DataSources.UserDataSources.Item("txtstockk").ValueEx = "0";
                           
                        }
                    }
                    catch (Exception ex)
                    { CerrarRecordSet(); }
                    finally
                    {
                        oForm.Items.Item("txtstockk").RightJustified = true;
                        CerrarRecordSet();
                    }

                    oForm.DataSources.UserDataSources.Item("txtdispo").ValueEx = Convert.ToString(Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtstock").ValueEx) + Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtsol").ValueEx) - Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtcom").ValueEx));

                  

                    if (Convert.ToInt32(oForm.DataSources.UserDataSources.Item("txtdispo").ValueEx) <= 0)
                    { oForm.Items.Item("txtdispo").ForeColor = ColorRojo; }

                    oForm.Items.Item("txtdispo").RightJustified = true;

                    oFormSaldo = oForm;
                    oForm.Visible = true;
                }

            }
            catch
            { oForm.Freeze(false); }
            finally
            {
                oForm.Freeze(false); 
            }

        }

        // oForm.Visible = true;
    }

    private void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;
    }

    private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
    {
        BubbleEvent = true;

        // *************************************************************************
        //  BubbleEvent sets the behavior of SAP Business One.
        //  False means that the application will not continue processing this event.
        // *************************************************************************
        BubbleEvent = true;
        SAPbouiCOM.BoEventTypes EventEnum = 0;
        EventEnum = pVal.EventType;
        oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);

        if ((pVal.FormTypeEx == "Documentos") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED) & (pVal.ColUID == "Interno"))
        {

            oItem = oForm.Items.Item("GDocumento");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
            string tipo = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(pVal.Row).Value);
            string Numero = Convert.ToString(oGrid.DataTable.Columns.Item(1).Cells.Item(pVal.Row).Value);
            EdiColGrid = (SAPbouiCOM.EditTextColumn)(oGrid.Columns.Item(1));
            string xxxxxx = Convert.ToString(oGrid.DataTable.Columns.Item(0).Cells.Item(pVal.Row).Value);
            switch (Convert.ToString(xxxxxx))
            {
                case "OV":
                    EdiColGrid.LinkedObjectType = "17";
                    break;

                case "FR":
                    EdiColGrid.LinkedObjectType = "13";
                    break;

                case "Orden de Compra":
                    EdiColGrid.LinkedObjectType = "22";
                    break;

                case "Factura Reserva":
                    EdiColGrid.LinkedObjectType = "18";
                    break;


                case "Solicitud Traslado":
                    EdiColGrid.LinkedObjectType = "1250000001";
                    break;

            }
        }
           

        

        if ((pVal.FormTypeEx == "ConsultaSaldo") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) & (pVal.Before_Action == true))
        {
            oFormSaldo = null;
            if (oFormDocumentos != null)
            {
                oFormDocumentos.Close();
            }

            if (oFormPicture != null)
            {
                oFormPicture.Close();
            }

            if (oFormRegistra != null)
            {
                oFormRegistra.Close();
            }

            if (oFormAdicional != null)
            {
                oFormAdicional.Close();
            }

        }


        if ((pVal.FormTypeEx == "Adicional") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.ItemUID == "Cerrar"))
        {

            oForm.Close();

        }

        if ((pVal.ItemUID == "1000012") & (pVal.FormTypeEx == "ConsultaSaldo") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.Before_Action == true))
        {

            oForm.Close();

        }


        if ((pVal.FormTypeEx == "Comentario") & (pVal.ItemUID == "Cerrar") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK))
        {
            oFormAdicional = null;
        }


        if (((pVal.FormTypeEx == "FormFoto") | (pVal.FormTypeEx == "1210020003") | (pVal.FormTypeEx == "141") | (pVal.FormTypeEx == "169") | (pVal.FormTypeEx == "142") | (pVal.FormTypeEx == "179") | (pVal.FormTypeEx == "149") | (pVal.FormTypeEx == "140") | (pVal.FormTypeEx == "180") | (pVal.FormTypeEx == "133") | (pVal.FormTypeEx == "65303") | (pVal.FormTypeEx == "65304") | (pVal.FormTypeEx == "143") | (pVal.FormTypeEx == "182") | (pVal.FormTypeEx == "65309") | (pVal.FormTypeEx == "65301") | (pVal.FormTypeEx == "65306") | (pVal.FormTypeEx == "60092") | (pVal.FormTypeEx == "992") | (pVal.FormTypeEx == "992")) & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE))
        {
            oFormPicture = null;
        }


        if ((pVal.FormTypeEx == "FormFoto") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD))
        {
            oFormPicture = oForm;
        }


        if (((pVal.FormTypeEx == "Registrar") | (pVal.FormTypeEx == "1210020003") | (pVal.FormTypeEx == "141") | (pVal.FormTypeEx == "169") | (pVal.FormTypeEx == "142") | (pVal.FormTypeEx == "179") | (pVal.FormTypeEx == "149") | (pVal.FormTypeEx == "140") | (pVal.FormTypeEx == "180") | (pVal.FormTypeEx == "133") | (pVal.FormTypeEx == "65303") | (pVal.FormTypeEx == "65304") | (pVal.FormTypeEx == "143") | (pVal.FormTypeEx == "182") | (pVal.FormTypeEx == "65309") | (pVal.FormTypeEx == "65301") | (pVal.FormTypeEx == "65306") | (pVal.FormTypeEx == "60092") | (pVal.FormTypeEx == "992") | (pVal.FormTypeEx == "992")) & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE))
        {
            oFormRegistra = null;
        }


        if ((pVal.FormTypeEx == "Registrar") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD))
        {
            oFormRegistra = oForm;
        }

        if ((pVal.FormTypeEx == "Documentos") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD))
        {
            oFormDocumentos = oForm;
        }

        if ((pVal.FormTypeEx == "Documentos") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE))
        {
            oFormDocumentos = null;
        }

        if ((pVal.FormTypeEx == "Adicional") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD))
        {
            oFormAdicional = oForm;
        }

        if ((pVal.FormTypeEx == "Adicional") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE))
        {
            oFormAdicional = null;
        }


        if ((pVal.FormTypeEx == "ConsultaSaldo") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD) & (pVal.BeforeAction == true))
        {
            //  oFormSaldo = oForm;

        }


        if ((pVal.FormTypeEx == "Registrar") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE))
        {
            oFormRegistra = null;
        }

        if ((pVal.FormTypeEx == "FormFoto") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_CLOSE))
        {
            oFormPicture = null;
        }

        //*****SALDO BODEGA*************************************************************	

        if (((pVal.FormTypeEx == "139") | (pVal.FormTypeEx == "1210020003") | (pVal.FormTypeEx == "141") | (pVal.FormTypeEx == "65300") | (pVal.FormTypeEx == "60091") | (pVal.FormTypeEx == "169") | (pVal.FormTypeEx == "142") | (pVal.FormTypeEx == "179") | (pVal.FormTypeEx == "149") | (pVal.FormTypeEx == "140") | (pVal.FormTypeEx == "180") | (pVal.FormTypeEx == "133") | (pVal.FormTypeEx == "65303") | (pVal.FormTypeEx == "65304") | (pVal.FormTypeEx == "143") | (pVal.FormTypeEx == "182") | (pVal.FormTypeEx == "65309") | (pVal.FormTypeEx == "65301") | (pVal.FormTypeEx == "65306") | (pVal.FormTypeEx == "60092") | (pVal.FormTypeEx == "992") | (pVal.FormTypeEx == "992")) & (pVal.BeforeAction == true) & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED))
        {



            if ((pVal.FormTypeEx == "133") | (pVal.FormTypeEx == "140") | (pVal.FormTypeEx == "139") | (pVal.FormTypeEx == "149") | (pVal.FormTypeEx == "149") | (pVal.FormTypeEx == "180") | (pVal.FormTypeEx == "179") | (pVal.FormTypeEx == "60091") | (pVal.FormTypeEx == "65300") | (pVal.FormTypeEx == "65302") | (pVal.FormTypeEx == "65303") | (pVal.FormTypeEx == "65304") | (pVal.FormTypeEx == "65305") | (pVal.FormTypeEx == "65307") | (pVal.FormTypeEx == "65308"))
            {
                bloqueo = false;
            }
            else
            {
                bloqueo = true;
            }

            DocNo = "";
            int lRow = 0;
            SAPbouiCOM.LinkedButton oLink = null;
            oForm = SBO_Application.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount);
            oItem = oForm.Items.Item(pVal.ItemUID);
            oMatrix = ((SAPbouiCOM.Matrix)(oItem.Specific));
            oColumns = oMatrix.Columns;
            if (pVal.FormTypeEx == "1210020003")
            {
                try
                {
                    oColumn = oColumns.Item("1210000005");
                }
                catch (Exception ex)
                { }
            }
            else
            { oColumn = oColumns.Item("1"); }
            //Captura dato o datos de matrix
            lRow = pVal.Row;
            string sColumna = "";
            sColumna = pVal.ColUID;
            int i = 0;
            if (sColumna == "1")
            {
                oText = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(pVal.Row).Specific;
                DocNo = oText.String;

                oText = (SAPbouiCOM.EditText)oMatrix.Columns.Item("11").Cells.Item(pVal.Row).Specific;
                Cantidad = oText.String;

                if ((DocNo != ""))
                {
                    oLink = ((SAPbouiCOM.LinkedButton)(oColumn.ExtendedObject));
                    oLink.LinkedObject = SAPbouiCOM.BoLinkedObject.lf_None;

                    oItem = oForm.Items.Item("4");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    Cliente = oEditText.Value;

                    oItem = oForm.Items.Item("54");
                    oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
                    NombreCliente = oEditText.Value;

                    // oForm = oFormSaldo;
                    string temp_string = "SaldoBodega.xml";
                    AddFormXML(ref temp_string);



                }
            }
            else
            {
                oText = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1210000005").Cells.Item(pVal.Row).Specific;
                DocNo = oText.String;
                if ((DocNo != ""))
                {
                    oLink = ((SAPbouiCOM.LinkedButton)(oColumn.ExtendedObject));
                    oLink.LinkedObject = SAPbouiCOM.BoLinkedObject.lf_None;
                    string temp_string = "SaldoBodega.xml";
                    AddFormXML(ref temp_string);
                    oFormSaldo = oForm;
                    oForm.Visible = true;

                }
            }
        }




        if ((pVal.FormTypeEx == "Registrar") & (pVal.ItemUID == "BRegistro") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.Before_Action == true))
        {

            Leerdatos();
            oItem = oForm.Items.Item("RGlosa");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            string Glosa = oEditText.Value;
            Glosa = Glosa.ToUpper();
            oItem = oForm.Items.Item("RTelefono");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            string Telefono = oEditText.Value;

            oItem = oForm.Items.Item("REmail");
            oEditText = ((SAPbouiCOM.EditText)(oItem.Specific));
            string Email = oEditText.Value;

            try
            {
                SAPbobsCOM.UserTable sboTable = (SAPbobsCOM.UserTable)oCompany.UserTables.Item("REGISTROA");
                sboTable.Code = Convert.ToString(Docentry);
                sboTable.Name = Convert.ToString(Docentry);
                sboTable.UserFields.Fields.Item("U_Producto").Value = DocNo;
                sboTable.UserFields.Fields.Item("U_Cliente").Value = Cliente;
                sboTable.UserFields.Fields.Item("U_Cantidad").Value = Cantidad;
                sboTable.UserFields.Fields.Item("U_Fecha").Value = FechaDate;
                sboTable.UserFields.Fields.Item("U_Glosa").Value = Glosa;
                sboTable.UserFields.Fields.Item("U_Telefono").Value = Telefono;
                sboTable.UserFields.Fields.Item("U_Email").Value = Email;
                int ErrCode = sboTable.Add();
                if (ErrCode != 0)
                {
                    MessageBox.Show("No se pudo grabar el registro intentelo nuevamente: ");
                }
                else
                {
                    Actulizargrilla();
                }


            }
            catch (Exception ex)
            {
                int lRetCode = oCompany.Connect();

                MessageBox.Show("Aqui Nombre de evento: " + ex.Message);
            }
        }


        if ((pVal.FormTypeEx == "ConsultaSaldo") & (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK) & (pVal.Before_Action == true))
        {

            if ((pVal.ItemUID == "btninfoadi") & (pVal.Before_Action == true))
            {
                s_DesArticulo = oForm.DataSources.UserDataSources.Item("txtnombre").ValueEx;
                string temp_string1 = "Comentario.xml";
                AddFormXML(ref temp_string1);
                
                //aqui va
            }

            if ((pVal.ItemUID == "btnregis") & (pVal.Before_Action == true))
            {
                s_DesArticulo = oForm.DataSources.UserDataSources.Item("txtnombre").ValueEx;
                string temp_string2 = "Registrar.xml";
                AddFormXML(ref temp_string2);
            }


            if ((pVal.ItemUID == "picture") & (pVal.Before_Action == true))
            {
                try
                {
                    if (oFormPicture != null)
                    {
                        oFormPicture.Close();
                    }
                    else
                    { s_Picture = oForm.DataSources.UserDataSources.Item("txtimagen").ValueEx; }
                }
                catch { }
                string temp_string2 = "Foto.xml";
                AddFormXML(ref temp_string2);
            }




            if ((pVal.ItemUID == "GBodega") & (pVal.ColUID != "RowsHeader") & (pVal.Row != -1))
            {
                if ((pVal.ColUID == "Comprometido"))
                {
                    s_Estado = "C";
                    string temp_string4 = "Documentos.xml";
                    AddFormXML(ref temp_string4);
                }
                if (pVal.ColUID == "Solicitado")
                {
                    s_Estado = "S";
                    string temp_string4 = "Documentos.xml";
                    AddFormXML(ref temp_string4);

                }
            }

        }
        //*****FIN SALDO BODEGA***************************************************
    }


    public ConsultaSaldoSAP()
        : base()
    {

        //*************************************************************
        // set SBO_Application with an initialized application object
        //*************************************************************

        if (!(Conectar()))
        {
            SBO_Application.MessageBox("Failed setting a connection to DI API", 1, "Ok", "", "");
            System.Environment.Exit(0); //  Terminating the Add-On Application
        }
        SetFilters();
        SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
        SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
        if (s_Mensaje == "Ingreso")
        {

        }

    }


    private void Actulizargrilla()
    {
        try
        {
            oForm.Freeze(true);
            oForm.Items.Item("GRegistrar").AffectsFormMode = true;
            oForm.Items.Item("GRegistrar").Enabled = false;
            oItem = oForm.Items.Item("GRegistrar");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));


            oGrid.DataTable.ExecuteQuery("EXEC SPA11_CONSULTASALDOREGISTROOTABLAUSER '" + DocNo + "'");
            oItem = oForm.Items.Item("GRegistrar");
            oGrid = ((SAPbouiCOM.Grid)(oItem.Specific));
          
        }

        catch (Exception ex)
        {
            oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
            oForm.Freeze(false);
        }

        finally
        {
        }
        oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Auto;
        oForm.Freeze(false);

    }
    private void Leerdatos()
    {
        try
        {
            AsignarRecordset();
            Docentry = 0;

            SQL = "EXEC SPA11_CONSULTASALDOCORRELATIVOTABLAUSER " ;
            rss.DoQuery(SQL);

            if (!rss.EoF)
            {
                Docentry = Convert.ToInt32(rss.Fields.Item("Ultimo").Value);
            }
            else
            {
                Docentry = 0;
            }
            Docentry++;
        }
        catch (Exception ex)
        {
            CerrarRecordSet();
        }
        finally
        { CerrarRecordSet(); }
    }


    private void AsignarRecordset1()
    {
        rss1 = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
        SQL1 = null;
    }

    private void CerrarRecordSet1()
    {
        if (rss1 != null) //Liberamos el Recordset haya habido o no excepción
            System.Runtime.InteropServices.Marshal.ReleaseComObject(rss1);
    }

    private void AsignarRecordset()
    {
        rss = ((SAPbobsCOM.Recordset)(oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)));
        SQL = null;
    }

    private void CerrarRecordSet()
    {
        if (rss != null) //Liberamos el Recordset haya habido o no excepción
            System.Runtime.InteropServices.Marshal.ReleaseComObject(rss);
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
}
