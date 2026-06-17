using System;
using System.Collections.Generic;
using System.Drawing;
using System.Security.Permissions;
using System.Xml.Serialization;
using Newtonsoft.Json;
using SAPbobsCOM;

namespace CostoProducto
{

    public class Variable
    {
        public string Datos = "";
    }

    public static class SAPMenu
    {
        public const string RightClickMenu = "1280";
        public const string New = "1282";
        public const string Find = "1281";
        public const string Refresh = "1304";
        public const string MenuModules = "43520";
        public const string SalesMenu = "2048";
        public const string Cancel = "1284";
        public const string Close = "1286";
        public const string PreviewLayout = "519";
        public const string PreviewLayoutList = "521";
        public const string PrintLayout = "520";
        public const string PrintLayoutList = "522";
    }

    public static class ServiceLayer
    {
        //Url
        public const string Address = "https://<ip>:50000/b1s/v1"; //SERVER HANA

        #region Objetos Nativos

        //Login
        public const string Login = "/Login";

        //Logout
        public const string Logout = "/Logout";

        //Oferta de venta
        public const string PurchaseQuotations = "/PurchaseQuotations";

        //Orden de compra
        public const string PurchaseOrders = "/PurchaseOrders";

        //Entrada Mercaderia por compra
        public const string PurchaseDeliveryNotes = "/PurchaseDeliveryNotes";

        //Factura de compra
        public const string PurchaseInvoices = "/PurchaseInvoices";

        //Nota de credito compra
        public const string PurchaseCreditNotes = "/PurchaseCreditNotes";

        //Nota de credito compra
        public const string PurchaseReturns = "/PurchaseReturns";

        //Oferta de venta
        public const string Quotations = "/Quotations";

        //Nota de venta
        public const string Orders = "/Orders";

        //Factura de venta
        public const string Invoices = "/Invoices";

        //Entrega
        public const string DeliveryNotes = "/DeliveryNotes";

        //Nota de credito
        public const string CreditNotes = "/CreditNotes";

        //Devolucion
        public const string Returns = "/Returns";

        //Transferencia de inventario
        public const string StockTransfers = "/StockTransfers";

        //Socios de negocios
        public const string BusinessPartners = "/BusinessPartners";

        //Actividades
        public const string Activities = "/Activities";

        //Locations
        public const string ActivityLocations = "/ActivityLocations";

        //Articulos
        public const string Items = "/Items";

        //Salida de mercaderia
        public const string InventoryGenExits = "/InventoryGenExits";

        //Entrada de mercaderia
        public const string InventoryGenEntries = "/InventoryGenEntries";

        //Solicitud de traslado
        public const string InventoryTransferRequests = "/InventoryTransferRequests";

        //LoteSAP
        public const string BatchNumberDetails = "/BatchNumberDetails";

        //Orden de Fabricacion
        public const string ProductionOrders = "/ProductionOrders";

        //Draft
        public const string Drafts = "/Drafts";

        //Save Draft Document

        public const string DraftsService_SaveDraftToDocument = "/DraftsService_SaveDraftToDocument";

        //Lista de Materiales
        public const string ProductTrees = "/ProductTrees";

        //Condiciones de pago
        public const string PaymentTermsTypes = "/PaymentTermsTypes";

        #endregion Objetos Nativos

        #region UDOs

        #endregion UDOs

        #region Vistas Analiticas

        #endregion Vistas Analiticas

        public static string GetEquivalencia(SAPbobsCOM.Company sbo_company, string Campo, string Filtro, string Sentido)
        {
            try
            {
                var rs = sbo_company.GetBusinessObject(BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                string sql = "";

                if (Sentido == "SAP")
                {
                    sql = $"select top 1 \"U_B1Value\" from \"@IVS_EQUIVALENCIAS\" where \"U_Campo\"='{Campo}' and \"U_InvasValue\"='{Filtro}'";
                }
                if (Sentido == "WMS")
                {
                    sql = $"select top 1 \"U_InvasValue\" from \"@IVS_EQUIVALENCIAS\" where \"U_Campo\"='{Campo}' and \"U_B1Value\"='{Filtro}'";
                }

                rs.DoQuery(sql);
                if (rs.RecordCount > 0)
                {
                    return rs.Fields.Item(0).Value.ToString();
                }
                else
                {
                    return null;
                }
            }
            catch { return null; }
        }

    }

    public static class DocEle
    {
        public const string FacturaElectronica = "33";
        public const string FacturaNoAfectaElectronica = "34";
        public const string BoletaElectronica = "39";
        public const string BoletaNoAfectaElectronica = "41";
        public const string LiquidacionFacturaElectronica = "43";
        public const string FacturaDeCompraElectronica = "46";
        public const string GuiaDespachoElectronica = "52";
        public const string NotaDebitoElectronica = "56";
        public const string NotaCreditoElectronica = "61";
        public const string FacturaExportacionElectronica = "110";
        public const string NotaDebitoExportacionElectronica = "111";
        public const string NotaCreditoExportacionElectronica = "112";

        public static string[] All = { FacturaElectronica, FacturaNoAfectaElectronica, BoletaElectronica, BoletaNoAfectaElectronica,
                                    LiquidacionFacturaElectronica, FacturaDeCompraElectronica, GuiaDespachoElectronica, NotaDebitoElectronica,
                                    NotaCreditoElectronica, FacturaExportacionElectronica, NotaDebitoExportacionElectronica,
                                    NotaCreditoExportacionElectronica };
    }

    public static class SAPForms
    {
        public const string OfertaVentas = "149";
        public const string PedidoCliente = "139";
        public const string Entrega = "140";
        public const string Devolucion = "180";
        public const string SolicitudAnticipoCliente = "65308";
        public const string FacturaAnticipoCliente = "65300";
        public const string FacturaDeudores = "133";
        public const string FacturaExentaDeudores = "65302";
        public const string NotaDebitoCliente = "65303";
        public const string Boleta = "65304";
        public const string BoletaExenta = "65305";
        public const string FacturaExportacion = "65307";
        public const string NotaCreditoCliente = "179";
        public const string FacturaReservaCliente = "60091";
        public const string FacturaDeudorPago = "60090";

        public const string SolicitudCompra = "1470000200";
        public const string OfertaCompra = "540000988";
        public const string Pedido = "142";
        public const string EntradaMercancias = "143";
        public const string DevolucionMercancias = "182";
        public const string SolicitudAnticipoProveedor = "65309";
        public const string FacturaAnticipoProveedor = "65301";
        public const string FacturaProveedor = "141";
        public const string NotaDebitoProveedor = "65306";
        public const string NotaCreditoProveedor = "181";
        public const string FacturaReservaProveedor = "60092";

        public const string EntradaMercanciasInventario = "721";
        public const string SalidaMercanciasInventario = "720";
        public const string SolicitudTraslado = "1250000940";
        public const string TransferenciaStock = "940";
        public const string Lote = "65053";
        public const string OrdenFabricacion = "65211";

        public static string[] All = { OfertaVentas, PedidoCliente, Entrega, Devolucion, SolicitudAnticipoCliente, FacturaAnticipoCliente, FacturaDeudores, NotaDebitoCliente, Boleta,
                                    FacturaExportacion, NotaCreditoCliente, FacturaReservaCliente,
                                    SolicitudCompra, OfertaCompra, Pedido, EntradaMercancias, DevolucionMercancias, SolicitudAnticipoProveedor, FacturaAnticipoProveedor, FacturaProveedor,
                                    NotaDebitoProveedor, NotaCreditoProveedor,FacturaReservaProveedor,
                                    EntradaMercanciasInventario, SalidaMercanciasInventario, SolicitudTraslado, TransferenciaStock, OrdenFabricacion};

        public static string[] WithFolio = {Entrega, FacturaAnticipoCliente, FacturaDeudores, NotaDebitoCliente, Boleta, BoletaExenta, FacturaExportacion, NotaCreditoCliente,
                                    FacturaReservaCliente, FacturaDeudorPago, FacturaExentaDeudores,
                                    SalidaMercanciasInventario, TransferenciaStock,
                                    DevolucionMercancias, FacturaProveedor};

        public static string[] VentasFolio = {Entrega, FacturaAnticipoCliente, FacturaDeudores, NotaDebitoCliente, Boleta, BoletaExenta, FacturaExportacion, NotaCreditoCliente,
                                    FacturaReservaCliente, FacturaDeudorPago, FacturaExentaDeudores};

        public static string[] InventarioFolio = { SalidaMercanciasInventario, TransferenciaStock };

        public static string[] ComprasFolio = { DevolucionMercancias, FacturaProveedor };
    }

    public static class Colores
    {
        public static int White = (System.Drawing.Color.White.R) | (System.Drawing.Color.White.G << 8) | (System.Drawing.Color.White.B << 16);
        public static int Black = (System.Drawing.Color.Black.R) | (System.Drawing.Color.Black.G << 8) | (System.Drawing.Color.Black.B << 16);
        public static int Blue = (System.Drawing.Color.Blue.R) | (System.Drawing.Color.Blue.G << 8) | (System.Drawing.Color.Blue.B << 16);
        public static int Yellow = (System.Drawing.Color.Yellow.R) | (System.Drawing.Color.Yellow.G << 8) | (System.Drawing.Color.Yellow.B << 16);
        public static int Red = (System.Drawing.Color.Red.R) | (System.Drawing.Color.Red.G << 8) | (System.Drawing.Color.Red.B << 16);
        public static int Green = (System.Drawing.Color.Green.R) | (System.Drawing.Color.Green.G << 8) | (System.Drawing.Color.Green.B << 16);
        public static int Orange = (System.Drawing.Color.Orange.R) | (System.Drawing.Color.Orange.G << 8) | (System.Drawing.Color.Orange.B << 16);
        public static int LightGray = (System.Drawing.Color.LightGray.R) | (System.Drawing.Color.LightGray.G << 8) | (System.Drawing.Color.LightGray.B << 16);
        public static int GreenYellow = (System.Drawing.Color.GreenYellow.R) | (System.Drawing.Color.GreenYellow.G << 8) | (System.Drawing.Color.GreenYellow.B << 16);
    }

    public static class Iconos
    {
        public const string Success = "ARCHIVE_SUCCESS_ICON";
        public const string Error = "SB_ERROR";
        public const string Refresh = "1304_MENU";
    }

    public static class XMLGrid
    {
        [XmlRoot(ElementName = "Column")]
        public class Column
        {
            [XmlAttribute(AttributeName = "Uid")]
            public string Uid { get; set; }

            [XmlAttribute(AttributeName = "Type")]
            public string Type { get; set; }

            [XmlAttribute(AttributeName = "MaxLength")]
            public string MaxLength { get; set; }
        }

        [XmlRoot(ElementName = "Columns")]
        public class Columns
        {
            [XmlElement(ElementName = "Column")]
            public List<Column> Column { get; set; }
        }

        [XmlRoot(ElementName = "Cell")]
        public class Cell
        {
            [XmlElement(ElementName = "ColumnUid")]
            public string ColumnUid { get; set; }

            [XmlElement(ElementName = "Value")]
            public string Value { get; set; }
        }

        [XmlRoot(ElementName = "Cells")]
        public class Cells
        {
            [XmlElement(ElementName = "Cell")]
            public List<Cell> Cell { get; set; }
        }

        [XmlRoot(ElementName = "Row")]
        public class Row
        {
            [XmlElement(ElementName = "Cells")]
            public Cells Cells { get; set; }
        }

        [XmlRoot(ElementName = "Rows")]
        public class Rows
        {
            [XmlElement(ElementName = "Row")]
            public List<Row> Row { get; set; }
        }

        [XmlRoot(ElementName = "DataTable")]
        public class DataTable
        {
            [XmlElement(ElementName = "Columns")]
            public Columns Columns { get; set; }

            [XmlElement(ElementName = "Rows")]
            public Rows Rows { get; set; }

            [XmlAttribute(AttributeName = "Uid")]
            public string Uid { get; set; }
        }
    }

    public static class UserMenu
    {
        public const string MenuPrincipal = "wms.00";
        public static readonly string[] Menu1 = { "wms.01", "Configuracion" };
        public static readonly string[] Menu2 = { "wms.02", "Monitor" };
        public static readonly string[] Menu3 = { "wms.03", "Rutas" };
        public static readonly string[] Menu4 = { "wms.04", "Tipo OS" };
        public static readonly string[] Menu5 = { "wms.05", "Tipo ASN" };
        public static readonly string[] Menu6 = { "wms.06", "Tipo OF" };
        public static readonly string[] Menu7 = { "wms.07", "Ecuacion de inventario" };
        //public static readonly string[] Menu8 = { "wms.08", "Auditoria de movimientos entre WMS-SAP" };
        public static readonly string[] Menu9 = { "wms.09", "Equivalencias" };
        public static readonly string[] Menu10 = { "wms.10", "Ubicaciones Repo" };
    }

    public static class UserObjects
    {
        public partial class Login
        {
            [JsonProperty("usuario")]
            public string Usuario { get; set; }

            [JsonProperty("password")]
            public string Password { get; set; }
        }

        public partial class DetailOs
        {
            [JsonProperty("producto")]
            public string Producto { get; set; }

            [JsonProperty("unidadesOrdenadas")]
            public int UnidadesOrdenadas { get; set; }

            [JsonProperty("nroLote")]
            public string Lote { get; set; }

            [JsonProperty("ubirepo")]
            public string UbiRepo { get; set; }

            //SERIALL Nro Linea
            [JsonProperty("campo01")]
            public string Campo01 { get; set; }
        }

        public partial class DetailOc
        {
            [JsonProperty("sku")]
            public string Sku { get; set; }

            [JsonProperty("unidadesEnviadas")]
            public int UnidadesEnviadas { get; set; }

            [JsonProperty("PackageQuantity")]
            public double PackageQuantity { get; set; }
        }

        public partial class DetailAsn
        {
            [JsonProperty("sku")]
            public string Sku { get; set; }

            [JsonProperty("idLpn")]
            public string IdLpn { get; set; }

            [JsonProperty("undEnv")]
            public int UndEnv { get; set; }
        }

        public partial class HeaderOs
        {
            [JsonProperty("idOs")]
            public string IdOs { get; set; }

            [JsonProperty("sitio")]
            public string Sitio { get; set; }

            [JsonProperty("empresa")]
            public string Empresa { get; set; }

            [JsonProperty("tipoOs")]
            public string TipoOs { get; set; }

            [JsonProperty("fechaPactada")]
            public string FechaPactada { get; set; }

            [JsonProperty("cliente")]
            public string Cliente { get; set; }

            [JsonProperty("nombreCliente")]
            public string NombreCliente { get; set; }

            [JsonProperty("telefonoCliente")]
            public string TelefonoCliente { get; set; }

            [JsonProperty("telefonoCliente2")]
            public string TelefonoCliente2 { get; set; }

            [JsonProperty("direccionCliente")]
            public string DireccionCliente { get; set; }

            [JsonProperty("direccionCliente2")]
            public string DireccionCliente2 { get; set; }

            [JsonProperty("emailCliente")]
            public string EmailCliente { get; set; }

            [JsonProperty("destino")]
            public string Destino { get; set; }

            [JsonProperty("asignParcial")]
            public string AsignParcial { get; set; }

            [JsonProperty("backorder")]
            public string Backorder { get; set; }

            //Glosa documento
            [JsonProperty("campo01")]
            public string Campo01 { get; set; }

            //Id Picking
            [JsonProperty("campo02")]
            public string Campo02 { get; set; }

            //Serviall FechaEntrega
            [JsonProperty("campo03")]
            public string Campo03 { get; set; }

            //Serviall Medio transporte
            [JsonProperty("campo04")]
            public string Campo04 { get; set; }

            //Serviall Comentarios comercial
            [JsonProperty("campo05")]
            public string Campo05 { get; set; }

            [JsonProperty("sitioDestino")]
            public string SitioDestino { get; set; }

            [JsonProperty("listaTipoInsumo")]
            public List<DetailOs> Detail { get; set; }

        }

        public partial class HeaderOc
        {
            [JsonProperty("codigo")]
            public string Codigo { get; set; }

            [JsonProperty("sitio")]
            public string Sitio { get; set; }

            [JsonProperty("proveedor")]
            public string Proveedor { get; set; }

            [JsonProperty("tipo")]
            public string Tipo { get; set; }

            [JsonProperty("descripcion")]
            public string Descripcion { get; set; }

            [JsonProperty("listaDetalle")]
            public List<DetailOc> Detail { get; set; }

        }

        public partial class HeaderAsn
        {
            [JsonProperty("idasn")]
            public string IdASN { get; set; }

            [JsonProperty("sitio")]
            public string Sitio { get; set; }

            [JsonProperty("proveedor")]
            public string Proveedor { get; set; }

            [JsonProperty("tipoAsn")]
            public string TipoASN { get; set; }

            [JsonProperty("ciego")]
            public int Ciego { get; set; } = 1;

            [JsonProperty("chkRecibirCompleto")]
            public int ChkRecibirCompleto { get; set; } = 0;

            [JsonProperty("chkPaletizarRecepcion")]
            public int ChkPaletizarRecepcion { get; set; } = 0;

            [JsonProperty("asncrearendm")]
            public int Asncrearendm { get; set; } = 0;

            [JsonProperty("listaLpnCaja")]
            public List<DetailAsn> Detail { get; set; }

        }

        public partial class HeaderOt
        {
            [JsonProperty("num")]
            public int Num { get; set; }

            [JsonProperty("descripcion")]
            public string Descripcion { get; set; }

            [JsonProperty("sitio")]
            public string Sitio { get; set; }

            [JsonProperty("tipo")]
            public string Tipo { get; set; }
        }
        
        public partial class OtMaster
        {
            [JsonProperty("usuario")]
            public string Usuario { get; set; }

            [JsonProperty("password")]
            public string Password { get; set; }

            [JsonProperty("ordendetrabajo")]
            public HeaderOt Header { get; set; }
        }

        public partial class OsMaster
        {
            [JsonProperty("usuario")]
            public string Usuario { get; set; }

            [JsonProperty("password")]
            public string Password { get; set; }

            [JsonProperty("os")]
            public HeaderOs Header { get; set; }
        }

        public partial class OcMaster
        {
            [JsonProperty("usuario")]
            public string Usuario { get; set; }

            [JsonProperty("password")]
            public string Password { get; set; }

            [JsonProperty("ordenDeCompra")]
            public HeaderOc Header { get; set; }
        }

        public partial class AsnMaster
        {
            [JsonProperty("usuario")]
            public string Usuario { get; set; }

            [JsonProperty("password")]
            public string Password { get; set; }

            [JsonProperty("asn")]
            public HeaderAsn Header { get; set; }
        }

        public partial class Sku
        {
            [JsonProperty("codigo")]
            public string Codigo { get; set; }

            [JsonProperty("nombre")]
            public string Nombre { get; set; }

            [JsonProperty("descripcion")]
            public string Descripcion { get; set; }

            [JsonProperty("empresa")]
            public string Empresa { get; set; }

            [JsonProperty("operativo")]
            public int Operativo { get; set; } = 1;

            [JsonProperty("inventariar")]
            public int Inventariar { get; set; } = 1;

            [JsonProperty("tipoManejoInventario")]
            public string TipoManejoInventario { get; set; } = "LPN";

            [JsonProperty("patron")]
            public string Patron { get; set; }

            [JsonProperty("creacionAut")]
            public int CreacionAut { get; set; } = 0;

            [JsonProperty("trackingTransporte")]
            public int TrackingTransporte { get; set; } = 0;

            [JsonProperty("trackingUsuario")]
            public int TrackingUsuario { get; set; } = 0;

            [JsonProperty("seqAlmacenamiento")]
            public string SeqAlmacenamiento { get; set; }

            [JsonProperty("shelflife")]
            public string Shelflife { get; set; }

            [JsonProperty("volumen")]
            public string Volumen { get; set; }

            [JsonProperty("unidadesPorLpn")]
            public string UnidadesPorLpn { get; set; }

            [JsonProperty("precioPorDefecto")]
            public string PrecioPorDefecto { get; set; }

            [JsonProperty("tipoMoneda")]
            public string TipoMoneda { get; set; }

            [JsonProperty("leerPrecioDesdeCodBarra")]
            public string LeerPrecioDesdeCodBarra { get; set; }

            [JsonProperty("precioDesde")]
            public string PrecioDesde { get; set; }

            [JsonProperty("precioHasta")]
            public string PrecioHasta { get; set; }

            [JsonProperty("pesoBruto")]
            public string PesoBruto { get; set; }

            [JsonProperty("leerPesoBrutoDesdeCodBarra")]
            public string LeerPesoBrutoDesdeCodBarra { get; set; }

            [JsonProperty("brutoDecimales")]
            public string BrutoDecimales { get; set; }

            [JsonProperty("brutoDesde")]
            public string BrutoDesde { get; set; }

            [JsonProperty("brutoHasta")]
            public string BrutoHasta { get; set; }

            [JsonProperty("pesoNeto")]
            public double PesoNeto { get; set; }

            [JsonProperty("leerPesoNetoDesdeCodBarra")]
            public string LeerPesoNetoDesdeCodBarra { get; set; }

            [JsonProperty("netoDecimales")]
            public string NetoDecimales { get; set; }

            [JsonProperty("netoDesde")]
            public string NetoDesde { get; set; }

            [JsonProperty("netoHasta")]
            public string NetoHasta { get; set; }

            [JsonProperty("numLote")]
            public string NumLote { get; set; }

            [JsonProperty("LeerNumeroLoteDesdeCodBarra")]
            public string LeerNumeroLoteDesdeCodBarra { get; set; }

            [JsonProperty("loteDesde")]
            public string LoteDesde { get; set; }

            [JsonProperty("loteHasta")]
            public string LoteHasta { get; set; }

            [JsonProperty("solicitaCostoDm")]
            public string SolicitaCostoDm { get; set; }

            [JsonProperty("costoPP")]
            public string CostoPP { get; set; }

            [JsonProperty("solicitaLote")]
            public int SolicitaLote { get; set; } = 0;

            [JsonProperty("chkSolicitaPeso")]
            public string ChkSolicitaPeso { get; set; }

            [JsonProperty("chkSolicitaPesoEnPicking")]
            public string ChkSolicitaPesoEnPicking { get; set; }

            [JsonProperty("chkAsigCompartida")]
            public string ChkAsigCompartida { get; set; }

            [JsonProperty("CodichkSolicitaFechaVencimiento")]
            public int CodichkSolicitaFechaVencimiento { get; set; } = 0;

            [JsonProperty("chkSolicitaNumPack")]
            public string ChkSolicitaNumPack { get; set; }

            [JsonProperty("Unidad")]
            public string Unidad { get; set; }

            [JsonProperty("chkescanearUnidades")]
            public string ChkescanearUnidades { get; set; }

            [JsonProperty("manejaFechaVencimiento")]
            public int ManejaFechaVencimiento { get; set; } = 0;

            [JsonProperty("cbPack")]
            public string CbPack { get; set; }

            [JsonProperty("undPack")]
            public string UndPack { get; set; }

            [JsonProperty("jerarquia1")]
            public string Jerarquia1 { get; set; }

            [JsonProperty("jerarquia2")]
            public string Jerarquia2 { get; set; }

            [JsonProperty("jerarquia3")]
            public string Jerarquia3 { get; set; }

            [JsonProperty("jerarquia4")]
            public string Jerarquia4 { get; set; }

            [JsonProperty("jerarquia5")]
            public string Jerarquia5 { get; set; }

            [JsonProperty("chkControlarPeso")]
            public int ChkControlarPeso { get; set; } = 0;
        }

        public partial class SkuMaster
        {
            [JsonProperty("usuario")]
            public string Usuario { get; set; }

            [JsonProperty("password")]
            public string Password { get; set; }

            [JsonProperty("sku")]
            public Sku Sku { get; set; }

        }
    }
}
