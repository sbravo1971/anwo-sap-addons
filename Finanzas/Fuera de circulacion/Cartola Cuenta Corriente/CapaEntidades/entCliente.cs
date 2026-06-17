using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace CapaEntidades
{
    public class entCliente
    {
        public string CardCode { get; set; }
        public string U_FECHA { get; set; }
        public string Rut { get; set; }
        public string Nombre { get; set; }
        public Int32 LimiteCredito { get; set; }
        public Int32 Deuda { get; set; }
        public Int32 Documentado { get; set; }
        public Int32 OrdenPendiente { get; set; }
        public Int32 Disponible { get; set; }
        public Int32 PendienteDespacho { get; set; }
        public string Direccion { get; set; }
        public string Ciudad { get; set; }
        public string Comuna { get; set; }
        public string CopiaEmail { get; set; }
        public string Email { get; set; }
        public string Estado { get; set; }
        public string Celular { get; set; }
        public string Phone1 { get; set; }
        public string CondicionPago { get; set; }
        public string Contacto { get; set; }
        public string Estado2 { get; set; }
        public string Origen { get; set; }
        public string Ejecutivo { get; set; }
        public string Giro { get; set; }
        public string Clasificacion { get; set; }
        public string Picture { get; set; }
        public string EjecutivoCobranza { get; set; }
        public string EmailCobranza { get; set; }

        // detalle

        public Int32 DeudaDetalle { get; set; }
        public Int32 Pendiente { get; set; }
        public string NroDocumento { get; set; }
        public string FechaEmision { get; set; }
        public string FechaVencimiento { get; set; }
        public Int32 DiasMora { get; set; }
        public string TipoDocumento { get; set; }
        public Int32 OrdenDentroReporte { get; set; }
        public Int32 NroProrroga { get; set; }
        public string OrdenCompra { get; set; }
        public Int32 Acumulado { get; set; }






    }
}
