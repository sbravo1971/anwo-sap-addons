using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using CapaEntidades;
using System.Runtime.ConstrainedExecution;

namespace CapaDatos
{
    public class daoCliente
    {
        public static List<entCliente> cargaClientes2()
        {
            SqlCommand cmd = null;
            SqlDataReader dr = null;
            List<entCliente> clientes = null;

            try
            {
                Conexion cn = new Conexion();
                SqlConnection cnx = cn.conectar();
                cmd = new SqlCommand("SPW13_SELECCIONCARTOLAMASIVO", cnx);
                cmd.CommandType = CommandType.StoredProcedure;
                cnx.Open();
                dr = cmd.ExecuteReader();
                clientes = new List<entCliente>();
                while (dr.Read())
                {
                    entCliente cli = new entCliente();
                    cli.CardCode = dr["CARDCODE"].ToString();
                    cli.U_FECHA = dr["U_FECHA"].ToString();
                    clientes.Add(cli);
                }
                cnx.Dispose();
            }

            catch (Exception e)
            {
                clientes = null;
            }
            finally
            {
                cmd.Connection.Close();

            }
            return clientes;
        }
        public DataTable cargaClientes()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter();
            //ConexionTest cn = new ConexionTest();
            Conexion cn = new Conexion();
            SqlConnection cnx = cn.conectar();
            cnx.Open();
            SqlCommand cmd = new SqlCommand("SPW13_SELECCIONCARTOLAMASIVO", cnx);
            cmd.CommandType = CommandType.StoredProcedure;
            adapter.SelectCommand = cmd;
            adapter.Fill(dt);
            cnx.Close();
            return dt;
        }

        public static entCliente buscaClienteUnico(String cardcode)
        {
            entCliente cli = null;
            SqlCommand cmd = null;
            SqlDataReader dr = null;

            try
            {
                Conexion cn = new Conexion();
                SqlConnection cnx = cn.conectar();
                cmd = new SqlCommand("SPA10_DATOSSOCIONEGOCIO", cnx);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@CARDCODE", cardcode);
                cnx.Open();
                dr = cmd.ExecuteReader();
                cli = new entCliente();
                dr.Read();
                cli.CardCode = dr["CARDCODE"].ToString();
                cli.Rut = dr["RUT"].ToString();
                cli.Nombre = dr["NOMBRE"].ToString();
                cli.Giro = dr["GIRO"].ToString();
                cli.Deuda = Convert.ToInt32(dr["Deuda"]);
                cli.LimiteCredito = Convert.ToInt32(dr["Limite de Credito"]);
                cli.Deuda = Convert.ToInt32(dr["Deuda"]);
                cli.Documentado = Convert.ToInt32(dr["Documentado"]);
                cli.OrdenPendiente = Convert.ToInt32(dr["Orden Pendiente"]);
                cli.Disponible = Convert.ToInt32(dr["Disponible"]);
                cli.PendienteDespacho = Convert.ToInt32(dr["Pendiente de Despacho"]);
                cli.Direccion = dr["Direccion"].ToString();
                cli.Ciudad = dr["Ciudad"].ToString();
                cli.Comuna = dr["Comuna"].ToString();
                cli.CopiaEmail = dr["CopiaEmail"].ToString();
                cli.Email = dr["E_mail"].ToString();
                cli.Estado = dr["Estado"].ToString();
                cli.Celular = dr["Celular"].ToString();
                cli.Phone1 = dr["Phone1"].ToString();
                cli.CondicionPago = dr["Condicion Pago"].ToString();
                cli.Contacto = dr["Contacto"].ToString();
                cli.Estado2 = dr["ESTADO"].ToString();
                cli.Origen = dr["Origen"].ToString();
                cli.Ejecutivo = dr["Ejecutivo"].ToString();
                cli.Clasificacion = dr["Clasificacion"].ToString();
                cli.Picture = dr["Picture"].ToString();
                cli.EjecutivoCobranza = dr["EJECOBRANZA"].ToString();
                cli.EmailCobranza = dr["EMAILCOBRANZA"].ToString();


            }
            catch (Exception e)
            {
                cli = null;
            }
            finally
            {
                cmd.Connection.Close();
            }
            return cli;
        }

        public static List<entCliente> buscaClienteUnico2(string cardcode)
        {
            SqlCommand cmd = null;
            SqlDataReader dr = null;
            List<entCliente> clientes = null;

            try
            {
                Conexion cn = new Conexion();
                SqlConnection cnx = cn.conectar();
                cmd = new SqlCommand("SPA10_DATOSSOCIONEGOCIO", cnx);
                cmd.Parameters.AddWithValue("@CARDCODE", cardcode);
                cmd.CommandType = CommandType.StoredProcedure;
                cnx.Open();
                dr = cmd.ExecuteReader();
                clientes = new List<entCliente>();
                while (dr.Read())
                {
                    entCliente cli = new entCliente();
                    cli.CardCode = dr["CARDCODE"].ToString();
                    cli.U_FECHA = dr["U_FECHA"].ToString();
                    cli.OrdenPendiente = Convert.ToInt32(dr["ITEMCODE"]);
                    cli.Rut = dr["ITEMNAME"].ToString();
                    cli.Email = dr["QUANTITY"].ToString();
                    cli.Estado = dr["U_NumEtiq"].ToString();
                    //cli.LimiteCredito = dr["LimiteCredito"].ToString();
                    cli.Nombre = dr["Nombre"].ToString();
                    cli.Deuda = Convert.ToInt32(dr["Deuda"]);
                    cli.Documentado = Convert.ToInt32(dr["Documentado"]);
                    cli.OrdenPendiente = Convert.ToInt32(dr["OrdenPendiente"]);
                    cli.Disponible = Convert.ToInt32(dr["Disponible"]);
                    cli.PendienteDespacho = Convert.ToInt32(dr["PendienteDespacho"]);
                    cli.Direccion = dr["Direccion"].ToString();
                    cli.Ciudad = dr["Ciudad"].ToString();
                    cli.Comuna = dr["Comuna"].ToString();
                    cli.CopiaEmail = dr["CopiaEmail"].ToString();
                    //cli.Celullar = dr["Celullar"].ToString();
                    cli.Phone1 = dr["Phone1"].ToString();
                    cli.CondicionPago = dr["CondicionPago"].ToString();
                    cli.Contacto = dr["Contacto"].ToString();
                    cli.Estado2 = dr["Estado2"].ToString();
                    cli.Origen = dr["Origen"].ToString();
                    cli.Ejecutivo = dr["Ejecutivo"].ToString();

                    clientes.Add(cli);

                }
                cnx.Dispose();
            }

            catch (Exception e)
            {
                clientes = null;
            }
            finally
            {
                cmd.Connection.Close();

            }
            return clientes;
        }

        public static List<entCliente> clienteDetalle(string cardcode)
        {
            SqlCommand cmd = null;
            SqlDataReader dr = null;
            List<entCliente> clientes = null;

            try
            {
                Conexion cn = new Conexion();
                SqlConnection cnx = cn.conectar();
                cmd = new SqlCommand("SPA10_DATOSCARTOLACLIENTE", cnx);
                cmd.Parameters.AddWithValue("@CARDCODE", cardcode);
                cmd.CommandType = CommandType.StoredProcedure;
                cnx.Open();
                dr = cmd.ExecuteReader();
                clientes = new List<entCliente>();
                while (dr.Read())
                {
                    entCliente cli = new entCliente();
                    cli.DeudaDetalle = Convert.ToInt32(dr["DEUDA"]);
                    cli.Pendiente = Convert.ToInt32(dr["PENDIENTE"]);
                    cli.NroDocumento = dr["NRO DOCUMENTO"].ToString();
                    cli.FechaEmision = dr["FECHA EMISIÓN"].ToString();
                    cli.FechaVencimiento = dr["FECHA VECIMIENTO"].ToString();
                    cli.DiasMora = Convert.ToInt32(dr["DIAS DE MORA"]);
                    cli.TipoDocumento = dr["TIPO DOCUMENTO"].ToString();
                    cli.OrdenDentroReporte = Convert.ToInt32(dr["ORDEN DENTRO DEL REPORTE"]);
                    cli.NroProrroga = Convert.ToInt32(dr["NRO PRORROGA"]);
                    cli.OrdenCompra = dr["ORDEN DE COMPRA"].ToString();
                    cli.Acumulado = Convert.ToInt32(dr["ACUMULADO"]);
                    clientes.Add(cli);
                }
                cnx.Dispose();
            }

            catch (Exception e)
            {
                clientes = null;
            }
            finally
            {
                cmd.Connection.Close();

            }
            return clientes;
        }
    }
}
