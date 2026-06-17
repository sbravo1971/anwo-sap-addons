using CapaDatos;
using CapaEntidades;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CapaNegocios
{
    public class negCliente
    {
        public static List<entCliente> cargaClientes2()
        {
            return daoCliente.cargaClientes2();
        }
        public static DataTable cargaCliente()
        {
            return new daoCliente().cargaClientes();
        }
        public static List<entCliente> buscaClienteUnico2(string cardcode)
        {
            return daoCliente.buscaClienteUnico2(cardcode);
        }
        public static entCliente buscaClienteUnico(String cardcode)
        {
            return daoCliente.buscaClienteUnico(cardcode);
        }

        public static List<entCliente> clienteDetalle(string cardcode)
        {
            return daoCliente.clienteDetalle(cardcode);
        }
    }
}
