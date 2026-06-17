using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CapaDatos
{
    public class Conexion
    {
        public SqlConnection conectar()
        {
            SqlConnection cn = new SqlConnection();
            cn.ConnectionString = "Data Source=SERV-SAP;Initial Catalog=Anwo_Produccion;Persist Security Info=True;User ID=sa; Password=mindri";

            return cn;
        }
    }

    public class ConexionTest
    {
        public SqlConnection conectar()
        {
            SqlConnection cn = new SqlConnection();
            cn.ConnectionString = "Data Source=SERV-SAP;Initial Catalog=TEST;Persist Security Info=True;User ID=sa; Password=mindri";

            return cn;
        }
    }
}

