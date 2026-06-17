using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbobsCOM;
using PARARECA.Models;

namespace PARARECA.Services
{
    public static class ReporteReglaService
    {
        private static List<ReglaReporte> _reglas;

        public static IReadOnlyList<ReglaReporte> Reglas => _reglas;

        public static void CargarReglas(Company oCompany)
        {
            if (_reglas == null)
                _reglas = new List<ReglaReporte>();
            else
                _reglas.Clear();

            try
            {
                Recordset rs = (Recordset)oCompany.GetBusinessObject(BoObjectTypes.BoRecordset);

                rs.DoQuery("SELECT UPPER(U_NOMBRE) AS Titulo," +
                    " ISNULL(TRY_CAST(U_NIVELDD AS INT),1) AS Nivel FROM \"@ZREGLAPRE\"");
                while (!rs.EoF)
                {
                    _reglas.Add(new ReglaReporte
                    {
                        Titulo = rs.Fields.Item("Titulo").Value.ToString(),
                        Nivel = Convert.ToInt32(rs.Fields.Item("Nivel").Value)
                    });

                    rs.MoveNext();
                }
            }
            catch (Exception ex)
            {
                throw new Exception("Error al cargar reglas desde @ZREGLAPRE: " + ex.Message);
            }
        }

        public static int ObtenerNivel(string titulo)
        {
            var regla = _reglas
                .FirstOrDefault(r => r.Titulo.Equals(titulo.Trim(), StringComparison.OrdinalIgnoreCase));

            return regla?.Nivel ?? 0; // 0 si no existe
        }
    }
}
