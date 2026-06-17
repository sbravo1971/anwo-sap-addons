using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PARARECA
{
    public class DATOSPUBLICOS
    {
        public static string DOCENTRY = null;
       
        public static string MESES = null;
        public static Int32 CORRELATIVO;
        public static string DOCENTRY_SELEC = null;
        public static bool CAL_EXITO = false;
        public static bool ACTIVATEBOOL = false;
        public static decimal MAXIMOVALOR = 0;
        public static decimal VALORPROMEDIO = 0;
        public static decimal MINIMOVALOR = 0;
        public static decimal FLUCTUACION = 0;

        public static string ID = null;
        public static string PERIODO = null;
        public static string MES = null;
        public static string TXTMONTOT = null;
        public static string CON_PERIODO = null;
        public static string CON_MES = null;

        public static string CON_PERIODOCARGA = null;
        public static string CON_MESCARGA = null;
        public static string NOMBREMES = null;
       
        public static string SQL = null;
        public static int CT_MESES = 0;
        public static int COLOR = 0;
        public static string Dolar = "NO";


        public static string TituloGrilla = null;
        public static string TituloGrilla5 = null;
        public static string TituloGrilla6 = null;
        public static string Objeto6 = null;
        public static string Grupocuentas = null;
        public static string Cuentas= null;
        public static string CuentasMonto = null;
        public static string tipocambio = null;
        public static string tipogrupo = null;
        public static string TXT_001 = null;
        public static string TXT_002 = null;
        public static string TXT_003 = null;
        public static bool procesoactivo = true;
        public static bool chkResult = false;

        public static string NombreCuenta = null;
        public static string usuariosap = null;

       

    }

    public static class DIRECTORIO
    {
        public static string STRINGDIRECTORIO { get; set; }
        static DIRECTORIO()
        { STRINGDIRECTORIO = null; }
    }
}
