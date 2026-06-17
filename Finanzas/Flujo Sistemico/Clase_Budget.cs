using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PARARECA
{
    public class Clase_Budget
    {
        public int BudgId { get; set; }
        public string AcctCode { get; set; }
    }

    public class ErrorCarga
    {
        public int IdPresupuesto { get; set; }
        public string Cuenta { get; set; }
        public int CodigoError { get; set; }
        public string DescripcionError { get; set; }
    }
}
