using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CostoProducto.AddonForms
{
    internal class FrmCosto
    {
        public static SAPbouiCOM.Item oItem = null;
        public static SAPbouiCOM.ComboBox oComboBox = null;


        private static class FormDesign
        {
            public static SAPbouiCOM.EditText oEdit = null;
            public const string FormMenu = "wms.01";
            public const string FormType = "cfg";
            public const string BttOK = "1";
            public const string Combo0 = "Combo0";
            public const string Txt01 = "Txt01";
            public const string Item_01 = "Item_01";

        }
    }
}
