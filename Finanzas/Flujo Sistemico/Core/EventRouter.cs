using System.Collections.Generic;
using SAPbouiCOM;
using PARARECA.Core;
using PARARECA.Forms.Form01;
using PARARECA.Forms.Form02;
using PARARECA.Forms.Form03;
using PARARECA.Forms.Form04;
using PARARECA.Forms.Form05;
using PARARECA.Forms.Form06;
using PARARECA.Forms.Form07;
using PARARECA.Forms.Form08;
using PARARECA.Forms.Form09;
using PARARECA.Forms.Form10;
using PARARECA.Forms.Form11;
using PARARECA.Forms.Form12;


namespace PARARECA.Core
{
    /// <summary>
    /// Clase encargada de enrutar los eventos ItemEvent hacia el handler correspondiente.
    /// Evita tener un switch gigante en el módulo principal del Add-On.
    /// </summary>
    public class EventRouter
    {
        private readonly Dictionary<string, IFormHandler> _handlers = [];
        private readonly Application _app;         // referencia global de SAP
        

        public EventRouter(Application app, SAPbobsCOM.Company sbo_company)
        {
            _app = app;

            // Aquí pasas la aplicación a cada handler
            _handlers["Form01"] = new Form01Handler(_app, sbo_company);
            _handlers["Form02"] = new Form02Handler(_app, sbo_company);
            _handlers["Form03"] = new Form03Handler(_app, sbo_company);
            _handlers["Form04"] = new Form04Handler(_app, sbo_company);
            _handlers["Form05"] = new Form05Handler(_app, sbo_company);
            _handlers["Form06"] = new Form06Handler(_app, sbo_company);
            _handlers["Form07"] = new Form07Handler(_app, sbo_company);
            _handlers["Form08"] = new Form08Handler(_app, sbo_company);
            _handlers["Form09"] = new Form09Handler(_app, sbo_company);
            _handlers["Form10"] = new Form10Handler(_app, sbo_company);
            _handlers["Form11"] = new Form11Handler(_app, sbo_company);
            _handlers["Form12"] = new Form12Handler(_app, sbo_company);
        }

        public void HandleItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            if (_handlers.TryGetValue(pVal.FormTypeEx, out IFormHandler handler))
            {
                handler.OnItemEvent(FormUID, ref pVal, out BubbleEvent);
            }
        }
    }
}
