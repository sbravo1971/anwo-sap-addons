using SAPbouiCOM;

namespace PARARECA.Core
{
    /// <summary>
    /// Interfaz base para manejar eventos de formularios SAP B1.
    /// Cada formulario (Form10, Form11, etc.) debe implementar esta interfaz
    /// para recibir y procesar los eventos ItemEvent que provienen del sistema.
    /// </summary>
    public interface IFormHandler
    {
        /// <summary>
        /// Controlador genérico de eventos ItemEvent.
        /// Este método será ejecutado cada vez que ocurra un evento en un formulario SAP.
        /// </summary>
        /// <param name="FormUID">Identificador único del formulario donde ocurrió el evento.</param>
        /// <param name="pVal">Datos del evento SAP (tipo, ítem, estado, etc.).</param>
        /// <param name="BubbleEvent">Permite o detiene la propagación del evento al sistema.</param>
        void OnItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent);
    }
}
