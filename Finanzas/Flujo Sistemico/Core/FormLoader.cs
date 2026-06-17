using System;
using System.IO;
using SAPbouiCOM;

namespace PARARECA.Core
{
    public static class FormLoader
    {
        /// <summary>
        /// Carga y muestra un formulario SAP B1 desde un archivo .srf ubicado en /frm.
        /// </summary>
        /// <param name="application">Instancia global de SAP Application.</param>
        /// <param name="formName">Nombre base del formulario (por ejemplo: "Form10").</param>
        public static void CargarFormulario(Application application, string formName)
        {
            try
            {
                // Ruta absoluta del archivo SRF
                string basePath = System.Windows.Forms.Application.StartupPath;
                string xmlPath = Path.Combine(basePath, "frm", $"{formName}.srf");

                if (!File.Exists(xmlPath))
                {
                    application.StatusBar.SetText(
                        $"❌ No se encontró el archivo {formName}.srf en /frm",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error);
                    return;
                }

                // Crear parámetros de formulario
                FormCreationParams creationParams =
                    (FormCreationParams)application.CreateObject(BoCreatableObjectType.cot_FormCreationParams);

                creationParams.XmlData = File.ReadAllText(xmlPath);
                creationParams.UniqueID = formName;

                // Agregar el formulario a SAP
                Form oForm = application.Forms.AddEx(creationParams);
                oForm.Visible = true;

                application.StatusBar.SetText(
                    $"✅ {formName} cargado correctamente.",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Success);
            }
            catch (Exception ex)
            {
                application.StatusBar.SetText(
                    $"❌ Error al cargar {formName}: {ex.Message}",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Error);
            }
        }
    }
}
