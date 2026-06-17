using Utiles;
using System;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using System.Xml;
using InvasWMS.AddonForms;
using InvasWMS.B1Forms;
using SAPbouiCOM;

namespace InvasWMS
{
    internal static class Program
    {
        #region VariablesGlobales

        public static System.Globalization.NumberFormatInfo oNumberFormatInfo = new System.Globalization.NumberFormatInfo();
        public static string RightClickColumn = null;
        public static int RightClickRow = -1;
        public static string RightClickItemUID = null;
        public static bool ModalFormIsOpen = false;
        public static SAPbobsCOM.Company sbo_company;
        public static SAPbouiCOM.Application sbo_application;
        public static string sessionId = string.Empty;
       // private static string UsrPass = string.Empty;

        public const string AddonNamespace = "IVS";
        public const string AddOnName = "InvasWMS";
        public const string UserTablesFile = "UserTables.xml";
        public const string UserFieldsFile = "UserFields.xml";
        public const string UserObjectsFile = "UserObjects.xml";

        #endregion VariablesGlobales

        [STAThread]
        private static void Main(string[] args)
        {
            try
            {
                SAPbouiCOM.Framework.Application oApp = null;
                if (args.Length < 1)
                {
                    oApp = new SAPbouiCOM.Framework.Application();
                }
                else
                {
                    oApp = new SAPbouiCOM.Framework.Application(args[0]);
                }

                sbo_application = SAPbouiCOM.Framework.Application.SBO_Application;
                sbo_company = (SAPbobsCOM.Company)sbo_application.Company.GetDICompany();

                oNumberFormatInfo.NumberDecimalSeparator = sbo_company.GetCompanyService().GetAdminInfo().DecimalSeparator;
                oNumberFormatInfo.NumberGroupSeparator = sbo_company.GetCompanyService().GetAdminInfo().ThousandsSeparator;

                RemoveMenus();
                AddMenuItems();
#if DEBUG
                System.Threading.Tasks.Task.Run(() => LoadUserTablesMDToXmlFile(AddonNamespace));
                System.Threading.Tasks.Task.Run(() => LoadUserFieldMDToXmlFile(AddonNamespace));
                System.Threading.Tasks.Task.Run(() => LoadUserObjectsMDToXmlFile(AddonNamespace));
#endif

#if RELEASE
                sbo_application.StatusBar.SetText("Verificando estructura, espere...", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                try { LoadUserTablesMDFromXmlFile(UserTablesFile); } catch (Exception e) { sbo_application.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning); }
                try { LoadUserFieldMDFromXmlFile(UserFieldsFile); } catch (Exception e) { sbo_application.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning); }
                try { LoadUserObjectMDFromXmlFile(UserObjectsFile); } catch (Exception e) { sbo_application.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning); }
#endif

                sbo_application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);

                sbo_application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);

                sbo_application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);

                sbo_application.FormDataEvent += new SAPbouiCOM._IApplicationEvents_FormDataEventEventHandler(SBO_Application_FormDataEvent);

                sbo_application.ReportDataEvent += new SAPbouiCOM._IApplicationEvents_ReportDataEventEventHandler(SBO_Application_ReportDataEvent);

                sbo_application.PrintEvent += new SAPbouiCOM._IApplicationEvents_PrintEventEventHandler(SBO_Application_PrintEvent);

                sbo_application.RightClickEvent += new SAPbouiCOM._IApplicationEvents_RightClickEventEventHandler(SBO_Application_RightClickEvent);

                sbo_application.ProgressBarEvent += new SAPbouiCOM._IApplicationEvents_ProgressBarEventEventHandler(SBO_Application_ProgressBarEvent);

                sbo_application.StatusBar.SetText($"Addon {AddOnName} conectado", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                oApp.Run();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                Environment.Exit(0);
            }
        }

        private static void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent oMenuEvent, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
            if (oMenuEvent.MenuUID == "wms.02") FrmMonitor.FormLoad(ref oMenuEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oMenuEvent.MenuUID == "wms.01") FrmCfg.FormLoad(ref oMenuEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oMenuEvent.MenuUID == "wms.08") FrmAuditoria.FormLoad(ref oMenuEvent, out bBubbleEvent,  ref sbo_application);
            if (oMenuEvent.MenuUID == "wms.07") FrmEcuacion.FormLoad(ref oMenuEvent, out bBubbleEvent, sbo_company, ref sbo_application);

            var MenuUDT = sbo_application.Menus.Item("51200");
            var Menu = "";

            if (oMenuEvent.MenuUID == UserMenu.Menu3[0] && !oMenuEvent.BeforeAction)
            {
                for (int i = 0; i < MenuUDT.SubMenus.Count; i++)
                {
                    if (MenuUDT.SubMenus.Item(i).String.Contains("IVS_RUTAS"))
                    {
                        Menu = MenuUDT.SubMenus.Item(i).UID;
                    }
                }
            }

            if (oMenuEvent.MenuUID == UserMenu.Menu4[0] && !oMenuEvent.BeforeAction)
            {
                for (int i = 0; i < MenuUDT.SubMenus.Count; i++)
                {
                    if (MenuUDT.SubMenus.Item(i).String.Contains("IVS_TIPOOS"))
                    {
                        Menu = MenuUDT.SubMenus.Item(i).UID;
                    }
                }
            }

            if (oMenuEvent.MenuUID == UserMenu.Menu5[0] && !oMenuEvent.BeforeAction)
            {
                for (int i = 0; i < MenuUDT.SubMenus.Count; i++)
                {
                    if (MenuUDT.SubMenus.Item(i).String.Contains("IVS_TIPOASN"))
                    {
                        Menu = MenuUDT.SubMenus.Item(i).UID;
                    }
                }
            }

            if (oMenuEvent.MenuUID == UserMenu.Menu6[0] && !oMenuEvent.BeforeAction)
            {
                for (int i = 0; i < MenuUDT.SubMenus.Count; i++)
                {
                    if (MenuUDT.SubMenus.Item(i).String.Contains("IVS_TIPOOF"))
                    {
                        Menu = MenuUDT.SubMenus.Item(i).UID;
                    }
                }
            }

            if (oMenuEvent.MenuUID == UserMenu.Menu9[0] && !oMenuEvent.BeforeAction)
            {
                for (int i = 0; i < MenuUDT.SubMenus.Count; i++)
                {
                    if (MenuUDT.SubMenus.Item(i).String.Contains("IVS_EQUIVALENCIAS"))
                    {
                        Menu = MenuUDT.SubMenus.Item(i).UID;
                    }
                }
            }

            if (oMenuEvent.MenuUID == UserMenu.Menu10[0] && !oMenuEvent.BeforeAction)
            {
                for (int i = 0; i < MenuUDT.SubMenus.Count; i++)
                {
                    if (MenuUDT.SubMenus.Item(i).String.Contains("IVS_UBIREPO"))
                    {
                        Menu = MenuUDT.SubMenus.Item(i).UID;
                    }
                }
            }


            if (!string.IsNullOrEmpty(Menu))
            {
                sbo_application.ActivateMenuItem(Menu);
            }
        }

        private static void SBO_Application_ItemEvent(string formUID, ref SAPbouiCOM.ItemEvent oItemEvent, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
            if (oItemEvent.FormTypeEx == "mon") FrmMonitor.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oItemEvent.FormTypeEx == "cfg") FrmCfg.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oItemEvent.FormTypeEx == "ecu") FrmEcuacion.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oItemEvent.FormTypeEx == "85") Frm156.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oItemEvent.FormTypeEx == "139") Frm17.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oItemEvent.FormTypeEx == "60091") Frm13.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oItemEvent.FormTypeEx == "1250000940") Frm125.ItemEventHandler(formUID, ref oItemEvent, out bBubbleEvent, sbo_company, ref sbo_application);
        }

        private static void SBO_Application_FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo oBusinessObjectInfo, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
            if (oBusinessObjectInfo.FormTypeEx == "cfg") FrmCfg.FormDataEventHandler( out bBubbleEvent);
            if (oBusinessObjectInfo.FormTypeEx == "85") Frm156.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "139") Frm17.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "142") Frm22.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "150") Frm4.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "60091") Frm13.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "60092") Frm18.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "65211") Frm202.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "234234567") Frm234.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);
            if (oBusinessObjectInfo.FormTypeEx == "1250000940") Frm125.FormDataEventHandler(ref oBusinessObjectInfo, out bBubbleEvent, sbo_company, ref sbo_application);            
        }
        
        private static void SBO_Application_ReportDataEvent(ref SAPbouiCOM.ReportDataInfo oReportDataInfo, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
        }

        private static void SBO_Application_PrintEvent(ref SAPbouiCOM.PrintEventInfo oPrinteventInfo, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
        }

        private static void SBO_Application_RightClickEvent(ref SAPbouiCOM.ContextMenuInfo oContextMenuInfo, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
        }

        private static void SBO_Application_ProgressBarEvent(ref SAPbouiCOM.ProgressBarEvent pVal, out bool bBubbleEvent)
        {
            bBubbleEvent = true;
        }

        private static void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes oAppEvent)
        {
            switch (oAppEvent)
            {
                case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition:
                    Environment.Exit(0);
                    break;

                case SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_FontChanged:
                    RemoveMenus();
                    AddMenuItems();
                    break;
            }
        }

        private static void AddMenuItems()
        {
            try
            {
                sbo_application.Forms.GetFormByTypeAndCount(169, 1).Freeze(true);

                SAPbouiCOM.MenuItem MenuItemModules = sbo_application.Menus.Item("43520");

                int position = MenuItemModules.SubMenus.Count;

                SAPbouiCOM.MenuItem menuItem = MenuItemModules.SubMenus.Add(UserMenu.MenuPrincipal, $"{AddOnName} {Assembly.GetEntryAssembly().GetName().Version.ToString().Replace(".0.0", "")}", SAPbouiCOM.BoMenuType.mt_POPUP, position);
                menuItem.SubMenus.Add("wms.0", "Configuracion", SAPbouiCOM.BoMenuType.mt_POPUP, position++);

                menuItem = sbo_application.Menus.Item("wms.0");
                menuItem.SubMenus.Add(UserMenu.Menu1[0], UserMenu.Menu1[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);
                menuItem.SubMenus.Add(UserMenu.Menu3[0], UserMenu.Menu3[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);
                menuItem.SubMenus.Add(UserMenu.Menu4[0], UserMenu.Menu4[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);
                menuItem.SubMenus.Add(UserMenu.Menu5[0], UserMenu.Menu5[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);
                menuItem.SubMenus.Add(UserMenu.Menu6[0], UserMenu.Menu6[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);
                menuItem.SubMenus.Add(UserMenu.Menu9[0], UserMenu.Menu9[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);
                menuItem.SubMenus.Add(UserMenu.Menu10[0], UserMenu.Menu10[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);

                menuItem = sbo_application.Menus.Item(UserMenu.MenuPrincipal);
                menuItem.SubMenus.Add(UserMenu.Menu2[0], UserMenu.Menu2[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);

                menuItem.SubMenus.Add("wms.1", "Reportes", SAPbouiCOM.BoMenuType.mt_POPUP, position++);
                menuItem = sbo_application.Menus.Item("wms.1");
                menuItem.SubMenus.Add(UserMenu.Menu7[0], UserMenu.Menu7[1], SAPbouiCOM.BoMenuType.mt_STRING, position++);

            }
            catch (Exception ex)
            {
                sbo_application.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                sbo_application.Forms.GetFormByTypeAndCount(169, 1).Freeze(false);
                sbo_application.Forms.GetFormByTypeAndCount(169, 1).Update();
            }
        }

        private static void RemoveMenus()
        {
            SAPbouiCOM.Menus Menus = sbo_application.Menus;

            if (Menus.Exists(UserMenu.MenuPrincipal))
                Menus.RemoveEx(UserMenu.MenuPrincipal);
        }

 
 // no lo estoy usando por ahora
        private static void LoadUserFieldMDToXmlFile(string prefix)
        {
            XmlDocument documentoFinal = null;

            SAPbobsCOM.Recordset RS = (SAPbobsCOM.Recordset)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            RS.DoQuery(string.Format(@"select ""TableID"", ""FieldID"" from CUFD where (CUFD.""TableID"" like '@{0}%' or CUFD.""AliasID"" like '{0}%') and CUFD.""TableID"" not like 'A%'", prefix));

            if (RS.RecordCount > 0)
            {
                while (!RS.EoF)
                {
                    int fieldID = int.Parse(RS.Fields.Item("FieldID").Value.ToString());
                    string tableID = RS.Fields.Item("TableID").Value.ToString();

                    SAPbobsCOM.UserFieldsMD userFieldsMD = (SAPbobsCOM.UserFieldsMD)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);

                    if (userFieldsMD.GetByKey(tableID, fieldID))
                    {
                        XmlDocument documento = new XmlDocument();
                        sbo_company.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode;
                        documento.LoadXml(userFieldsMD.GetAsXML());

                        if (documentoFinal == null)
                        {
                            documentoFinal = new XmlDocument();
                            documentoFinal.LoadXml(userFieldsMD.GetAsXML());
                        }
                        else
                        {
                            XmlNode nodeBO = documento.DocumentElement.FirstChild;
                            string stringContenidoNodeBO = nodeBO.InnerXml;
                            try
                            {
                                XmlNode nuevoNodeBO = documentoFinal.CreateElement("BO");
                                nuevoNodeBO.InnerXml = stringContenidoNodeBO;

                                documentoFinal.DocumentElement.AppendChild(nuevoNodeBO);
                            }
                            catch (ArgumentException ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                            catch (InvalidOperationException ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                        }
                    }

                    RS.MoveNext();
                }

                /* if (documentoFinal != null)
                     documentoFinal.Save(UserFieldsFile);
                */

                documentoFinal?.Save(UserFieldsFile);
                sbo_application.StatusBar.SetText("UDF export completed", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
            }
        }

        private static void LoadUserTablesMDToXmlFile(string prefix)
        {
            XmlDocument documentoFinal = null;

            SAPbobsCOM.Recordset RS = (SAPbobsCOM.Recordset)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            RS.DoQuery(string.Format(@"SELECT ""TableName"" FROM OUTB WHERE ""TableName"" LIKE '{0}%'", prefix));

            if (RS.RecordCount > 0)
            {
                while (!RS.EoF)
                {
                    string table = RS.Fields.Item("TableName").Value.ToString();

                    SAPbobsCOM.UserTablesMD userTablesMD = (SAPbobsCOM.UserTablesMD)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);

                    if (userTablesMD.GetByKey(table))
                    {
                        XmlDocument documento = new XmlDocument();
                        sbo_company.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode;
                        documento.LoadXml(userTablesMD.GetAsXML());

                        if (documentoFinal == null)
                        {
                            documentoFinal = new XmlDocument();
                            documentoFinal.LoadXml(userTablesMD.GetAsXML());
                        }
                        else
                        {
                            XmlNode nodeBO = documento.DocumentElement.FirstChild;
                            string stringContenidoNodeBO = nodeBO.InnerXml;
                            try
                            {
                                XmlNode nuevoNodeBO = documentoFinal.CreateElement("BO");
                                nuevoNodeBO.InnerXml = stringContenidoNodeBO;

                                documentoFinal.DocumentElement.AppendChild(nuevoNodeBO);
                            }
                            catch (ArgumentException ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                            catch (InvalidOperationException ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                        }
                    }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(userTablesMD);
                    GC.Collect();

                    RS.MoveNext();
                }
            }

            documentoFinal?.Save(UserTablesFile);

            sbo_application.StatusBar.SetText("UDT export completed", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
        }

        private static void LoadUserObjectsMDToXmlFile(string prefix)
        {
            XmlDocument documentoFinal = null;

            SAPbobsCOM.Recordset RS = (SAPbobsCOM.Recordset)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            RS.DoQuery(string.Format(@"select ""Code"" from OUDO where ""TableName"" like '{0}%'", prefix));

            if (RS.RecordCount > 0)
            {
                while (!RS.EoF)
                {
                    string code = RS.Fields.Item("Code").Value.ToString();

                    SAPbobsCOM.UserObjectsMD userObjectsMD = (SAPbobsCOM.UserObjectsMD)sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD);

                    if (userObjectsMD.GetByKey(code))
                    {
                        XmlDocument documento = new XmlDocument();
                        sbo_company.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode;
                        documento.LoadXml(userObjectsMD.GetAsXML());

                        if (documentoFinal == null)
                        {
                            documentoFinal = new XmlDocument();
                            documentoFinal.LoadXml(userObjectsMD.GetAsXML());
                        }
                        else
                        {
                            XmlNode nodeBO = documento.DocumentElement.FirstChild;
                            string stringContenidoNodeBO = nodeBO.InnerXml;
                            try
                            {
                                XmlNode nuevoNodeBO = documentoFinal.CreateElement("BO");
                                nuevoNodeBO.InnerXml = stringContenidoNodeBO;

                                documentoFinal.DocumentElement.AppendChild(nuevoNodeBO);
                            }
                            catch (ArgumentException ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                            catch (InvalidOperationException ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine(ex.Message);
                            }
                        }
                    }

                    RS.MoveNext();
                }

                documentoFinal?.Save(UserObjectsFile);

                sbo_application.StatusBar.SetText("UDO export completed", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
            }
        }

        private static void LoadUserFieldMDFromXmlFile(string xmlFileName)
        {
            GC.Collect();

            xmlFileName = AppDomain.CurrentDomain.BaseDirectory + xmlFileName;
            int recordCount = sbo_company.GetXMLelementCount(xmlFileName);

            for (int iCounter = 0; iCounter <= recordCount - 1; iCounter++)
            {
                sbo_company.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode;
                SAPbobsCOM.UserFieldsMD userFieldsMD = null;
                try
                {
                    userFieldsMD = ((SAPbobsCOM.UserFieldsMD)(sbo_company.GetBusinessObjectFromXML(xmlFileName, Convert.ToInt32(iCounter))));
                    SAPbobsCOM.Recordset rs = sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                    rs.DoQuery($"select count (*) from CUFD where \"AliasID\"='{userFieldsMD.Name}' and \"TableID\"='{userFieldsMD.TableName}'");
                    var result = int.Parse(rs.Fields.Item(0).Value.ToString());

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                    rs = null;
                    GC.Collect();

                    if (result == 0)
                    {
                        userFieldsMD = ((SAPbobsCOM.UserFieldsMD)(sbo_company.GetBusinessObjectFromXML(xmlFileName, Convert.ToInt32(iCounter))));
                        int lErrCode = userFieldsMD.Add();

                        if (lErrCode != 0 && lErrCode != -1120 && lErrCode != -5002)
                        {
                            if (lErrCode == -2035)
                            {
                                lErrCode = userFieldsMD.Update();
                                if (lErrCode == 0)
                                {
                                    sbo_application.StatusBar.SetText($"UDF {userFieldsMD.Name} updated", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                                }
                            }
                            else
                            {
                                sbo_application.StatusBar.SetText($"UDF {userFieldsMD.Name} not created | {sbo_company.GetLastErrorDescription()}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }
                        }
                        if (lErrCode == 0)
                        {
                            sbo_application.StatusBar.SetText($"UDF {userFieldsMD.Name} created", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                        }

                        System.Threading.Thread.Sleep(500);

                        GC.Collect();
                    }
                }
                catch (Exception e) { sbo_application.StatusBar.SetText(e.Message); }
                finally
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(userFieldsMD);
                    GC.Collect();
                }
            }
        }

        private static void LoadUserTablesMDFromXmlFile(string xmlFileName)
        {
            GC.Collect();

            xmlFileName = AppDomain.CurrentDomain.BaseDirectory + xmlFileName;
            int recordCount = sbo_company.GetXMLelementCount(xmlFileName);
            
            for (int iCounter = 0; iCounter <= recordCount - 1; iCounter++)
            {
                sbo_company.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode;
                SAPbobsCOM.UserTablesMD userTablesMD = null;
                try
                {
                    userTablesMD = ((SAPbobsCOM.UserTablesMD)(sbo_company.GetBusinessObjectFromXML(xmlFileName, Convert.ToInt32(iCounter))));
                    SAPbobsCOM.Recordset rs = sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                    rs.DoQuery($"select count (*) from OUTB where \"TableName\"='{userTablesMD.TableName}'");
                    var result = int.Parse(rs.Fields.Item(0).Value.ToString());

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                    rs = null;
                    GC.Collect();

                    if (result == 0)
                    {
                        userTablesMD = ((SAPbobsCOM.UserTablesMD)(sbo_company.GetBusinessObjectFromXML(xmlFileName, Convert.ToInt32(iCounter))));
                        int lErrCode = userTablesMD.Add();

                        if (lErrCode != 0 && lErrCode != -2035 && lErrCode != -1120)
                        {
                            sbo_application.StatusBar.SetText($"UDT {userTablesMD.TableName} not created | {sbo_company.GetLastErrorDescription()}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        }
                        if (lErrCode == 0)
                        {
                            sbo_application.StatusBar.SetText($"UDT {userTablesMD.TableName} created", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                        }

                        System.Threading.Thread.Sleep(500);

                        GC.Collect();

                    }
                }
                catch (Exception e) { sbo_application.StatusBar.SetText(e.Message); }
                finally {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(userTablesMD);
                    GC.Collect();
                }
                
            }
        }

        private static void LoadUserObjectMDFromXmlFile(string xmlFileName)
        {
            
            GC.Collect();

            xmlFileName = AppDomain.CurrentDomain.BaseDirectory + xmlFileName;
            int recordCount = sbo_company.GetXMLelementCount(xmlFileName);

            for (int iCounter = 0; iCounter <= recordCount - 1; iCounter++)
            {
                sbo_company.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode;
                SAPbobsCOM.UserObjectsMD userObjectsMD = null;
                try
                {
                    userObjectsMD = ((SAPbobsCOM.UserObjectsMD)(sbo_company.GetBusinessObjectFromXML(xmlFileName, Convert.ToInt32(iCounter))));
                    SAPbobsCOM.Recordset rs = sbo_company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset) as SAPbobsCOM.Recordset;
                    rs.DoQuery($"select count (*) from OUDO where \"Code\"='{userObjectsMD.Code}'");
                    var result = int.Parse(rs.Fields.Item(0).Value.ToString());

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                    rs = null;
                    GC.Collect();

                    if (result == 0)
                    {
                        userObjectsMD = ((SAPbobsCOM.UserObjectsMD)(sbo_company.GetBusinessObjectFromXML(xmlFileName, Convert.ToInt32(iCounter))));
                        int lErrCode = userObjectsMD.Add();

                        if (lErrCode != 0 && lErrCode != -2035 && lErrCode != -1120 && lErrCode != -5002)
                        {
                            sbo_application.StatusBar.SetText($"UDO {userObjectsMD.TableName} not created | {sbo_company.GetLastErrorDescription()}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        }
                        if (lErrCode == 0)
                        {
                            sbo_application.StatusBar.SetText($"UDO {userObjectsMD.Name} created", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                        }

                        GC.Collect();
                    }
                }
                catch (Exception e) { sbo_application.StatusBar.SetText(e.Message); }
                finally
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(userObjectsMD);
                    GC.Collect();
                }
            }
        }

        /*
        private static DialogResult ShowInputDialog(ref string input)
        {
            System.Drawing.Size size = new System.Drawing.Size(210, 70);
            System.Windows.Forms.Form inputBox = new System.Windows.Forms.Form
            {
                FormBorderStyle = FormBorderStyle.FixedSingle,
                MaximizeBox = false,
                MinimizeBox = false,
                ClientSize = size,
                Text = "Ingrese su clave de acceso a SAP",
                StartPosition = FormStartPosition.CenterParent
            };

            TextBox textBox = new TextBox
            {
                Size = new System.Drawing.Size(size.Width - 10, 23),
                Location = new System.Drawing.Point(5, 5),
                Text = input,
                PasswordChar = '*'
            };
            inputBox.Controls.Add(textBox);

            System.Windows.Forms.Button okButton = new System.Windows.Forms.Button
            {
                DialogResult = DialogResult.OK,
                Name = "okButton",
                Size = new System.Drawing.Size(75, 23),
                Text = "&OK",
                Location = new System.Drawing.Point(size.Width - 80, 39)
            };
            inputBox.Controls.Add(okButton);

            inputBox.AcceptButton = okButton;
            inputBox.BringToFront();
            DialogResult result = inputBox.ShowDialog();

            input = textBox.Text;
            return result;
        }
        */
    }
}