using Utiles;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Net;
using System.Threading;

namespace CostoProducto
{
    internal static class ClsEnvio
    {
        private static T ExecuteRequestWithTimeout<T>(Func<T> func, TimeSpan timeout)
        {
            var cancellationTokenSource = new CancellationTokenSource();
            var task = Task.Run(func, cancellationTokenSource.Token);

            if (task.Wait(timeout))
            {
                return task.Result;
            }
            else
            {
                cancellationTokenSource.Cancel();
                return default;
            }
        }

        public static string PostRecord(int DocKey, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            string url;
            object json = null;
            string usr;
            string pwd;
            string aut;
            var timeout = TimeSpan.FromSeconds(30);
            HttpStatusCode st;

            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
            if (oUDT.GetByKey("1"))
            {
                usr = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                pwd = Tools.Base64Decode(oUDT.UserFields.Fields.Item("U_Password").Value.ToString());
                url = oUDT.UserFields.Fields.Item("U_Url").Value.ToString();
            }
            else
            {
                sbo_application.MessageBox("Configuracion no encontrada");
                return "Configuracion no encontrada";
            }

            var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
            var response = ExecuteRequestWithTimeout(() => Tools.RequestHttp($"{url}/api/invas/rest/usuario/loginWS", RestSharp.Method.POST, Login, "", out HttpStatusCode st), timeout);
            if (response == null)
            {
                sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                return "";
            }
            dynamic LoginToken = response.DeserializeJsonToDynamic();

            if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
            {
                aut = $"authorization:Bearer {LoginToken.token}";
                try
                {
                    SAPbobsCOM.GeneralService oGeneralService = null;
                    SAPbobsCOM.GeneralData oGeneralData = null;
                    SAPbobsCOM.GeneralDataParams oGeneralParams = null;
                    SAPbobsCOM.CompanyService oCompanyService = null;

                    oCompanyService = sbo_company.GetCompanyService();
                    oGeneralService = oCompanyService.GetGeneralService("IVS_MONITOR");

                    oGeneralParams = ((SAPbobsCOM.GeneralDataParams)(oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)));
                    oGeneralParams.SetProperty("DocEntry", DocKey);
                    oGeneralData = oGeneralService.GetByParams(oGeneralParams);

                    var obj = oGeneralData.GetProperty("U_ObjType").ToString();

                    if (obj == "4")
                    {
                        url = $"{url}/api/invas/rest/producto/crear";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.SkuMaster>();
                    }

                    if (obj == "17")
                    {
                        url = $"{url}/api/invas/rest/os/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "13")
                    {
                        url = $"{url}/api/invas/rest/os/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "1250000001")
                    {
                        url = $"{url}/api/invas/rest/os/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "156")
                    {
                        url = $"{url}/api/invas/rest/os/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "22")
                    {
                        url = $"{url}/api/invas/rest/oc/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OcMaster>();
                    }

                    if (obj == "18")
                    {
                        url = $"{url}/api/invas/rest/oc/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OcMaster>();
                    }

                    if (obj == "234000031") //BF
                    {
                        url = $"{url}/api/invas/rest/asn/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.AsnMaster>();
                    }
                    //BF 7-4-2024 Sol. Dev Compras
                    if (obj == "234000032")
                    {
                        url = $"{url}/api/invas/rest/asn/upload";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.AsnMaster>();
                    }

                    if (obj == "202")
                    {
                        url = $"{url}/api/invas/rest/ordendetrabajo/crear";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OtMaster>();
                    }

                    response = ExecuteRequestWithTimeout(() => Tools.RequestHttp(url, RestSharp.Method.POST, json, aut, out st), timeout);
                    if (response == null)
                    {
                        sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                        return "";
                    }
                    dynamic cab = response.DeserializeJsonToDynamic();

                    if (!cab.ContainsKey("error"))
                    {
                        sbo_application.StatusBar.SetText("Transaccion enviada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        oGeneralData.SetProperty("U_Status", "S");
                        oGeneralData.SetProperty("U_Message", response);
                        sbo_application.MessageBox(response);
                    }
                    else
                    {
                        sbo_application.StatusBar.SetText($"Error al enviar transaccion: {cab.mensaje}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        oGeneralData.SetProperty("U_Status", "E");
                        oGeneralData.SetProperty("U_Message", response);
                        sbo_application.MessageBox(response);
                    }

                    oGeneralService.Update(oGeneralData);
                    return DocKey.ToString();

                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short);
                    return "";
                }
            }

            return LoginToken.mensaje;
        }

        public static string PatchRecord(int DocKey, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            string url;
            object json = null;
            string usr;
            string pwd;
            string aut;
            var timeout = TimeSpan.FromSeconds(30);
            HttpStatusCode st;

            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
            if (oUDT.GetByKey("1"))
            {
                usr = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                pwd = Tools.Base64Decode(oUDT.UserFields.Fields.Item("U_Password").Value.ToString());
                url = oUDT.UserFields.Fields.Item("U_Url").Value.ToString();
            }
            else
            {
                sbo_application.MessageBox("Configuracion no encontrada");
                return "Configuracion no encontrada";
            }

            var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
            var response = ExecuteRequestWithTimeout(() => Tools.RequestHttp($"{url}/api/invas/rest/usuario/loginWS", RestSharp.Method.POST, Login, "", out HttpStatusCode st), timeout);
            if (response == null)
            {
                sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                return "";
            }
            dynamic LoginToken = response.DeserializeJsonToDynamic();

            if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
            {
                aut = $"authorization:Bearer {LoginToken.token}";
                try
                {
                    SAPbobsCOM.GeneralService oGeneralService = null;
                    SAPbobsCOM.GeneralData oGeneralData = null;
                    SAPbobsCOM.GeneralDataParams oGeneralParams = null;
                    SAPbobsCOM.CompanyService oCompanyService = null;

                    oCompanyService = sbo_company.GetCompanyService();
                    oGeneralService = oCompanyService.GetGeneralService("IVS_MONITOR");

                    oGeneralParams = ((SAPbobsCOM.GeneralDataParams)(oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)));
                    oGeneralParams.SetProperty("DocEntry", DocKey);
                    oGeneralData = oGeneralService.GetByParams(oGeneralParams);

                    var obj = oGeneralData.GetProperty("U_ObjType").ToString();

                    if (obj == "4")
                    {
                        url = $"{url}/api/invas/rest/producto/modificar";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.SkuMaster>();
                    }

                    if (obj == "17")
                    {
                        url = $"{url}/api/invas/rest/os/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "13")
                    {
                        url = $"{url}/api/invas/rest/os/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "1250000001")
                    {
                        url = $"{url}/api/invas/rest/os/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "156")
                    {
                        url = $"{url}/api/invas/rest/os/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    //BF 5-3-2024 agrega Factura compra
                    if (obj == "18")
                    {
                        url = $"{url}/api/invas/rest/oc/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OcMaster>();
                    }

                    //BF 5-3-2024 agrega OC
                    if (obj == "22")
                    {
                        url = $"{url}/api/invas/rest/oc/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OcMaster>();
                    }

                    if (obj == "234000031") //BF
                    {
                        url = $"{url}/api/invas/rest/os/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    if (obj == "234000032")
                    {
                        url = $"{url}/api/invas/rest/os/update";
                        json = oGeneralData.GetProperty("U_JsonDest").ToString().DeserializeJsonObject<UserObjects.OsMaster>();
                    }

                    response = ExecuteRequestWithTimeout(() => Tools.RequestHttp(url, RestSharp.Method.POST, json, aut, out st), timeout);
                    if (response == null)
                    {
                        sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                        return "";
                    }
                    dynamic cab = response.DeserializeJsonToDynamic();

                    if (!cab.ContainsKey("error"))
                    {
                        sbo_application.StatusBar.SetText("Transaccion enviada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        oGeneralData.SetProperty("U_Status", "S");
                        oGeneralData.SetProperty("U_Message", response);
                        sbo_application.MessageBox(response);
                    }
                    else
                    {
                        sbo_application.StatusBar.SetText($"Error al enviar transaccion: {cab.mensaje}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        oGeneralData.SetProperty("U_Status", "E");
                        oGeneralData.SetProperty("U_Message", response);
                        sbo_application.MessageBox(response);
                    }

                    oGeneralService.Update(oGeneralData);
                    return DocKey.ToString();

                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short);
                    return "";
                }
            }

            return LoginToken.mensaje;
        }

        public static string DeleteRecord(object content, string obj, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            string url;
            string usr;
            string pwd;
            string aut;
            var timeout = TimeSpan.FromSeconds(30);
            HttpStatusCode st;

            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
            if (oUDT.GetByKey("1"))
            {
                usr = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                pwd = Tools.Base64Decode(oUDT.UserFields.Fields.Item("U_Password").Value.ToString());
                url = oUDT.UserFields.Fields.Item("U_Url").Value.ToString();
            }
            else
            {
                sbo_application.MessageBox("Configuracion no encontrada");
                return "Configuracion no encontrada";
            }

            var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
            var response = ExecuteRequestWithTimeout(() => Tools.RequestHttp($"{url}/api/invas/rest/usuario/loginWS", RestSharp.Method.POST, Login, "", out HttpStatusCode st), timeout);
            if (response == null)
            {
                sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                return "";
            }
            dynamic LoginToken = response.DeserializeJsonToDynamic();

            if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
            {
                aut = $"authorization:Bearer {LoginToken.token}";
                try
                {
                    if (obj == "17")
                    {
                        url = $"{url}/api/invas/rest/os/eliminarOs";
                    }

                    if (obj == "13")
                    {
                        url = $"{url}/api/invas/rest/os/eliminarOs";
                    }

                    if (obj == "1250000001")
                    {
                        url = $"{url}/api/invas/rest/os/eliminarOs";
                    }

                    if (obj == "156")
                    {
                        url = $"{url}/api/invas/rest/os/eliminarOs";
                    }

                    if (obj == "234000031") //BF
                    {
                        url = $"{url}/api/invas/rest/os/eliminarOs";
                    }

                    if (obj == "234000032")
                    {
                        url = $"{url}/api/invas/rest/os/eliminarOs";
                    }

                    response = ExecuteRequestWithTimeout(() => Tools.RequestHttp(url, RestSharp.Method.POST, content, aut, out st), timeout);
                    if (response == null)
                    {
                        sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                        return "";
                    }
                    dynamic cab = response.DeserializeJsonToDynamic();

                    if (!cab.ContainsKey("error"))
                    {
                        sbo_application.StatusBar.SetText("Transaccion enviada con exito", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        sbo_application.MessageBox(response);
                    }
                    else
                    {
                        sbo_application.StatusBar.SetText($"Error al enviar transaccion: {cab.mensaje}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                        sbo_application.MessageBox(response);
                    }
                    return response;

                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short);
                    return "";
                }
            }

            return LoginToken.mensaje;
        }

        public static bool GetRecord(object content, string obj, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {

            string url;
            string usr;
            string pwd;
            string aut;
            var timeout = TimeSpan.FromSeconds(30);
            HttpStatusCode st;

            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
            if (oUDT.GetByKey("1"))
            {
                usr = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                pwd = Tools.Base64Decode(oUDT.UserFields.Fields.Item("U_Password").Value.ToString());
                url = oUDT.UserFields.Fields.Item("U_Url").Value.ToString();
            }
            else
            {
                sbo_application.MessageBox("Configuracion no encontrada");
                return false;
            }

            var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
            var response = ExecuteRequestWithTimeout(() => Tools.RequestHttp($"{url}/api/invas/rest/usuario/loginWS", RestSharp.Method.POST, Login, "", out HttpStatusCode st), timeout);
            if (response == null)
            {
                sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                return false;
            }
            dynamic LoginToken = response.DeserializeJsonToDynamic();

            if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
            {
                aut = $"authorization:Bearer {LoginToken.token}";
                try
                {
                    if (obj == "4")
                    {
                        url = $"{url}/api/invas/rest/producto/consultar";
                    }

                    if (obj == "17")
                    {
                        url = $"{url}/api/invas/rest/os/ConsultarOs";
                    }

                    if (obj == "13")
                    {
                        url = $"{url}/api/invas/rest/os/ConsultarOs";
                    }

                    if (obj == "1250000001")
                    {
                        url = $"{url}/api/invas/rest/os/ConsultarOs";
                    }

                    if (obj == "156")
                    {
                        url = $"{url}/api/invas/rest/os/ConsultarOs";
                    }

                    if (obj == "234000032")
                    {
                        url = $"{url}/api/invas/rest/os/ConsultarOs";
                    }

                    response = ExecuteRequestWithTimeout(() => Tools.RequestHttp(url, RestSharp.Method.POST, content, aut, out st), timeout);
                    if (response == null)
                    {
                        sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                        return false;
                    }
                    dynamic cab = response.DeserializeJsonToDynamic();

                    if (cab.ContainsKey("error"))
                        return false;
                    else
                        return true;

                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short);
                    return false;
                }
            }
            Datos.stringerror = LoginToken.mensaje;

            sbo_application.MessageBox("error en el sistema :" + LoginToken.mensaje);
        //    sbo_application.StatusBar.SetText("Mensaje de error: "+LoginToken.mensaje, BoMessageTime.bmt_Short);
            // return LoginToken.mensaje;
            return false;
        }

        public static string CheckOsStatusRecord(object content, string obj, SAPbobsCOM.Company sbo_company, ref SAPbouiCOM.Application sbo_application)
        {
            string url;
            string usr;
            string pwd;
            string aut;
            var timeout = TimeSpan.FromSeconds(30);
            HttpStatusCode st;

            SAPbobsCOM.UserTable oUDT = sbo_company.UserTables.Item("IVS_CFG");
            if (oUDT.GetByKey("1"))
            {
                usr = oUDT.UserFields.Fields.Item("U_UserName").Value.ToString();
                pwd = Tools.Base64Decode(oUDT.UserFields.Fields.Item("U_Password").Value.ToString());
                url = oUDT.UserFields.Fields.Item("U_Url").Value.ToString();
            }
            else
            {
                sbo_application.MessageBox("Configuracion no encontrada");
                return "CREADA";
            }

            var Login = new UserObjects.Login { Usuario = usr, Password = pwd };
            var response = ExecuteRequestWithTimeout(() => Tools.RequestHttp($"{url}/api/invas/rest/usuario/loginWS", RestSharp.Method.POST, Login, "", out HttpStatusCode st), timeout);
            if (response == null)
            {
                sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                return "";
            }
            dynamic LoginToken = response.DeserializeJsonToDynamic();

            if (!string.IsNullOrEmpty(LoginToken.token.ToString()))
            {
                aut = $"authorization:Bearer {LoginToken.token}";
                try
                {
                    response = ExecuteRequestWithTimeout(() => Tools.RequestHttp($"{url}/api/invas/rest/os/ConsultarOs", RestSharp.Method.POST, content, aut, out st), timeout);
                    if (response == null)
                    {
                        sbo_application.StatusBar.SetText("El tiempo de espera maximo fue superado para esta transacción", BoMessageTime.bmt_Short);
                        return "";
                    }
                    dynamic cab = response.DeserializeJsonToDynamic();

                    if (cab.ContainsKey("error"))
                        return "CREADA";

                    return cab.listaOs[0].estado;
                }
                catch (Exception ex)
                {
                    sbo_application.StatusBar.SetText(ex.Message, BoMessageTime.bmt_Short);
                    return "CREADA";
                }
            }

            return LoginToken.mensaje;
        }


    }
}
