using Utiles;
using SAPbouiCOM;
using SAPbobsCOM;
using System;
using System.Collections.Generic;
using System.Text;
using System.Xml;
using System.Data;
using System.IO;
using System.Net;
using System.Xml.Linq;

namespace CostoProducto.AddonForms
{
	internal static class FrmAuditoria
	{
		private static class FormDesign
		{
			public const string FormMenu = "wms.08";
			public const string FormType = "audit";
			public const string BttOK = "1";
			public const string BttCancel = "2";
			public const string GrdStock = "3";
		}

		internal static void FormLoad(ref MenuEvent oMenuEvent, out bool bBubbleEvent, ref SAPbouiCOM.Application sbo_application)
		{
			bBubbleEvent = true;
			if (oMenuEvent.MenuUID == FormDesign.FormMenu)
			{
				FormCreationParams FormCreationPackage;
                if (!oMenuEvent.BeforeAction)
				{
					FormCreationPackage = (FormCreationParams)sbo_application.CreateObject(BoCreatableObjectType.cot_FormCreationParams);
					try
					{
						string contenidoArchivo = Properties.Resources.ResourceManager.GetString(FormDesign.FormType);
						string date = DateTime.Now.ToString("yyyyMMdd");
						string time = DateTime.Now.ToString("hh:mm");

						XmlDocument xmlFormulario = new XmlDocument();
						xmlFormulario.LoadXml(contenidoArchivo);

						FormCreationPackage.XmlData = xmlFormulario.InnerXml;
						FormCreationPackage.UniqueID = Tools.Random().ToString();
                        Form oForm = sbo_application.Forms.AddEx(FormCreationPackage);

                        try
						{
							var Grid = oForm.Items.Item(FormDesign.GrdStock).Specific as Grid;
							var sql =
@"
SELECT 
T1.""ItemCode"" + '-' + T1.""ItemName""  as ""Producto"",
T2.""WhsCode"",

null as ""Tipo Transaccion"",
null as ""Fecha Transaccion"",
null as ""Hora Transaccion"",
null as ""Numero Transaccion"",
null as ""Cantidad"",


T0.""U_Cantidad""  ""Cantidad INVAS"",
T0.""U_CantidadSAP"" ""Cantidad SAP"",
T0.""U_Cantidad""-T0.""U_CantidadSAP"" ""Diferencia (WMS-SAP)"",
1 as ""Orden""

FROM ""@IVS_DSTOCK""  T0
INNER JOIN ""OITM"" T1 on T1.""ItemCode""=T0.""U_ItemCode""
INNER JOIN ""OITW"" T2 on T2.""ItemCode"" = T1.""ItemCode""
INNER JOIN ""@IVS_EQUIVALENCIAS"" T3 on T3.""U_B1Value""=T2.""WhsCode"" and T3.""U_InvasValue""=T0.""U_Sitio""
INNER JOIN ""@IVS_HSTOCK"" T4 on T4.""DocEntry""=T0.""DocEntry""

WHERE T0.""DocEntry"" =(select max(""DocEntry"") from ""@IVS_HSTOCK"")
GROUP BY T1.""ItemCode"",
T1.""ItemName"",
T2.""WhsCode"",
T0.""U_Cantidad"",
T0.""U_CantidadSAP""
HAVING (T0.""U_Cantidad""-T0.""U_CantidadSAP"")<>0

union all

SELECT
T1.""ItemCode"" + '-' + T1.""ItemName""  as ""Producto"",
T2.""WhsCode"",
T4.""TransType"" as ""Tipo Transaccion"",
T4.""CreateDate"" as ""Fecha Transaccion"",
T4.""DocTime"" as ""Hora Transaccion"",
cast(T4.""DocNum"" as varchar(50)) as ""Numero Transaccion"",
T4.""Cantidad"" as ""Cantidad"",
null  ""Cantidad INVAS"",
null ""Cantidad SAP"",
null ""Diferencia (WMS-SAP)"",
2

FROM ""@IVS_DSTOCK""  T0
INNER JOIN ""OITM"" T1 on T1.""ItemCode""=T0.""U_ItemCode""
INNER JOIN ""OITW"" T2 on T2.""ItemCode"" = T1.""ItemCode""
INNER JOIN ""@IVS_EQUIVALENCIAS"" T3 on T3.""U_B1Value""=T2.""WhsCode"" and T3.""U_InvasValue""=T0.""U_Sitio""
INNER JOIN
(
	select
		A.""TransNum"",
		case A.""TransType""
			when '13' then 'Factura de ventas'
			when '14' then 'Nota de credito'
			when '15' then 'Entrega'
			when '16' then 'Devoluciones'
			when '18' then 'Factura de proveedores'
			when '19' then 'Nota de credito proveedores'
			when '20' then 'Entrada de mercaderias proveedores'
			when '21' then 'Devolucion proveedores'
			when '59' then 'Entrada de mercaderia'
			when '60' then 'Salida de mercaderia'
			when '67' then 'Transferencia de stock'
			else cast(A.""TransType"" as varchar(100))
		end as ""TransType"",
		A.""BASE_REF"" as ""DocNum"",
		A.""CreateDate"",
		A.""DocTime"",
		B.""U_NAME"" as ""User"",
		case when A.""InQty"">0 then -A.""InQty"" else A.""OutQty"" end as ""Cantidad"",
		A.""ItemCode"",
		A.""Warehouse""

	from OINM A
	inner join OUSR B on A.""UserSign""=B.""USERID""
	where A.""DataSource""='I' and A.""CreateDate"">=(select max(""CreateDate"") from ""@IVS_HSTOCK"") and A.""TransType""<>'10000071'

	union all

	select
		A.""TransNum"",
		'Contabilizacion stocks',
		A.""BASE_REF"" as ""DocNum"",
		A.""CreateDate"",
		A.""DocTime"",
		B.""U_NAME"" as ""User"",
		case when A.""InQty"">0 then -A.""InQty"" else A.""OutQty"" end as ""Cantidad"",
		A.""ItemCode"",
		A.""Warehouse""


	from OINM A
	inner join OUSR B on A.""UserSign""=B.""USERID""
	where A.""DataSource""='I' and A.""CreateDate"">=(select max(""CreateDate"") from ""@IVS_HSTOCK"") and A.""TransType""='10000071' and (select AA.""DataSource"" from OINC AA where AA.""DocEntry""=A.""CreatedBy"")='I'

	union all

	select
		null,
		'Recuento inventario',
		A.DocNum,
		A.""CreateDate"",
		A.""CreateTime"",
		C.""U_NAME"" as ""User"",
		B.""Difference"",
		B.""ItemCode"",
		B.""WhsCode""


	from OINC A
	inner join INC1 B on A.""DocEntry""=B.""DocEntry""
	inner join OUSR C on A.""UserSign""=C.""USERID""
	where A.""DataSource"" in ('O','S') and A.""CreateDate"">=(select max(""CreateDate"") from ""@IVS_HSTOCK"") and A.""Status""='O'
) T4 on T4.""ItemCode""=T1.""ItemCode"" and T4.""Warehouse""=T2.""WhsCode""


WHERE T0.""DocEntry"" =(select max(""DocEntry"") from ""@IVS_HSTOCK"")

union all

SELECT
T1.""ItemCode"" + '-' + T1.""ItemName""  as ""Producto"",
T2.""WhsCode"",
'ZTotal' as ""Tipo Transaccion"",
null as ""Fecha Transaccion"",
null as ""Hora Transaccion"",
null as ""Numero Transaccion"",
sum(T4.Cantidad) as ""Cantidad"",
null  ""Cantidad INVAS"",
null ""Cantidad SAP"",
null ""Diferencia (WMS-SAP)"",
3

FROM ""@IVS_DSTOCK""  T0
INNER JOIN ""OITM"" T1 on T1.""ItemCode""=T0.""U_ItemCode""
INNER JOIN ""OITW"" T2 on T2.""ItemCode"" = T1.""ItemCode""
INNER JOIN ""@IVS_EQUIVALENCIAS"" T3 on T3.""U_B1Value""=T2.""WhsCode"" and T3.""U_InvasValue""=T0.""U_Sitio""
INNER JOIN
(
	select
		A.""TransNum"",
		case A.""TransType""
			when '13' then 'Factura de ventas'
			when '14' then 'Nota de credito'
			when '15' then 'Entrega'
			when '16' then 'Devoluciones'
			when '18' then 'Factura de proveedores'
			when '19' then 'Nota de credito proveedores'
			when '20' then 'Entrada de mercaderias proveedores'
			when '21' then 'Devolucion proveedores'
			when '59' then 'Entrada de mercaderia'
			when '60' then 'Salida de mercaderia'
			when '67' then 'Transferencia de stock'
			else cast(A.""TransType"" as varchar(100))
		end as ""TransType"",
		A.""BASE_REF"" as ""DocNum"",
		A.""CreateDate"",
		A.""DocTime"",
		B.""U_NAME"" as ""User"",
		case when A.""InQty"">0 then -A.""InQty"" else A.""OutQty"" end as ""Cantidad"",
		A.""ItemCode"",
		A.""Warehouse""

	from OINM A
	inner join OUSR B on A.""UserSign""=B.""USERID""
	where A.""DataSource""='I' and A.""CreateDate"">='20200902' and A.""TransType""<>'10000071'

	union all

	select
		A.""TransNum"",
		'Contabilizacion stocks',
		A.""BASE_REF"" as ""DocNum"",
		A.""CreateDate"",
		A.""DocTime"",
		B.""U_NAME"" as ""User"",
		case when A.""InQty"">0 then -A.""InQty"" else A.""OutQty"" end as ""Cantidad"",
		A.""ItemCode"",
		A.""Warehouse""


	from OINM A
	inner join OUSR B on A.""UserSign""=B.""USERID""
	where A.""DataSource""='I' and A.""CreateDate"">='20200902' and A.""TransType""='10000071' and (select AA.""DataSource"" from OINC AA where AA.""DocEntry""=A.""CreatedBy"")='I'

	union all

	select
		null,
		'Recuento inventario',
		A.DocNum,
		A.""CreateDate"",
		A.""CreateTime"",
		C.""U_NAME"" as ""User"",
		B.""Difference"",
		B.""ItemCode"",
		B.""WhsCode""


	from OINC A
	inner join INC1 B on A.""DocEntry""=B.""DocEntry""
	inner join OUSR C on A.""UserSign""=C.""USERID""
	where A.""DataSource"" in ('O','S') and A.""CreateDate"">='20200902' and A.""Status""='O'
) T4 on T4.""ItemCode""=T1.""ItemCode"" and T4.""Warehouse""=T2.""WhsCode""


WHERE T0.""DocEntry""=(select max(""DocEntry"") from ""@IVS_HSTOCK"")
group by
T1.""ItemCode"",
T1.""ItemName"",
T0.""U_Sitio"",
T2.""WhsCode""

order by 1,2,11,4,5

";
							Grid.DataTable.ExecuteQuery(sql);

							Grid.CollapseLevel = 1;
							Grid.CollapseLevel = 2;
							((EditTextColumn)Grid.Columns.Item(10)).Visible = false;
						}
						catch (Exception e) { sbo_application.MessageBox(e.Message); }

						oForm.Visible = true;
					}
					catch (Exception e)
					{
						sbo_application.MessageBox(e.Message);
					}
				}
			}
		}
	}
}
