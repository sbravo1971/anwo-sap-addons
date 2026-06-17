using CapaEntidades;
using CapaNegocios;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.IO;

using iText.Forms;
using iText.Forms.Fields;
using iText.Kernel.Pdf;
using iText.Layout;
using iText.Layout.Element;
using System.Security.Cryptography;
using iText.Layout.Borders;
using iText.IO.Image;
using Image = iText.Layout.Element.Image;
using iText.Kernel.Pdf.Event;
using iText.Kernel.Pdf.Canvas;
using iText.Layout.Properties;
using iText.Kernel.Colors;
using System.Net;
using iText.Commons.Actions;
using iText.Kernel.Pdf.Xobject;
using Microsoft.Extensions.Logging;

using System.Net.Mail;
using System.Net.Mime;
using iText.IO.Font.Constants;
using iText.IO.Font;
using iText.Kernel.Font;

using iText.Kernel.Geom;

using iText.Kernel.Pdf.Action;
using iText.Kernel.Pdf.Canvas.Draw;
using System.Web.UI;
using iTextSharp.text.pdf;
using PdfPage = iText.Kernel.Pdf.PdfPage;
using iText.Kernel;
using System.Windows.Forms.VisualStyles.VisualStyleElement.ListView;
using iText.IO.Font.Otf.Lookuptype8;


namespace CartolaCuentaCorriente
{
    public partial class Form1 : Form
    {
        string nombreCLiente = "";
        string mailCobranza = "";
        int prorroga = 0;
        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            cargaClientes();
        }

        public void cargaClientes()
        {
            try
            {
                try
                {
                    List<entCliente> clientes = negCliente.cargaClientes2();
                    //DataTable clientes = negCliente.cargaCliente();
                    dataGridViewClientes.DataSource = negCliente.cargaCliente();

                    foreach (entCliente cli in clientes)
                    {
                        string cardcode = cli.CardCode;
                        crearCartolaPdf(cardcode);
                        //dataGridViewRecorridoCliente.DataSource = negCliente.buscaClienteUnico(cardcode);
                    }
                }

                finally
                {

                }
                // return null;
            }
            catch (Exception ex)
            { 
                
            }
        }

        public void crearCartolaPdf(string cardcode)
        {
            int cantidadDocumentos = 0;
            int totalPendiente = 0;
            int resumenFacturas = 0;
            int resumenCheques = 0;
            int acumuladoF = 0;
            int acumuladoC = 0;

            String destino = "C:/Temp/" + cardcode + ".pdf";
            var writer = new iText.Kernel.Pdf.PdfWriter(destino);
            var pdf = new iText.Kernel.Pdf.PdfDocument(writer);
            var document = new Document(pdf);

            Image logoCabecera = new Image(ImageDataFactory.Create("C:/inetpub/wwwroot/PortalTI/img/CabeceraCotizacion3.jpg")).SetHeight(78).SetWidth(530);
            Image logoPie = new Image(ImageDataFactory.Create("C:/inetpub/wwwroot/PortalTI/img/PieCotizacion.jpg")).SetHeight(80).SetWidth(530);
            Image logoPublicidad = new Image(ImageDataFactory.Create("C:/inetpub/wwwroot/PortalTI/img/logoPublicidad.jpg")).SetHeight(120).SetWidth(530);

            Table cabecera = new Table(1).UseAllAvailableWidth().SetBorder(Border.NO_BORDER).SetHeight(134);
            Cell cellC = new Cell().Add((logoCabecera)).SetBorder(Border.NO_BORDER);
            Paragraph titulo = new Paragraph("CARTOLA CUENTA CORRIENTE ANWO").SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER).SetFontSize(16);

            Table tCliente = new Table(new float[] { 1, 1 }).SetWidth(UnitValue.CreatePercentValue(100)).SetHorizontalAlignment(iText.Layout.Properties.HorizontalAlignment.LEFT).SetBorderCollapse(BorderCollapsePropertyValue.SEPARATE).SetPadding(0).SetBorder(new SolidBorder(ColorConstants.BLACK, 1)).SetBorderRadius(new BorderRadius(5));
            Table tGeneral = new Table(new float[] { 1, 2 }).SetWidth(UnitValue.CreatePercentValue(100)).SetHorizontalAlignment(iText.Layout.Properties.HorizontalAlignment.LEFT).SetBorderCollapse(BorderCollapsePropertyValue.SEPARATE).SetPadding(0).SetBorder(new SolidBorder(ColorConstants.BLACK, 1)).SetBorderRadius(new BorderRadius(5));
            Table tDetalleFactura = new Table(9).SetWidth(UnitValue.CreatePercentValue(100)).SetBorderCollapse(BorderCollapsePropertyValue.SEPARATE).SetPadding(0).SetBorder(new SolidBorder(ColorConstants.BLACK, 1)).SetBorderRadius(new BorderRadius(5));
            Table tDetalleCheque = new Table(9).SetWidth(UnitValue.CreatePercentValue(100)).SetBorderCollapse(BorderCollapsePropertyValue.SEPARATE).SetPadding(0).SetBorder(new SolidBorder(ColorConstants.BLACK, 1)).SetBorderRadius(new BorderRadius(5));
            Table tResumen = new Table(new float[] { 1, 2 }).SetWidth(UnitValue.CreatePercentValue(100)).SetHorizontalAlignment(iText.Layout.Properties.HorizontalAlignment.LEFT).SetBorderCollapse(BorderCollapsePropertyValue.SEPARATE).SetPadding(0).SetBorder(new SolidBorder(ColorConstants.WHITE, 1)).SetBorderRadius(new BorderRadius(5));
            Table tFacturasPorCobrar = new Table(new float[] { 1, 2 }).SetWidth(UnitValue.CreatePercentValue(100)).SetHorizontalAlignment(iText.Layout.Properties.HorizontalAlignment.LEFT).SetBorderCollapse(BorderCollapsePropertyValue.SEPARATE).SetPadding(0).SetBorder(new SolidBorder(ColorConstants.WHITE, 1)).SetBorderRadius(new BorderRadius(5));

            entCliente detalleCLienteGeneral = negCliente.buscaClienteUnico(cardcode);

            Paragraph salto = new Paragraph("");
            Paragraph informacionCliente = new Paragraph("Información Cliente:");
            Paragraph informacionGeneral = new Paragraph("Información General:");
            Paragraph informacionDetalada = new Paragraph("Información Detallada:");
            Paragraph tfac = new Paragraph("Facturas por Cobrar Clientes:");
            Paragraph tChe = new Paragraph("Cheques Diferidos por Cobrar:");
            Paragraph pResumen = new Paragraph("Resumen:");

            //General
            //Cell cellCliente     = new Cell().Add(new Paragraph("Cliente: " + detalleCLienteGeneral.CardCode)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);//.SetBorder(Border.NO_BORDER);
            Cell cellCliente = new Cell().Add(new Paragraph("Cliente: " + detalleCLienteGeneral.CardCode)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9).SetPadding(5);
            Cell cellRut = new Cell().Add(new Paragraph("Rut: " + detalleCLienteGeneral.Rut)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellNombre = new Cell().Add(new Paragraph("Nombre: " + detalleCLienteGeneral.Nombre)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellDireccion = new Cell().Add(new Paragraph("Dirección: " + detalleCLienteGeneral.Direccion)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellCiudad = new Cell().Add(new Paragraph("Ciudad: " + detalleCLienteGeneral.Ciudad)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellComuna = new Cell().Add(new Paragraph("Comuna: " + detalleCLienteGeneral.Comuna)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellEjecutivo = new Cell().Add(new Paragraph("Ejecutivo: " + detalleCLienteGeneral.Ejecutivo)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellEjeCobranza = new Cell().Add(new Paragraph("Ejecutivo Cobranza: " + detalleCLienteGeneral.EjecutivoCobranza)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellContacto = new Cell().Add(new Paragraph("Contacto: " + detalleCLienteGeneral.Contacto)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellCelular = new Cell().Add(new Paragraph("Celular: " + detalleCLienteGeneral.Celular)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellEmail = new Cell().Add(new Paragraph("E-Mail: " + detalleCLienteGeneral.Email)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellCopiaEmail = new Cell().Add(new Paragraph("Copia - E-mail: " + detalleCLienteGeneral.CopiaEmail)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);

            //Detalle
            List<entCliente> clienteDetalle = negCliente.clienteDetalle(cardcode);

            Cell NroDocumentoC = new Cell(1, 1).Add(new Paragraph("Documento: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell DeudaDetalleC = new Cell(1, 1).Add(new Paragraph("Monto: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell PendienteC = new Cell(1, 1).Add(new Paragraph("Pendiente: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell FechaEmisionC = new Cell(1, 1).Add(new Paragraph("Emisión: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell FechaVencimientoC = new Cell(1, 1).Add(new Paragraph("Vencimiento: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell DiasMoraC = new Cell(1, 1).Add(new Paragraph("Mora: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell NroProrrogaC = new Cell(1, 1).Add(new Paragraph("Prorroga: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell OrdenCompraC = new Cell(1, 1).Add(new Paragraph("N° Orden: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));
            Cell AcumuladoC = new Cell(1, 1).Add(new Paragraph("Acumulado: ").SetFontSize(9f).SetTextAlignment(TextAlignment.CENTER).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetFontSize(7));

            foreach (entCliente cli in clienteDetalle)
            {
                if (cli.TipoDocumento != "CHEQUES DIFERIDOS A FECHA X COBRAR")

                {
                    acumuladoF = acumuladoF + cli.Pendiente;
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.NroDocumento.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.DeudaDetalle.ToString("C")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.Pendiente.ToString("C")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.FechaEmision.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7))); //
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.FechaVencimiento.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7))); //
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.DiasMora.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.NroProrroga.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.OrdenCompra.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    //tDetalleFactura.AddCell(new Cell().Add(new Paragraph(cli.Acumulado.ToString("C2")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleFactura.AddCell(new Cell().Add(new Paragraph(acumuladoF.ToString("C")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    resumenFacturas = resumenFacturas + cli.Pendiente;
                }
                else
                {
                    acumuladoC = acumuladoC + cli.Pendiente;
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.NroDocumento.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.DeudaDetalle.ToString("C")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.Pendiente.ToString("C")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.FechaEmision.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7))); //
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.FechaVencimiento.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7))); //
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.DiasMora.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.NroProrroga.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.OrdenCompra.ToString()).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    //tDetalleCheque.AddCell(new Cell().Add(new Paragraph(cli.Acumulado.ToString("C2")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    tDetalleCheque.AddCell(new Cell().Add(new Paragraph(acumuladoC.ToString("C")).SetTextAlignment(TextAlignment.CENTER).SetFontSize(7)));
                    resumenCheques = resumenCheques + cli.Pendiente;
                }

                cantidadDocumentos = cantidadDocumentos + 1;
                totalPendiente = totalPendiente + cli.Pendiente;
            }

            tDetalleFactura.AddHeaderCell(NroDocumentoC).AddHeaderCell(DeudaDetalleC).AddHeaderCell(PendienteC).AddHeaderCell(FechaEmisionC).AddHeaderCell(FechaVencimientoC).AddHeaderCell(DiasMoraC).AddHeaderCell(NroProrrogaC).AddHeaderCell(OrdenCompraC).AddHeaderCell(AcumuladoC);
            tDetalleCheque.AddHeaderCell(NroDocumentoC).AddHeaderCell(DeudaDetalleC).AddHeaderCell(PendienteC).AddHeaderCell(FechaEmisionC).AddHeaderCell(FechaVencimientoC).AddHeaderCell(DiasMoraC).AddHeaderCell(NroProrrogaC).AddHeaderCell(OrdenCompraC).AddHeaderCell(AcumuladoC);


            //Montos
            int disp = totalPendiente - detalleCLienteGeneral.LimiteCredito;
            Cell cellLimite = new Cell().Add(new Paragraph("Límite de crédito: " + detalleCLienteGeneral.LimiteCredito.ToString("C2"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            //Cell cellDeuda             = new Cell().Add(new Paragraph("Deuda: " + detalleCLienteGeneral.Deuda.ToString("C2"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellDisponible = new Cell().Add(new Paragraph("Disponible: " + disp.ToString("C"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellOrdenesPendiente = new Cell().Add(new Paragraph("Ordenes Pendiente: " + detalleCLienteGeneral.OrdenPendiente.ToString("C"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellPendienteDespacho = new Cell().Add(new Paragraph("Pendiente Despacho: " + detalleCLienteGeneral.PendienteDespacho.ToString("C"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell cellDocumentado = new Cell().Add(new Paragraph("Documentado: " + detalleCLienteGeneral.Documentado.ToString("C"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);
            Cell celCondicionPago = new Cell().Add(new Paragraph("Condición de Pago: " + detalleCLienteGeneral.CondicionPago)).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);


            tCliente.AddCell(cellCliente).AddCell(cellRut).AddCell(cellNombre).AddCell(cellDireccion).AddCell(cellCiudad).AddCell(cellComuna).AddCell(cellEjecutivo).AddCell(cellEjeCobranza).AddCell(cellContacto).AddCell(cellCelular).AddCell(cellEmail).AddCell(cellCopiaEmail);

            Cell cellDeuda = new Cell().Add(new Paragraph("Deuda: " + totalPendiente.ToString("C"))).SetTextAlignment(TextAlignment.LEFT).SetFontSize(9);

            tGeneral.AddCell(cellLimite).AddCell(cellDeuda).AddCell(cellDisponible).AddCell(cellPendienteDespacho).AddCell(cellDocumentado).AddCell(celCondicionPago);

            lblCantidadDocumentos.Text = totalPendiente.ToString("C");

            Cell montoTotal = new Cell().Add(new Paragraph("Total: " + totalPendiente.ToString("C"))).SetTextAlignment(TextAlignment.CENTER).SetFontSize(9).SetPadding(5).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetBorder(new SolidBorder(ColorConstants.WHITE, 1));
            Cell totalDocumentos = new Cell().Add(new Paragraph("Documentos: " + cantidadDocumentos)).SetTextAlignment(TextAlignment.CENTER).SetFontSize(9).SetPadding(5).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetBorder(new SolidBorder(ColorConstants.WHITE, 1));

            tFacturasPorCobrar.AddCell(montoTotal).AddCell(totalDocumentos);

            Cell cellPie = new Cell().Add((logoPie));
            Cell cellPublicidad = new Cell().Add((logoPublicidad));

            Cell cellTotFacturas = new Cell().Add(new Paragraph("Total Facturas por Cobrar: " + resumenFacturas.ToString("C"))).SetTextAlignment(TextAlignment.CENTER).SetFontSize(9).SetPadding(5).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetBorder(new SolidBorder(ColorConstants.WHITE, 1));
            Cell cellTotCheques = new Cell().Add(new Paragraph("Total Cheques Diferidos a Fecha por Cobrar: " + resumenCheques.ToString("C"))).SetTextAlignment(TextAlignment.CENTER).SetFontSize(9).SetPadding(5).SetFontColor(ColorConstants.WHITE).SetBackgroundColor(ColorConstants.BLUE).SetBorder(new SolidBorder(ColorConstants.WHITE, 1));

            tResumen.AddCell(cellTotFacturas).AddCell(cellTotCheques);

            Table pie = new Table(1).SetBorder(Border.NO_BORDER).SetMarginTop(500F).SetMarginLeft(10f).AddFooterCell(cellPie).AddCell(cellPublicidad);

            document.Add(logoCabecera).Add(titulo).Add(informacionCliente).Add(tCliente).Add(salto).Add(informacionGeneral).Add(tGeneral).Add(salto).Add(tFacturasPorCobrar).Add(informacionDetalada).Add(tfac).Add(salto).Add(tDetalleFactura).Add(salto).Add(salto).Add(tChe).Add(salto).Add(tDetalleCheque).Add(salto);
            document.Add(pResumen).Add(salto).Add(tResumen).Add(salto).Add(tFacturasPorCobrar).Add(salto).Add(pie);


            document.Close();

            try
            {
                string asunto = "Cartola Cuenta Corriente:" + " " + cardcode.ToString();
                string filename = @"C:\Temp\" + cardcode + ".pdf";
                Attachment data = new Attachment(filename, MediaTypeNames.Application.Octet);
                System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

                nombreCLiente = detalleCLienteGeneral.Nombre;
                mailCobranza = detalleCLienteGeneral.EmailCobranza;

                MailMessage msg = new MailMessage();
                //msg.To.Add(new MailAddress("mpinilla@anwo.cl"));
                msg.To.Add(new MailAddress(detalleCLienteGeneral.Email));
                msg.CC.Add(new MailAddress(detalleCLienteGeneral.CopiaEmail));
                msg.From = new MailAddress("no-reply@anwo.cl");
                msg.Bcc.Add(new MailAddress(detalleCLienteGeneral.EmailCobranza));
                msg.Bcc.Add(new MailAddress("mpinilla@anwo.cl"));
                msg.Bcc.Add(new MailAddress("amundaca@anwo.cl"));
                msg.Subject = "Cartola de Cuenta Corriente: " + cardcode;
                msg.Body = "Estimado cliente, " + detalleCLienteGeneral.Nombre + ", " + detalleCLienteGeneral.Contacto + ", adjuntamos Cartola de Cuenta Corriente.";
                SmtpClient clienteSmtp = new SmtpClient();
                clienteSmtp.Host = "smtp.office365.com";
                clienteSmtp.Port = 587;
                clienteSmtp.UseDefaultCredentials = false;
                clienteSmtp.DeliveryMethod = SmtpDeliveryMethod.Network;
                clienteSmtp.Credentials = new System.Net.NetworkCredential("no-reply@anwo.cl", "nr@anwo2019");
                clienteSmtp.EnableSsl = true;
                msg.Attachments.Add(data);
                msg.AlternateViews.Add(GetEmbeddedImage("C:/inetpub/wwwroot/PortalTI/img/CabeceraCotizacion3.jpg"));
                msg.IsBodyHtml = true;
                clienteSmtp.Send(msg);
                msg.Dispose();
                clienteSmtp.Dispose();
            }

            catch
            {

            }

            finally { }

        }

        public static string ConvertToHtmlFile(DataTable targetTable)
        {
            string myHtmlFile = "";


            if (targetTable == null)
            {
                throw new System.ArgumentNullException("targetTable");
            }
            else
            {
                //Continue.
            }


            //Get a worker object.
            StringBuilder myBuilder = new StringBuilder();


            //Open tags and write the top portion.
            myBuilder.Append("<html xmlns='http://www.w3.org/1999/xhtml'>");
            myBuilder.Append("<head>");
            myBuilder.Append("<title>");
            myBuilder.Append("Page-");
            myBuilder.Append(Guid.NewGuid().ToString());
            myBuilder.Append("</title>");
            myBuilder.Append("</head>");
            myBuilder.Append("<body>");
            myBuilder.Append("<table border='1px' cellpadding='5' cellspacing='0' ");
            myBuilder.Append("style='border: solid 1px Silver; font-size: x-small;'>");


            //Add the headings row.


            myBuilder.Append("<tr align='left' valign='top'>");


            foreach (DataColumn myColumn in targetTable.Columns)
            {
                myBuilder.Append("<td align='left' valign='top'>");
                myBuilder.Append(myColumn.ColumnName);
                myBuilder.Append("</td>");
            }


            myBuilder.Append("</tr>");


            //Add the data rows.
            foreach (DataRow myRow in targetTable.Rows)
            {
                myBuilder.Append("<tr align='left' valign='top'>");


                foreach (DataColumn myColumn in targetTable.Columns)
                {
                    myBuilder.Append("<td align='left' valign='top'>");
                    myBuilder.Append(myRow[myColumn.ColumnName].ToString());
                    myBuilder.Append("</td>");
                }


                myBuilder.Append("</tr>");
            }


            //Close tags.
            myBuilder.Append("</table>");
            myBuilder.Append("</body>");
            myBuilder.Append("</html>");


            //Get the string for return.
            myHtmlFile = myBuilder.ToString();


            return myHtmlFile;
        }


        private AlternateView GetEmbeddedImage(String filePath)
        {
            LinkedResource res = new LinkedResource(filePath);
            res.ContentId = Guid.NewGuid().ToString();
            string htmlBody = @"Estimado cliente,  " + "<br><br> " + nombreCLiente + ", adjuntamos Cartola de Cuenta Corriente." + "<br><br>" + " <img src='cid:" + res.ContentId + @"'/>" + "<br><br> " + "Este mail es generado de manera automatica, por favor no responda a este mensaje.  En caso de cualquier duda comuniquese con su ejecutivo de cobranza. <a href=" + "mailto:" + mailCobranza + " >" + mailCobranza + " </a>.";
            AlternateView alternateView = AlternateView.CreateAlternateViewFromString(htmlBody, null, MediaTypeNames.Text.Html);
            alternateView.LinkedResources.Add(res);
            return alternateView;
        }


    }
}


