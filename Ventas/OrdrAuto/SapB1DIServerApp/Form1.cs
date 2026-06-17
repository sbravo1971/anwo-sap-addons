using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection.Emit;
using System.Text;
using System.Windows.Forms;

namespace SapB1DIServerApp
{
    public partial class Form1 : Form
    {
        private List<DocumentoVenta> documentos;
        private string sessionID;
        public Form1()
        {
            InitializeComponent();
        }

        private void btnCargar_Click(object sender, EventArgs e)
        {
            documentos = CargarDocumentos("ORDR - Documents.csv", "RDR1 - Document_Lines.csv");
            dataGridView1.DataSource = documentos.Select(d => new { d.DocNum, d.CardCode, d.DocDate ,d.DocDueDate,d.DocTotal, d.DocCurrency , d.DocRate}).ToList();
        }

        private void btnGenerarSAP_Click(object sender, EventArgs e)
        {
            sessionID = LoginDIServer();
            if (string.IsNullOrEmpty(sessionID))
            {
                MessageBox.Show("Error al conectar con DI Server.");
                return;
            }

            foreach (var doc in documentos)
            {
                var xml = GenerarXMLDI(doc, sessionID);
                var resp = EnviarADIServer(xml);
                MessageBox.Show(resp, $"Respuesta DocEntry {doc.DocNum}");
            }

            LogoutDIServer(sessionID);
        }

        private List<DocumentoVenta> CargarDocumentos(string cabeceraPath, string lineasPath)
        {
            var documentos = new List<DocumentoVenta>();
            var lineas = new List<LineaDocumentoVenta>();

            foreach (var linea in File.ReadAllLines(cabeceraPath).Skip(1))
            {
                var cols = linea.Split(';');
                documentos.Add(new DocumentoVenta
                {
                    DocNum      = cols[0],
                    CardCode    = cols[1],
                    DocDate     = cols[2],
                    DocDueDate  = cols[3],
                    DocTotal    = cols[4],
                    DocCurrency = cols[5],
                    DocRate     = cols[6]
                });
            }

            foreach (var linea in File.ReadAllLines(lineasPath).Skip(1))
            {
                var cols = linea.Split(';');
                lineas.Add(new LineaDocumentoVenta
                {
                    DocNum = cols[0],
                    ItemCode = cols[1],
                    Quantity = cols[2],
                    Price = cols[3]
                });
            }

            foreach (var doc in documentos)
            {
                doc.Lineas = lineas.Where(l => l.DocNum == doc.DocNum).ToList();
            }

            return documentos;
        }

        private string LoginDIServer()
        {
            string loginXml = "<Envelope xmlns=\"http://schemas.xmlsoap.org/soap/envelope/\"><Body><Login xmlns=\"http://www.sap.com/SBO/DIS\"><CompanyDB>Anwo_Produccion</CompanyDB><UserName>manager</UserName><Password>Solo_ti22</Password><Language>ES</Language></Login></Body></Envelope>";
            var respuesta = EnviarADIServer(loginXml);

            var tagInicio = "<SessionID>";
            var tagFin = "</SessionID>";
            var inicio = respuesta.IndexOf(tagInicio) + tagInicio.Length;
            var fin = respuesta.IndexOf(tagFin);

            if (inicio >= tagInicio.Length && fin > inicio)
            {
                return respuesta.Substring(inicio, fin - inicio);
            }

            return string.Empty;
        }

        private void LogoutDIServer(string sessionId)
        {
            string logoutXml = $"<Envelope xmlns=\"http://schemas.xmlsoap.org/soap/envelope/\"><Body><Logout xmlns=\"http://www.sap.com/SBO/DIS\"><SessionID>{sessionId}</SessionID></Logout></Body></Envelope>";
            EnviarADIServer(logoutXml);
        }

        private string GenerarXMLDI(DocumentoVenta doc, string sessionId)
        {
            var xml = new StringBuilder();
            xml.AppendLine("<Envelope xmlns=\"http://schemas.xmlsoap.org/soap/envelope/\">");
            xml.AppendLine("<Body><AddObject xmlns=\"http://www.sap.com/SBO/DIS\">");
            xml.AppendLine($"<SessionID>{sessionId}</SessionID>");
            xml.AppendLine("<BOM><BO>");
            xml.AppendLine("<AdmInfo><Object>oOrders</Object></AdmInfo>");
            xml.AppendLine("<Documents><row>");
            xml.AppendLine($"<CardCode>{doc.CardCode}</CardCode>");
            xml.AppendLine($"<DocDate>{doc.DocDate}</DocDate>");
            xml.AppendLine($"<DocDueDate>{doc.DocDate}</DocDueDate>");
            xml.AppendLine($"<DocCurrency>{doc.DocDate}</DocCurrency>");
            xml.AppendLine($"<DocRate>{doc.DocDate}</DocRate>");
            xml.AppendLine("</row></Documents>");
            xml.AppendLine("<Document_Lines>");
            foreach (var linea in doc.Lineas)
            {
                xml.AppendLine("<row>");
                xml.AppendLine($"<ItemCode>{linea.ItemCode}</ItemCode>");
                xml.AppendLine($"<Quantity>{linea.Quantity}</Quantity>");
                xml.AppendLine($"<Price>{linea.Price}</Price>");
                xml.AppendLine("</row>");
            }
            xml.AppendLine("</Document_Lines>");
            xml.AppendLine("</BO></BOM>");
            xml.AppendLine("</AddObject></Body></Envelope>");
            return xml.ToString();
        }

        private string EnviarADIServer(string xml)
        {
            var request = (HttpWebRequest)WebRequest.Create("http://AWQASERVER:30000/DIserver");
            request.Method = "POST";
            request.ContentType = "text/xml; charset=utf-8";
            request.KeepAlive = false;

            using (var streamWriter = new StreamWriter(request.GetRequestStream()))
            {
                streamWriter.Write(xml);
                streamWriter.Flush();
            }

            using (var response = (HttpWebResponse)request.GetResponse())
            {
                using (var reader = new StreamReader(response.GetResponseStream()))
                {
                    return reader.ReadToEnd();
                }
            }

        }

        private void btnSalir_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }
    }

    public class DocumentoVenta
    {
        public string DocNum { get; set; }
        public string CardCode { get; set; }
        public string DocDate { get; set; }
        public string DocDueDate { get; set; }

        public string DocCurrency  { get; set; }

        public string DocRate        { get; set; }

        public string DocTotal { get; set; }
        public List<LineaDocumentoVenta> Lineas { get; set; } = new List<LineaDocumentoVenta>();
    }


    public class LineaDocumentoVenta
    {
        public string DocNum { get; set; }
        public string LineNum { get; set; }
        public string ItemCode { get; set; }
        public string Quantity { get; set; }
        public string Price { get; set; }
        public string Currency { get; set; }
        public string WhsCode { get; set; }
        public string SlpCode { get; set; }
        public string OcrCode { get; set; }
        public string Project { get; set; }

    }

}
