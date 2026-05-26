using RawPrint.NetStd;
using Spire.PdfViewer.Forms;
using System;
using System.IO;
using System.Net;
using System.Text;
using System.Windows.Forms;

namespace BercodeScannerWin
{
    public sealed class LabelPrintService
    {
        public void ClearPreview(PdfViewer pdfViewer)
        {
            pdfViewer.CloseDocument();
            pdfViewer.Visible = false;
        }

        public void ProcessZplFile(MemoryStream zplStream, PdfViewer pdfViewer)
        {
            pdfViewer.Visible = true;
            string zplString = Encoding.UTF8.GetString(zplStream.ToArray());

            var request = (HttpWebRequest)WebRequest.Create("http://api.labelary.com/v1/printers/8dpmm/labels/4x6/0/");
            request.Method = "POST";
            request.Accept = "application/pdf";
            request.ContentType = "application/x-www-form-urlencoded";
            byte[] zpl = Encoding.UTF8.GetBytes(zplString);
            request.ContentLength = zpl.Length;

            using (var requestStream = request.GetRequestStream())
            {
                requestStream.Write(zpl, 0, zpl.Length);
            }

            using (var response = (HttpWebResponse)request.GetResponse())
            using (var responseStream = response.GetResponseStream())
            {
                if (responseStream != null)
                {
                    using (MemoryStream previewStream = new MemoryStream())
                    {
                        responseStream.CopyTo(previewStream);
                        previewStream.Position = 0;
                        pdfViewer.LoadFromStream(previewStream);
                    }
                }
            }

            IPrinter printer = new Printer();
            zplStream.Position = 0;
            printer.PrintRawStream(DefaultPath.ZplPrinterName, zplStream, "ZPLLabel");
        }

        public void ProcessPdfFile(MemoryStream pdfStream, PdfViewer pdfViewer)
        {
            pdfViewer.Visible = true;
            pdfViewer.LoadFromStream(pdfStream);

            if (pdfViewer.PageCount <= 0)
            {
                return;
            }

            PrintDialog dialogPrint = new PrintDialog();
            dialogPrint.AllowPrintToFile = true;
            dialogPrint.AllowSomePages = true;
            dialogPrint.PrinterSettings.MinimumPage = 1;
            dialogPrint.PrinterSettings.MaximumPage = pdfViewer.PageCount;
            dialogPrint.PrinterSettings.FromPage = 1;
            dialogPrint.PrinterSettings.ToPage = pdfViewer.PageCount;
            dialogPrint.PrinterSettings.PrinterName = DefaultPath.PdfPrinterName;

            if (dialogPrint.ShowDialog() == DialogResult.OK)
            {
                pdfViewer.PrintSettings.SelectPageRange(dialogPrint.PrinterSettings.FromPage, dialogPrint.PrinterSettings.ToPage);
                pdfViewer.PrintSettings.PrinterName = dialogPrint.PrinterSettings.PrinterName;
                pdfViewer.PrintDoc();
            }
        }
    }
}
