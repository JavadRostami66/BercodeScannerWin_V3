using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace BercodeScannerWin
{
    public static class DefaultPath
    {
        private static string sharePointPath = null;
        public static string SharePointPath
        {
            get
            {
                if (sharePointPath == null)
                {
                    sharePointPath = ConfigurationManager.AppSettings["SharePointPath"];
                }
                return sharePointPath;
            }
        }

        private static string excelFileSharePointPath = null;
        public static string ExcelFileSharePointPath
        {
            get
            {
                if (excelFileSharePointPath == null)
                {
                    excelFileSharePointPath = ConfigurationManager.AppSettings["ExcelFileSharePointPath"];
                }
                return excelFileSharePointPath;
            }
        }

        private static string zplPrinterName = null;
        public static string ZplPrinterName
        {
            get
            {
                if (zplPrinterName == null)
                {
                    zplPrinterName = ConfigurationManager.AppSettings["ZplPrinterName"];
                }
                return zplPrinterName;
            }
        }

        private static string pdfPrinterName = null;
        public static string PdfPrinterName
        {
            get
            {
                if (pdfPrinterName == null)
                {
                    pdfPrinterName = ConfigurationManager.AppSettings["PdfPrinterName"];
                }
                return pdfPrinterName;
            }
        }
    }
}
