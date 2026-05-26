using Microsoft.SharePoint.Client;
using System;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Reflection;
using System.IO;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;


namespace BercodeScannerWin
{
    public partial class Form1 : System.Windows.Forms.Form
    {
        string currentBarcode;
        private readonly SharePointAuthService sharePointAuthService;
        private readonly SharePointFileService sharePointFileService;
        private readonly LabelPrintService labelPrintService;

        public Form1()
        {
            InitializeComponent();
            sharePointAuthService = new SharePointAuthService();
            sharePointFileService = new SharePointFileService();
            labelPrintService = new LabelPrintService();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintProcess();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            textBox1.Text = "";
            textBox1.Focus();
            AddressLable.Text = AddressLable.Text + " " + DefaultPath.SharePointPath;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == ((char)Keys.Enter))
            {
                PrintProcess();
            }
        }

        private void PrintProcess()
        {
            try
            {
                string siteRoot = "https://moeswholesale.sharepoint.com";
                string siteCollection = sharePointFileService.GetSiteCollectionUrl(siteRoot);
                currentBarcode = textBox1.Text;
                labelPrintService.ClearPreview(pdfViewer1);
                label2.Text = "File type:";

                string accessToken = sharePointAuthService.AcquireAccessToken(siteRoot);

                string pdfPath = sharePointFileService.BuildLabelPath(currentBarcode, ".pdf");
                string zplPath = sharePointFileService.BuildLabelPath(currentBarcode, ".ZPLII");

                if (sharePointFileService.TryDownloadFile(siteCollection, accessToken, zplPath, out MemoryStream zplStream, out string zplMessage))
                {
                    label2.Text = "File type: ZPLII";
                    labelPrintService.ProcessZplFile(zplStream, pdfViewer1);
                }
                else if (sharePointFileService.TryDownloadFile(siteCollection, accessToken, pdfPath, out MemoryStream pdfStream, out string pdfMessage))
                {
                    label2.Text = "File type: PDF";
                    labelPrintService.ProcessPdfFile(pdfStream, pdfViewer1);
                }
                else
                {
                    MessageBox.Show("No file found for barcode: " + currentBarcode);
                }

                //UpdateExcelFile();
            }
            catch (Exception error)
            {
                MessageBox.Show("Error: " + error.Message);
            }
            finally
            {
                textBox1.Text = "";
                textBox1.Focus();
            }
        }

        private void UpdateExcelFile()
        {
            var filePath = DownloadExcelFileI();
            Excel.Application excel = null;
            excel = new Excel.Application();
            excel.Visible = false;
            Excel.Workbook wkb = null;
            try
            {
                wkb = Open(excel, filePath);

                //Excel._Worksheet xlWorksheetDigit = wkb.Sheets["Digital"];
                Excel._Worksheet xlWorksheetKent = wkb.Sheets["Kent"];

                Excel.Range xlRangeKent = xlWorksheetKent.UsedRange;
                // Some code goes here
                //Excel.Range searchedRange = excel.get_Range("A1", "XFD1048576");
                Excel.Range currentFindKent = xlRangeKent.Find(currentBarcode);

                if (currentFindKent != null)

                {
                    //dynamic PlNumber = xlWorksheetDigit.Cells[currentFindDigit.Row, 3].Value;
                    //Excel.Range xlRangeKent = xlWorksheetKent.UsedRange;
                    //Excel.Range currentFindKent = xlRangeKent.Find(PlNumber);

                    // Some code goes here
                    //Excel.Range searchedRange = excel.get_Range("A1", "XFD1048576");


                    xlWorksheetKent.Cells[currentFindKent.Row, 22] = "it worked";
                    //displayResult = "Found at \ncolumn - " + currentFindKent.Column +
                    //                            "\nrow - " + currentFindKent.Row;
                }
                else
                {
                    //displayResult = "The searched string \"" + tbInput.Text +
                    //        "\" is not found.";
                }

                //lblResult.Text = displayResult;
                wkb.Save();
                wkb.Close(false);
                excel.Quit();
                Marshal.ReleaseComObject(xlWorksheetKent);
                Marshal.ReleaseComObject(wkb);
                Marshal.ReleaseComObject(excel);

                UploadFileToSharepoint(filePath);
            }
            catch (Exception e )
            {
                wkb.Close(false);
                excel.Quit();
                throw e;
            }
        }

        private void UploadFileToSharepoint(string filePath)
        {
            string siteURL = "https://moeswholesale.sharepoint.com/";
            string LibraryName = "Documents";
            string serverRelUrl = "";

            
            using (var ctx1 = sharePointAuthService.CreateAuthenticatedContext(sharePointFileService.GetSiteCollectionUrl(siteURL)))
            {
                Web web = ctx1.Web;
                List myLibrary = web.Lists.GetByTitle(LibraryName);
                Folder folder = myLibrary.RootFolder;
                ctx1.Load(folder, f => f.ServerRelativeUrl);
                ctx1.ExecuteQuery();
                serverRelUrl = folder.ServerRelativeUrl;
            }

            using (var clientContext = sharePointAuthService.CreateAuthenticatedContext(sharePointFileService.GetSiteCollectionUrl(siteURL)))
            using (System.IO.FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                Microsoft.SharePoint.Client.File.SaveBinaryDirect(clientContext, DefaultPath.ExcelFileSharePointPath + "/" + "test Javad" + ".xlsm" , fs, true);
            }

        }

        private string DownloadExcelFileI()
        {
            try
            {
                string siteRoot = "https://moeswholesale.sharepoint.com";
                using (var ctx = sharePointAuthService.CreateAuthenticatedContext(sharePointFileService.GetSiteCollectionUrl(siteRoot)))
                {
                    Web web = ctx.Web;

                    ctx.Load(web, a => a.ServerRelativeUrl);

                    ctx.ExecuteQuery();
                    //string path = "/:f:/s/MOESOperations2/En1DzPerSR5GtzPZDO7L2BIBkujqsDhHsRLeZBkusARgGw?e=1Egb7u/PL " + textBox1.Text + "/" + textBox1.Text + " Shipping Label" + ".pdf";
                    string path = DefaultPath.ExcelFileSharePointPath + "/" + "test Javad" + ".xlsm";

                    FileInformation fileInfo = Microsoft.SharePoint.Client.File.OpenBinaryDirect(ctx, path);
                    ctx.ExecuteQuery();

                    var filePath = System.IO.Path.GetDirectoryName(Assembly.GetEntryAssembly().Location) + "\\" + "test Javad" + ".xlsm";

                    using (FileStream filestream = new FileStream(filePath, FileMode.Create, System.IO.FileAccess.ReadWrite))
                    {
                        fileInfo.Stream.CopyTo(filestream);
                    }
                    return filePath;
                }
            }
            catch (Exception error)
            {
                if (error.Message.Contains("(404)"))
                {
                    MessageBox.Show("file for barcode number " + textBox1.Text + " could not be found in sharepoint");
                }
                else
                {
                    MessageBox.Show(error.Message);
                }
                return null;
            }
        }

        public static Excel.Workbook Open(Excel.Application excelInstance,
                string fileName, bool readOnly = false, bool editable = true,
                bool updateLinks = true)
        {
            Excel.Workbook book = excelInstance.Workbooks.Open(
                fileName, updateLinks, readOnly,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, editable, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing);
            return book;
        }

        private void textBox1_Leave(object sender, EventArgs e)
        {
            textBox1.Focus();
        }

    }
}
