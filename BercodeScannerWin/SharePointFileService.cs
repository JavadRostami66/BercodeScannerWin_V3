using System;
using System.IO;
using System.Net.Http;

namespace BercodeScannerWin
{
    public sealed class SharePointFileService
    {
        public string GetSiteCollectionUrl(string siteRoot)
        {
            string configured = DefaultPath.ExcelFileSharePointPath;
            if (!string.IsNullOrEmpty(configured))
            {
                var parts = configured.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length >= 2 && string.Equals(parts[0], "sites", StringComparison.OrdinalIgnoreCase))
                {
                    return siteRoot.TrimEnd('/') + "/sites/" + parts[1];
                }
            }

            return siteRoot;
        }

        public string BuildLabelPath(string barcode, string extension)
        {
            return DefaultPath.SharePointPath + "/" + barcode + " SL" + extension;
        }

        public bool FileExists(string siteCollection, string accessToken, string filePath)
        {
            if (TryDownloadFile(siteCollection, accessToken, filePath, out MemoryStream stream, out string message))
            {
                stream.Dispose();
                return true;
            }

            return false;
        }

        public bool TryDownloadFile(string siteCollection, string accessToken, string filePath, out MemoryStream memoryStream, out string message)
        {
            memoryStream = null;
            string endpoint = BuildFileDownloadEndpoint(siteCollection, filePath);
            try
            {
                using (var http = new HttpClient())
                {
                    http.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", accessToken);
                    var response = http.GetAsync(endpoint).GetAwaiter().GetResult();
                    if (!response.IsSuccessStatusCode)
                    {
                        string errorContent = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                        message = $"Endpoint: {endpoint}\nStatus: {(int)response.StatusCode} - {response.ReasonPhrase}\nBody: {errorContent}";
                        return false;
                    }

                    memoryStream = new MemoryStream();
                    response.Content.ReadAsStreamAsync().GetAwaiter().GetResult().CopyTo(memoryStream);
                    memoryStream.Position = 0;
                    message = "OK";
                    return true;
                }
            }
            catch (Exception ex)
            {
                message = ex.Message;
                return false;
            }
        }

        private static string BuildFileDownloadEndpoint(string siteCollection, string filePath)
        {
            return siteCollection.TrimEnd('/') + "/_api/web/GetFileByServerRelativeUrl(@u)/$value?@u='" + Uri.EscapeDataString(filePath) + "'";
        }
    }
}
