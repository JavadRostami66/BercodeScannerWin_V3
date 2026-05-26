using Microsoft.SharePoint.Client;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Net.Http;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;

namespace BercodeScannerWin
{
    public sealed class SharePointAuthService
    {
        public ClientContext CreateAuthenticatedContext(string siteUrl, string accessToken = null)
        {
            var ctx = new ClientContext(siteUrl);
            if (string.IsNullOrEmpty(accessToken))
            {
                accessToken = AcquireAccessToken(siteUrl);
            }

            ctx.ExecutingWebRequest += (sender, e) =>
            {
                e.WebRequestExecutor.RequestHeaders["Authorization"] = "Bearer " + accessToken;
                e.WebRequestExecutor.RequestHeaders["X-FORMS_BASED_AUTH_ACCEPTED"] = "f";
            };

            return ctx;
        }

        public string AcquireAccessToken(string siteUrl)
        {
            var tenantId = ConfigurationManager.AppSettings["TenantId"];
            var clientId = ConfigurationManager.AppSettings["ClientId"];
            var certificateThumbprint = ConfigurationManager.AppSettings["CertificateThumbprint"];

            if (string.IsNullOrWhiteSpace(tenantId) ||
                string.IsNullOrWhiteSpace(clientId) ||
                string.IsNullOrWhiteSpace(certificateThumbprint))
            {
                throw new InvalidOperationException("Missing authentication configuration. Add TenantId, ClientId and CertificateThumbprint to App.config.");
            }

            string tokenEndpoint = $"https://login.microsoftonline.com/{tenantId}/oauth2/token";
            string spHost = new Uri(siteUrl).Host;
            string resource = $"https://{spHost}";
            X509Certificate2 certificate = FindCertificateByThumbprint(certificateThumbprint);

            if (certificate == null)
            {
                throw new InvalidOperationException("Certificate was not found in the CurrentUser or LocalMachine personal certificate store.");
            }

            if (!certificate.HasPrivateKey)
            {
                throw new InvalidOperationException("Certificate was found, but it does not have a private key.");
            }

            using (var client = new HttpClient())
            {
                string clientAssertion = BuildClientAssertion(clientId, tokenEndpoint, certificate);
                var pairs = new List<KeyValuePair<string, string>>
                {
                    new KeyValuePair<string, string>("grant_type", "client_credentials"),
                    new KeyValuePair<string, string>("client_id", clientId),
                    new KeyValuePair<string, string>("client_assertion_type", "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"),
                    new KeyValuePair<string, string>("client_assertion", clientAssertion),
                    new KeyValuePair<string, string>("resource", resource)
                };

                var content = new FormUrlEncodedContent(pairs);
                var resp = client.PostAsync(tokenEndpoint, content).GetAwaiter().GetResult();
                var json = resp.Content.ReadAsStringAsync().GetAwaiter().GetResult();

                if (!resp.IsSuccessStatusCode)
                {
                    throw new InvalidOperationException("Failed to acquire access token. Response: " + json);
                }

                string token = ExtractJsonValue(json, "access_token");
                if (string.IsNullOrEmpty(token))
                {
                    throw new InvalidOperationException("access_token not found in token response.");
                }

                return token;
            }
        }

        private static X509Certificate2 FindCertificateByThumbprint(string thumbprint)
        {
            string normalizedThumbprint = NormalizeThumbprint(thumbprint);
            foreach (StoreLocation storeLocation in new[] { StoreLocation.CurrentUser, StoreLocation.LocalMachine })
            {
                using (var store = new X509Store(StoreName.My, storeLocation))
                {
                    store.Open(OpenFlags.ReadOnly);
                    foreach (var certificate in store.Certificates)
                    {
                        if (NormalizeThumbprint(certificate.Thumbprint) == normalizedThumbprint)
                        {
                            return certificate;
                        }
                    }
                }
            }

            return null;
        }

        private static string NormalizeThumbprint(string thumbprint)
        {
            return string.IsNullOrWhiteSpace(thumbprint)
                ? ""
                : thumbprint.Replace(" ", "").Replace("\u200e", "").Replace("\u200f", "").ToUpperInvariant();
        }

        private static string BuildClientAssertion(string clientId, string audience, X509Certificate2 certificate)
        {
            long now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            string headerJson = "{\"alg\":\"RS256\",\"typ\":\"JWT\",\"x5t\":\"" + Base64UrlEncode(certificate.GetCertHash()) + "\"}";
            string payloadJson = "{\"aud\":\"" + EscapeJsonString(audience) + "\",\"iss\":\"" + EscapeJsonString(clientId) + "\",\"sub\":\"" + EscapeJsonString(clientId) + "\",\"jti\":\"" + Guid.NewGuid().ToString() + "\",\"nbf\":" + now + ",\"exp\":" + (now + 600) + "}";
            string unsignedToken = Base64UrlEncode(Encoding.UTF8.GetBytes(headerJson)) + "." + Base64UrlEncode(Encoding.UTF8.GetBytes(payloadJson));

            using (RSA privateKey = certificate.GetRSAPrivateKey())
            {
                if (privateKey == null)
                {
                    throw new InvalidOperationException("Certificate private key is not an RSA key.");
                }

                byte[] signature = privateKey.SignData(Encoding.ASCII.GetBytes(unsignedToken), HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
                return unsignedToken + "." + Base64UrlEncode(signature);
            }
        }

        private static string Base64UrlEncode(byte[] value)
        {
            return Convert.ToBase64String(value).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        }

        private static string EscapeJsonString(string value)
        {
            if (value == null) return "";
            return value.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }

        private static string ExtractJsonValue(string json, string key)
        {
            if (string.IsNullOrEmpty(json) || string.IsNullOrEmpty(key)) return null;
            string search = '"' + key + '\"' + ':';
            int idx = json.IndexOf(search, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return null;
            idx = json.IndexOf('"', idx + search.Length);
            if (idx < 0) return null;
            int start = idx + 1;
            int end = json.IndexOf('"', start);
            if (end < 0) return null;
            return json.Substring(start, end - start);
        }
    }
}
