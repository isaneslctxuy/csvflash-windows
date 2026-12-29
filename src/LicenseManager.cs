using System;
using System.IO;
using System.Net;
using System.Text;

namespace CSVFlash
{
    public sealed class LicenseStatus
    {
        public bool IsPro;
        public string LicenseKey;
        public string Message;
    }

    public static class LicenseManager
    {
        public const string CreemCheckoutUrl = "https://www.creem.io/product/prod_38iY0u6Qnt983ZrEqkXEYF";
        public const string VerifyEndpoint = "https://citeready.crismon.studio/api/license/verify";
        public const int FreeExportRowLimit = 5000;

        private static string StorePath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CSVFlash");
                Directory.CreateDirectory(dir);
                return Path.Combine(dir, "license.dat");
            }
        }

        public static LicenseStatus LoadCached()
        {
            LicenseStatus st = new LicenseStatus();
            try
            {
                if (File.Exists(StorePath))
                {
                    string[] lines = File.ReadAllLines(StorePath, Encoding.UTF8);
                    if (lines.Length >= 2 && lines[0] == "PRO_ACTIVE" && !string.IsNullOrWhiteSpace(lines[1]))
                    {
                        st.IsPro = true;
                        st.LicenseKey = lines[1].Trim();
                        st.Message = "CSVFlash Pro Activated";
                    }
                }
            }
            catch
            {
                // Ignore corrupted cache
            }
            return st;
        }

        public static LicenseStatus ActivateOnline(string rawKey)
        {
            LicenseStatus res = new LicenseStatus();
            string key = (rawKey ?? string.Empty).Trim();
            if (key.Length < 8)
            {
                res.Message = "Please enter a valid Creem License Key.";
                return res;
            }

            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(VerifyEndpoint);
                req.Method = "POST";
                req.ContentType = "application/json";
                req.Timeout = 15000;

                string machine = Environment.MachineName ?? "windows-pc";
                string jsonBody = "{\"key\":\"" + EscJson(key) + "\",\"instanceName\":\"csvflash-" + EscJson(machine) + "\",\"product\":\"csvflash\"}";
                byte[] payload = Encoding.UTF8.GetBytes(jsonBody);
                req.ContentLength = payload.Length;
                using (Stream s = req.GetRequestStream())
                {
                    s.Write(payload, 0, payload.Length);
                }

                string respText = string.Empty;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    respText = sr.ReadToEnd();
                }

                bool valid = respText.IndexOf("\"valid\":true", StringComparison.OrdinalIgnoreCase) >= 0 ||
                             respText.IndexOf("\"valid\": true", StringComparison.OrdinalIgnoreCase) >= 0 ||
                             respText.IndexOf("\"status\":\"active\"", StringComparison.OrdinalIgnoreCase) >= 0;

                if (valid)
                {
                    File.WriteAllLines(StorePath, new string[] { "PRO_ACTIVE", key }, Encoding.UTF8);
                    res.IsPro = true;
                    res.LicenseKey = key;
                    res.Message = "CSVFlash Pro unlocked! All limits removed.";
                }
                else
                {
                    res.Message = "License key could not be verified. Please double-check your key from your Creem receipt.";
                }
            }
            catch (WebException wex)
            {
                string detail = wex.Message;
                if (wex.Response != null)
                {
                    try
                    {
                        using (StreamReader sr = new StreamReader(wex.Response.GetResponseStream(), Encoding.UTF8))
                        {
                            detail = sr.ReadToEnd();
                        }
                    }
                    catch { }
                }
                res.Message = "Verification failed: " + detail;
            }
            catch (Exception ex)
            {
                res.Message = "Activation error: " + ex.Message;
            }
            return res;
        }

        private static string EscJson(string s)
        {
            return (s ?? string.Empty).Replace("\\", "\\\\").Replace("\"", "\\\"");
        }
    }
}
