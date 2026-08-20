using System;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Diagnostics;

namespace CaseAnalyzer
{
    class Program
    {
        static void Main(string[] args)
        {
            int port = 55055;
            string prefix = string.Format("http://localhost:{0}/", port);
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            
            HttpListener listener = new HttpListener();
            listener.Prefixes.Add(prefix);
            bool serverStarted = false;

            try {
                listener.Start();
                serverStarted = true;
            } catch (Exception) {
                // Se falhar (ex: porta ocupada ou firewall estrito), roda via arquivo local
                string fallbackUrl = "file:///" + Path.Combine(baseDir, "index.html").Replace("\\", "/");
                StartBrowser(fallbackUrl);
                return;
            }

            if (serverStarted)
            {
                StartBrowser(prefix + "index.html");

                while (true)
                {
                    HttpListenerContext context = null;
                    try {
                        context = listener.GetContext();
                    } catch {
                        break;
                    }

                    HttpListenerRequest req = context.Request;
                    HttpListenerResponse res = context.Response;

                    try {
                        if (req.Url.AbsolutePath == "/api/data" && req.HttpMethod == "GET")
                        {
                            string dataPath = Path.Combine(baseDir, "dados.json");
                            string json = "[]";
                            if (File.Exists(dataPath)) {
                                json = File.ReadAllText(dataPath);
                            }
                            
                            byte[] buffer = Encoding.UTF8.GetBytes(json);
                            res.ContentType = "application/json";
                            res.ContentLength64 = buffer.Length;
                            res.OutputStream.Write(buffer, 0, buffer.Length);
                        }
                        else if (req.Url.AbsolutePath == "/api/data" && req.HttpMethod == "POST")
                        {
                            using (var reader = new StreamReader(req.InputStream, req.ContentEncoding))
                            {
                                string json = reader.ReadToEnd();
                                string dataPath = Path.Combine(baseDir, "dados.json");
                                File.WriteAllText(dataPath, json);
                            }
                            byte[] buffer = Encoding.UTF8.GetBytes("{\"success\":true}");
                            res.ContentType = "application/json";
                            res.ContentLength64 = buffer.Length;
                            res.OutputStream.Write(buffer, 0, buffer.Length);
                        }
                        else 
                        {
                            string path = req.Url.AbsolutePath.TrimStart('/');
                            if (string.IsNullOrEmpty(path)) path = "index.html";
                            string fullPath = Path.Combine(baseDir, path);

                            if (File.Exists(fullPath))
                            {
                                byte[] buffer = File.ReadAllBytes(fullPath);
                                if (path.EndsWith(".html")) res.ContentType = "text/html";
                                else if (path.EndsWith(".js")) res.ContentType = "application/javascript";
                                else if (path.EndsWith(".css")) res.ContentType = "text/css";
                                else res.ContentType = "application/octet-stream";
                                
                                res.ContentLength64 = buffer.Length;
                                res.OutputStream.Write(buffer, 0, buffer.Length);
                            }
                            else
                            {
                                res.StatusCode = 404;
                            }
                        }
                    } 
                    catch {
                        res.StatusCode = 500;
                    }
                    finally {
                        try { res.OutputStream.Close(); } catch {}
                    }
                }
            }
        }

        static void StartBrowser(string url)
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = "msedge.exe";
            psi.Arguments = string.Format("--app=\"{0}\"", url);
            psi.UseShellExecute = true;
            try {
                Process.Start(psi);
            } catch {
                try {
                    psi.FileName = "chrome.exe";
                    Process.Start(psi);
                } catch {
                    Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
                }
            }
        }
    }
}
