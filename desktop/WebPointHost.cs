using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

[assembly: AssemblyTitle("WebPoint")]
[assembly: AssemblyProduct("WebPoint — Offline Presentation Studio")]
[assembly: AssemblyVersion("1.2.0.0")]
[assembly: AssemblyFileVersion("1.2.0.0")]

namespace WebPointDesktop
{
    static class Program
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool SetDllDirectory(string lpPathName);

        [DllImport("user32.dll")]
        static extern bool SetProcessDpiAwarenessContext(IntPtr dpiFlag);

        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();

        static void EnablePerMonitorDpi()
        {
            try { if (SetProcessDpiAwarenessContext(new IntPtr(-4))) return; } catch { }
            try { SetProcessDPIAware(); } catch { }
        }

        static string CacheDir
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "WebPoint", "cache");
            }
        }

        [STAThread]
        static void Main(string[] args)
        {
            EnablePerMonitorDpi();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            Directory.CreateDirectory(CacheDir);
            ExtractIfChanged("WebView2Loader.dll", Path.Combine(CacheDir, "WebView2Loader.dll"));
            string htmlPath = Path.Combine(CacheDir, "WebPoint.html");
            ExtractIfChanged("WebPoint.html", htmlPath);

            SetDllDirectory(CacheDir);

            AppDomain.CurrentDomain.AssemblyResolve += (sender, e) =>
            {
                string shortName = new AssemblyName(e.Name).Name + ".dll";
                using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(shortName))
                {
                    if (s == null) return null;
                    byte[] data = new byte[s.Length];
                    s.Read(data, 0, data.Length);
                    return Assembly.Load(data);
                }
            };

            string openFileArg = (args.Length > 0 && File.Exists(args[0])) ? Path.GetFullPath(args[0]) : null;

            try
            {
                RunWebViewForm(htmlPath, openFileArg);
            }
            catch (Exception ex)
            {
                // Fallback to Edge --app mode if WebView2 runtime is missing on another PC
                string edge = FindEdge();
                if (edge != null)
                {
                    string prof = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WebPoint", "EdgeAppProfile");
                    string uri = new Uri(htmlPath).AbsoluteUri;
                    Process.Start(edge, "--app=\"" + uri + "\" --user-data-dir=\"" + prof + "\"");
                }
                else
                {
                    MessageBox.Show("Microsoft Edge WebView2 Runtime is required.\n\nDetails: " + ex.Message,
                        "WebPoint", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        static void RunWebViewForm(string htmlPath, string openFileArg)
        {
            Application.Run(new MainForm(htmlPath, openFileArg));
        }

        static void ExtractIfChanged(string resName, string destPath)
        {
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(resName))
            {
                if (s == null) return;
                if (File.Exists(destPath) && new FileInfo(destPath).Length == s.Length) return;
                using (FileStream fs = File.Create(destPath))
                {
                    s.CopyTo(fs);
                }
            }
        }

        static string FindEdge()
        {
            string[] candidates = new[]
            {
                @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
            };
            foreach (string c in candidates) if (File.Exists(c)) return c;
            return null;
        }
    }

    public class MainForm : Form
    {
        private readonly WebView2 webView;
        private readonly string htmlPath;
        private readonly string openFileArg;
        private FormWindowState prevWindowState = FormWindowState.Maximized;
        private FormBorderStyle prevBorderStyle = FormBorderStyle.Sizable;
        private bool isUnsaved = false;
        private bool forceClose = false;
        private bool closeAfterSave = false;
        private string currentDeckTitle = "Presentation1";
        private string currentFilePath = null;

        public MainForm(string htmlPath, string openFileArg)
        {
            this.htmlPath = htmlPath;
            this.openFileArg = openFileArg;
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Text = "WebPoint — Offline Presentation Studio";
            this.Width = 1360;
            this.Height = 840;
            this.MinimumSize = new Size(920, 600);
            this.WindowState = FormWindowState.Maximized;
            this.StartPosition = FormStartPosition.CenterScreen;
            try
            {
                this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { }

            this.webView = new WebView2();
            this.webView.Dock = DockStyle.Fill;
            this.Controls.Add(this.webView);

            this.Load += MainForm_Load;
            this.FormClosing += MainForm_FormClosing;
        }

        private async void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (!isUnsaved || forceClose) return;
            e.Cancel = true;
            var res = MessageBox.Show(
                "Do you want to save your changes to \"" + currentDeckTitle + "\" before closing?\n\n" +
                "• Yes: Export as .pptx and close\n" +
                "• No: Close without saving\n" +
                "• Cancel: Keep editing",
                "WebPoint — Unsaved Changes",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Warning);

            if (res == DialogResult.Yes)
            {
                closeAfterSave = true;
                try
                {
                    if (webView != null && webView.CoreWebView2 != null)
                    {
                        await webView.CoreWebView2.ExecuteScriptAsync("if(window.WP){ WP.saveDeckSmart ? WP.saveDeckSmart(WP.state.deck) : WP.exportPPTX(WP.state.deck); }");
                    }
                    else
                    {
                        forceClose = true;
                        this.Close();
                    }
                }
                catch
                {
                    forceClose = true;
                    this.Close();
                }
            }
            else if (res == DialogResult.No)
            {
                forceClose = true;
                this.Close();
            }
        }

        private async void MainForm_Load(object sender, EventArgs e)
        {
            string userData = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "WebPoint", "Profile");
            Directory.CreateDirectory(userData);

            var env = await CoreWebView2Environment.CreateAsync(null, userData);
            await webView.EnsureCoreWebView2Async(env);

            var core = webView.CoreWebView2;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.AreDefaultContextMenusEnabled = true;
            core.Settings.AreDevToolsEnabled = true;

            core.WebMessageReceived += (s, ev) =>
            {
                try
                {
                    string json = ev.WebMessageAsJson ?? "";
                    if (json.Contains("\"type\":\"unsaved\""))
                    {
                        isUnsaved = json.Contains("\"value\":true");
                        string tVal = ExtractJsonField(json, "title");
                        if (!string.IsNullOrEmpty(tVal)) currentDeckTitle = tVal;
                        this.Text = currentDeckTitle + (isUnsaved ? " *" : "") + " — WebPoint";
                    }
                    else if (json.Contains("\"type\":\"saveFile\""))
                    {
                        string reqPath = ExtractJsonField(json, "path");
                        string preferFmt = ExtractJsonField(json, "preferFormat");
                        string suggested = ExtractJsonField(json, "suggestedName");
                        string b64Pptx = ExtractJsonField(json, "b64Pptx");
                        string b64Json = ExtractJsonField(json, "b64Json");
                        string targetPath = !string.IsNullOrEmpty(reqPath) ? reqPath : currentFilePath;

                        if (string.IsNullOrEmpty(targetPath))
                        {
                            using (var dlg = new SaveFileDialog())
                            {
                                dlg.Title = "Save Presentation";
                                dlg.Filter = "PowerPoint Presentation (*.pptx)|*.pptx|WebPoint Project (*.webpoint.json)|*.webpoint.json";
                                dlg.FilterIndex = (preferFmt == "json") ? 2 : 1;
                                dlg.FileName = string.IsNullOrEmpty(suggested) ? "presentation.pptx" : suggested;
                                if (dlg.ShowDialog(this) != DialogResult.OK)
                                {
                                    closeAfterSave = false;
                                    return;
                                }
                                targetPath = dlg.FileName;
                            }
                        }

                        bool writeJson = targetPath.EndsWith(".json", StringComparison.OrdinalIgnoreCase)
                                      || targetPath.EndsWith(".webpoint", StringComparison.OrdinalIgnoreCase);
                        string payloadB64 = writeJson ? b64Json : b64Pptx;
                        if (string.IsNullOrEmpty(payloadB64)) return;

                        File.WriteAllBytes(targetPath, Convert.FromBase64String(payloadB64));
                        currentFilePath = targetPath;
                        isUnsaved = false;
                        currentDeckTitle = Path.GetFileNameWithoutExtension(targetPath);
                        this.Text = currentDeckTitle + " — WebPoint";
                        string jsEscPath = targetPath.Replace("\\", "\\\\").Replace("'", "\\'");
                        core.ExecuteScriptAsync("if(window.WP && WP.onNativeSaved){ WP.onNativeSaved('" + jsEscPath + "'); }");
                        if (closeAfterSave)
                        {
                            closeAfterSave = false;
                            forceClose = true;
                            this.BeginInvoke(new Action(() => this.Close()));
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Save failed: " + ex.Message, "WebPoint", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };

            core.ContainsFullScreenElementChanged += (s, ev) =>
            {
                if (core.ContainsFullScreenElement)
                {
                    prevWindowState = this.WindowState;
                    prevBorderStyle = this.FormBorderStyle;
                    this.FormBorderStyle = FormBorderStyle.None;
                    this.WindowState = FormWindowState.Maximized;
                }
                else
                {
                    this.FormBorderStyle = prevBorderStyle;
                    this.WindowState = prevWindowState;
                }
            };

            core.NavigationCompleted += async (s, ev) =>
            {
                if (ev.IsSuccess && !openedOnce && !string.IsNullOrEmpty(openFileArg) && File.Exists(openFileArg))
                {
                    openedOnce = true;
                    string file = openFileArg;
                    currentFilePath = file;
                    byte[] bytes = File.ReadAllBytes(file);
                    string b64 = Convert.ToBase64String(bytes);
                    string name = Path.GetFileName(file).Replace("\\", "\\\\").Replace("'", "\\'");
                    string fullEsc = file.Replace("\\", "\\\\").Replace("'", "\\'");
                    string js = "if(window.WP && WP.openFileFromBase64){ WP.openFileFromBase64('" + name + "', '" + b64 + "', '" + fullEsc + "'); }";
                    await core.ExecuteScriptAsync(js);
                }
            };

            core.Navigate(new Uri(htmlPath).AbsoluteUri);
        }

        private static string ExtractJsonField(string json, string key)
        {
            string marker = "\"" + key + "\":\"";
            int idx = json.IndexOf(marker, StringComparison.Ordinal);
            if (idx < 0) return "";
            int start = idx + marker.Length;
            var sb = new StringBuilder();
            for (int i = start; i < json.Length; i++)
            {
                char c = json[i];
                if (c == '\\' && i + 1 < json.Length)
                {
                    char nxt = json[++i];
                    if (nxt == '\\' || nxt == '"' || nxt == '/') sb.Append(nxt);
                    else if (nxt == 'n') sb.Append('\n');
                    else if (nxt == 'r') sb.Append('\r');
                    else if (nxt == 't') sb.Append('\t');
                    else sb.Append(nxt);
                }
                else if (c == '"')
                {
                    break;
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        private bool openedOnce = false;
        private void openFileArgHandled()
        {
            if (openedOnce) return;
            openedOnce = true;
        }
    }
}
