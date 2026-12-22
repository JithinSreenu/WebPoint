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
[assembly: AssemblyVersion("1.1.2.0")]
[assembly: AssemblyFileVersion("1.1.2.0")]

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
        private string currentDeckTitle = "Presentation1";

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
                try
                {
                    if (webView != null && webView.CoreWebView2 != null)
                    {
                        await webView.CoreWebView2.ExecuteScriptAsync("if(window.WP){ WP.exportPPTX(WP.state.deck); }");
                    }
                }
                catch { }
                var t = new System.Windows.Forms.Timer { Interval = 900 };
                t.Tick += (ts, te) => { t.Stop(); t.Dispose(); forceClose = true; this.Close(); };
                t.Start();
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
                        var m = System.Text.RegularExpressions.Regex.Match(json, "\"title\":\"([^\"]*)\"");
                        if (m.Success) currentDeckTitle = m.Groups[1].Value;
                        this.Text = currentDeckTitle + (isUnsaved ? " *" : "") + " — WebPoint";
                    }
                }
                catch { }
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
                    byte[] bytes = File.ReadAllBytes(file);
                    string b64 = Convert.ToBase64String(bytes);
                    string name = Path.GetFileName(file).Replace("\\", "\\\\").Replace("'", "\\'");
                    string js = "if(window.WP && WP.openFileFromBase64){ WP.openFileFromBase64('" + name + "', '" + b64 + "'); }";
                    await core.ExecuteScriptAsync(js);
                }
            };

            core.Navigate(new Uri(htmlPath).AbsoluteUri);
        }

        private bool openedOnce = false;
        private void openFileArgHandled()
        {
            if (openedOnce) return;
            openedOnce = true;
        }
    }
}
