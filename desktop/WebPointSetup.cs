using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("WebPoint Setup")]
[assembly: AssemblyProduct("WebPoint Installer")]
[assembly: AssemblyVersion("1.1.1.0")]
[assembly: AssemblyFileVersion("1.1.1.0")]

namespace WebPointSetup
{
    static class Program
    {
        [DllImport("shell32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        static extern void SHChangeNotify(uint wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);

        [DllImport("user32.dll")]
        static extern bool SetProcessDpiAwarenessContext(IntPtr dpiFlag);

        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();

        static void EnablePerMonitorDpi()
        {
            try { if (SetProcessDpiAwarenessContext(new IntPtr(-4))) return; } catch { }
            try { SetProcessDPIAware(); } catch { }
        }
        static string InstallDir
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "Programs", "WebPoint");
            }
        }

        [STAThread]
        static void Main(string[] args)
        {
            EnablePerMonitorDpi();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            bool silent = false;
            bool uninstall = false;
            foreach (string a in args)
            {
                if (a.Equals("/S", StringComparison.OrdinalIgnoreCase) || a.Equals("--silent", StringComparison.OrdinalIgnoreCase)) silent = true;
                if (a.Equals("/U", StringComparison.OrdinalIgnoreCase) || a.Equals("--uninstall", StringComparison.OrdinalIgnoreCase)) uninstall = true;
            }

            if (uninstall)
            {
                DoUninstall(silent);
                return;
            }
            if (silent)
            {
                DoInstall(true, true, true, false);
                return;
            }

            Application.Run(new SetupForm());
        }

        public static void DoInstall(bool desktopShortcut, bool startMenuShortcut, bool fileAssoc, bool defaultForPptx)
        {
            Directory.CreateDirectory(InstallDir);
            string exePath = Path.Combine(InstallDir, "WebPoint.exe");
            string icoPath = Path.Combine(InstallDir, "WebPoint.ico");
            string uninstPath = Path.Combine(InstallDir, "WebPoint-Setup.exe");

            ExtractResource("WebPoint.exe", exePath);
            ExtractResource("WebPoint.ico", icoPath);
            try { File.Copy(Application.ExecutablePath, uninstPath, true); } catch { }

            if (desktopShortcut)
            {
                string lnk = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "WebPoint.lnk");
                CreateShortcut(lnk, exePath, icoPath, "WebPoint — Offline Presentation Studio");
            }
            if (startMenuShortcut)
            {
                string smDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "WebPoint");
                Directory.CreateDirectory(smDir);
                CreateShortcut(Path.Combine(smDir, "WebPoint.lnk"), exePath, icoPath, "WebPoint — Offline Presentation Studio");
                CreateShortcut(Path.Combine(smDir, "Uninstall WebPoint.lnk"), uninstPath, icoPath, "Uninstall WebPoint", "/U");
            }

            // Register Windows Installed Apps (Uninstall)
            using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\WebPoint"))
            {
                key.SetValue("DisplayName", "WebPoint (Offline Presentation Studio)");
                key.SetValue("DisplayVersion", "1.1.1");
                key.SetValue("Publisher", "WebPoint");
                key.SetValue("DisplayIcon", icoPath);
                key.SetValue("InstallLocation", InstallDir);
                key.SetValue("UninstallString", "\"" + uninstPath + "\" /U");
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            }

            if (fileAssoc)
            {
                // 1. Default file association for .webpoint
                using (var ext = Registry.CurrentUser.CreateSubKey(@"Software\Classes\.webpoint"))
                    ext.SetValue("", "WebPoint.Deck");
                using (var cls = Registry.CurrentUser.CreateSubKey(@"Software\Classes\WebPoint.Deck"))
                {
                    cls.SetValue("", "WebPoint Presentation");
                    using (var di = cls.CreateSubKey("DefaultIcon")) di.SetValue("", icoPath);
                    using (var cmd = cls.CreateSubKey(@"shell\open\command")) cmd.SetValue("", "\"" + exePath + "\" \"%1\"");
                }

                // 2. Register ProgID for PPTX
                using (var pCls = Registry.CurrentUser.CreateSubKey(@"Software\Classes\WebPoint.PPTX"))
                {
                    pCls.SetValue("", "PowerPoint Presentation (WebPoint)");
                    using (var di = pCls.CreateSubKey("DefaultIcon")) di.SetValue("", icoPath);
                    using (var cmd = pCls.CreateSubKey(@"shell\open\command")) cmd.SetValue("", "\"" + exePath + "\" \"%1\"");
                }

                // 3. Register under Windows "Open with" menu (Applications\WebPoint.exe + OpenWithProgids)
                using (var appKey = Registry.CurrentUser.CreateSubKey(@"Software\Classes\Applications\WebPoint.exe"))
                {
                    appKey.SetValue("FriendlyAppName", "WebPoint — Offline Presentation Studio");
                    using (var di = appKey.CreateSubKey("DefaultIcon")) di.SetValue("", icoPath);
                    using (var cmd = appKey.CreateSubKey(@"shell\open\command")) cmd.SetValue("", "\"" + exePath + "\" \"%1\"");
                    using (var st = appKey.CreateSubKey("SupportedTypes"))
                    {
                        st.SetValue(".pptx", "");
                        st.SetValue(".ppt", "");
                        st.SetValue(".webpoint", "");
                        st.SetValue(".json", "");
                    }
                }
                foreach (string extName in new[] { ".pptx", ".ppt", ".webpoint" })
                {
                    using (var owp = Registry.CurrentUser.CreateSubKey(@"Software\Classes\" + extName + @"\OpenWithProgids"))
                        owp.SetValue(extName == ".webpoint" ? "WebPoint.Deck" : "WebPoint.PPTX", "");
                    using (var owl = Registry.CurrentUser.CreateSubKey(@"Software\Classes\" + extName + @"\OpenWithList\WebPoint.exe"))
                        owl.SetValue("", "");
                }

                // 4. Register Capabilities for Windows Default Apps Settings
                using (var cap = Registry.CurrentUser.CreateSubKey(@"Software\WebPoint\Capabilities"))
                {
                    cap.SetValue("ApplicationName", "WebPoint");
                    cap.SetValue("ApplicationDescription", "Standalone offline PowerPoint-class presentation studio");
                    using (var fa = cap.CreateSubKey("FileAssociations"))
                    {
                        fa.SetValue(".webpoint", "WebPoint.Deck");
                        fa.SetValue(".pptx", "WebPoint.PPTX");
                        fa.SetValue(".ppt", "WebPoint.PPTX");
                    }
                }
                using (var regApps = Registry.CurrentUser.CreateSubKey(@"Software\RegisteredApplications"))
                    regApps.SetValue("WebPoint", @"Software\WebPoint\Capabilities");

                // 5. Optional: Make WebPoint default for .pptx
                if (defaultForPptx)
                {
                    using (var extPptx = Registry.CurrentUser.CreateSubKey(@"Software\Classes\.pptx"))
                        extPptx.SetValue("", "WebPoint.PPTX");
                }

                SHChangeNotify(0x08000000, 0x0000, IntPtr.Zero, IntPtr.Zero);
            }
        }

        public static void DoUninstall(bool silent)
        {
            if (!silent)
            {
                var res = MessageBox.Show("Uninstall WebPoint from this PC?", "WebPoint Setup", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (res != DialogResult.Yes) return;
            }
            try { File.Delete(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "WebPoint.lnk")); } catch { }
            try
            {
                string smDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "WebPoint");
                if (Directory.Exists(smDir)) Directory.Delete(smDir, true);
            }
            catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\WebPoint", false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\.webpoint", false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\WebPoint.Deck", false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\WebPoint.PPTX", false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\Applications\WebPoint.exe", false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\WebPoint", false); } catch { }
            try { using (var ra = Registry.CurrentUser.OpenSubKey(@"Software\RegisteredApplications", true)) if (ra != null) ra.DeleteValue("WebPoint", false); } catch { }
            try { using (var ep = Registry.CurrentUser.OpenSubKey(@"Software\Classes\.pptx", true)) if (ep != null && "WebPoint.PPTX".Equals(ep.GetValue(""))) ep.SetValue("", ""); } catch { }
            SHChangeNotify(0x08000000, 0x0000, IntPtr.Zero, IntPtr.Zero);

            try
            {
                string exePath = Path.Combine(InstallDir, "WebPoint.exe");
                if (File.Exists(exePath)) File.Delete(exePath);
                string icoPath = Path.Combine(InstallDir, "WebPoint.ico");
                if (File.Exists(icoPath)) File.Delete(icoPath);
            }
            catch { }

            if (!silent) MessageBox.Show("WebPoint has been uninstalled.", "WebPoint Setup", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        static void ExtractResource(string name, string dest)
        {
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            {
                if (s == null) throw new Exception("Missing resource: " + name);
                using (FileStream fs = File.Create(dest)) s.CopyTo(fs);
            }
        }

        static void CreateShortcut(string lnkPath, string target, string icon, string desc, string args = "")
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            dynamic shell = Activator.CreateInstance(shellType);
            dynamic shortcut = shell.CreateShortcut(lnkPath);
            shortcut.TargetPath = target;
            shortcut.WorkingDirectory = Path.GetDirectoryName(target);
            shortcut.IconLocation = icon;
            shortcut.Description = desc;
            if (!string.IsNullOrEmpty(args)) shortcut.Arguments = args;
            shortcut.Save();
        }
    }

    public class SetupForm : Form
    {
        private CheckBox chkDesktop, chkStartMenu, chkAssoc, chkDefaultPptx, chkLaunch;
        private Button btnInstall, btnUninstall, btnClose;

        public SetupForm()
        {
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Text = "WebPoint v1.1.1 Installer (100% Offline)";
            this.Size = new Size(476, 368);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(30, 30, 32);
            this.ForeColor = Color.WhiteSmoke;
            try { this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var title = new Label
            {
                Text = "Install WebPoint v1.1.1",
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                ForeColor = Color.FromArgb(240, 125, 94),
                Location = new Point(24, 18),
                AutoSize = true
            };
            var sub = new Label
            {
                Text = "Standalone offline PowerPoint-class presentation studio\nInstalls to: %LOCALAPPDATA%\\Programs\\WebPoint",
                Font = new Font("Segoe UI", 9.5f),
                ForeColor = Color.Silver,
                Location = new Point(26, 54),
                Size = new Size(400, 38)
            };

            chkDesktop = new CheckBox { Text = "Create Desktop Shortcut", Checked = true, Location = new Point(28, 108), AutoSize = true };
            chkStartMenu = new CheckBox { Text = "Create Start Menu Shortcut", Checked = true, Location = new Point(28, 134), AutoSize = true };
            chkAssoc = new CheckBox { Text = "Register .webpoint default + Windows 'Open with' (.pptx / .ppt)", Checked = true, Location = new Point(28, 160), AutoSize = true };
            chkDefaultPptx = new CheckBox { Text = "Set WebPoint as default app for .pptx files", Checked = false, Location = new Point(28, 186), AutoSize = true };
            chkLaunch = new CheckBox { Text = "Launch WebPoint after installation", Checked = true, Location = new Point(28, 212), AutoSize = true };

            btnInstall = new Button
            {
                Text = "Install Now",
                BackColor = Color.FromArgb(196, 62, 28),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Location = new Point(26, 260),
                Size = new Size(135, 38)
            };
            btnInstall.FlatAppearance.BorderSize = 0;
            btnInstall.Click += (s, e) =>
            {
                btnInstall.Enabled = false;
                try
                {
                    Program.DoInstall(chkDesktop.Checked, chkStartMenu.Checked, chkAssoc.Checked, chkDefaultPptx.Checked);
                    string exe = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "Programs", "WebPoint", "WebPoint.exe");
                    if (chkLaunch.Checked && File.Exists(exe)) Process.Start(exe);
                    else MessageBox.Show("WebPoint installed successfully!", "WebPoint Setup", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.Close();
                }
                catch (Exception ex)
                {
                    btnInstall.Enabled = true;
                    MessageBox.Show("Install failed: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };

            btnUninstall = new Button
            {
                Text = "Uninstall",
                BackColor = Color.FromArgb(55, 55, 60),
                ForeColor = Color.WhiteSmoke,
                FlatStyle = FlatStyle.Flat,
                Location = new Point(172, 260),
                Size = new Size(110, 38)
            };
            btnUninstall.Click += (s, e) => Program.DoUninstall(false);

            btnClose = new Button
            {
                Text = "Cancel",
                BackColor = Color.FromArgb(45, 45, 48),
                ForeColor = Color.Silver,
                FlatStyle = FlatStyle.Flat,
                Location = new Point(320, 260),
                Size = new Size(100, 38)
            };
            btnClose.Click += (s, e) => this.Close();

            this.Controls.AddRange(new Control[] { title, sub, chkDesktop, chkStartMenu, chkAssoc, chkDefaultPptx, chkLaunch, btnInstall, btnUninstall, btnClose });
        }
    }
}
