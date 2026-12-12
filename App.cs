// Office 2024 Deployment - C# port of gui.ps1
// Written in C# 5 so it builds with the csc.exe that ships with Windows (.NET Framework 4.x).

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Office 2024 Deployment")]
[assembly: AssemblyProduct("Office 2024 Deployment")]
[assembly: AssemblyDescription("Download and install Office 2024 (LTSC) with the Office Deployment Tool")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace Office2024
{
    // ------------------------------------------------------------
    // Settings, paths, XML generation, setup.exe launcher
    // ------------------------------------------------------------
    static class Cfg
    {
        public const string Title   = "Office 2024 Deployment";
        public const string Channel = "PerpetualVL2024";
        public const string MainId  = "ProPlus2024Volume";
        public const string MainKey = "XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB";

        // Folder that contains the exe (setup.exe, the Office folder and configs live here)
        public static readonly string Root = AppDomain.CurrentDomain.BaseDirectory;
        public static readonly string SetupExe = Path.Combine(Root, "setup.exe");
        public static readonly string ConfigsDir = Path.Combine(Root, "configs");

        // Apps that can be removed from ProPlus with <ExcludeApp>
        public static readonly string[] Excludable =
        {
            "Word", "Excel", "PowerPoint", "Outlook", "Access",
            "Publisher", "OneNote", "Lync", "OneDrive", "Teams"
        };

        // Visio / Project are separate products, not apps of ProPlus
        public static readonly Dictionary<string, string> Extra = new Dictionary<string, string>
        {
            { "Visio",   "VisioPro2024Volume" },
            { "Project", "ProjectPro2024Volume" }
        };

        public static string BuildXml(string language, IEnumerable<string> excludeApps, IEnumerable<string> addProducts)
        {
            var sb = new StringBuilder();
            sb.AppendLine("<Configuration>");
            sb.AppendLine("  <Add OfficeClientEdition=\"64\" Channel=\"" + Channel + "\">");
            sb.AppendLine("    <Product ID=\"" + MainId + "\" PIDKEY=\"" + MainKey + "\">");
            sb.AppendLine("      <Language ID=\"" + language + "\" />");
            if (excludeApps != null)
            {
                foreach (string app in excludeApps)
                    sb.AppendLine("      <ExcludeApp ID=\"" + app + "\" />");
            }
            sb.AppendLine("    </Product>");
            if (addProducts != null)
            {
                foreach (string name in addProducts)
                {
                    sb.AppendLine("    <Product ID=\"" + Extra[name] + "\">");
                    sb.AppendLine("      <Language ID=\"" + language + "\" />");
                    sb.AppendLine("    </Product>");
                }
            }
            sb.AppendLine("  </Add>");
            sb.AppendLine("</Configuration>");
            return sb.ToString();
        }

        // UTF-8 without BOM, creates the folder if needed
        public static void SaveText(string path, string text)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, text, new UTF8Encoding(false));
        }

        // mode = "download" or "configure". Returns the exit code of setup.exe.
        public static int RunSetup(string mode, string xmlPath)
        {
            var psi = new ProcessStartInfo();
            psi.FileName = SetupExe;
            psi.Arguments = "/" + mode + " \"" + xmlPath + "\"";
            psi.WorkingDirectory = Root;
            psi.UseShellExecute = true;
            psi.Verb = "runas";
            using (Process p = Process.Start(psi))
            {
                p.WaitForExit();
                return p.ExitCode;
            }
        }

        // ---------- Installed Office (Click-to-Run) ----------
        const string C2RKey = @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration";

        static RegistryKey OpenC2R()
        {
            using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            {
                return hklm.OpenSubKey(C2RKey);
            }
        }

        public static bool OfficeInstalled()
        {
            using (RegistryKey k = OpenC2R()) { return k != null; }
        }

        static string RegString(string name)
        {
            using (RegistryKey k = OpenC2R())
            {
                if (k == null) return null;
                object v = k.GetValue(name);
                return v == null ? null : v.ToString();
            }
        }

        public static List<string> ExcludedApps()
        {
            string raw = RegString("ExcludedApps");
            var list = new List<string>();
            if (string.IsNullOrEmpty(raw)) return list;
            foreach (string part in raw.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string s = part.Trim().ToLowerInvariant();
                if (s.Length > 0) list.Add(s);
            }
            return list;
        }

        // Removes apps by re-running setup.exe /configure with them added to <ExcludeApp>,
        // keeping every app that is already excluded.
        public static int UninstallComponents(IEnumerable<string> apps)
        {
            if (!OfficeInstalled()) throw new InvalidOperationException("No Click-to-Run Office installation found.");
            if (!File.Exists(SetupExe)) throw new FileNotFoundException("setup.exe not found: " + SetupExe);

            string productId = null;
            string ids = RegString("ProductReleaseIds");
            if (ids != null)
                productId = ids.Split(',').Select(s => s.Trim()).FirstOrDefault(s => s.Contains("2024"));
            if (string.IsNullOrEmpty(productId)) productId = MainId;

            string language = RegString("ClientCulture");
            if (string.IsNullOrEmpty(language)) language = "en-us";

            string edition = string.Equals(RegString("Platform"), "x86", StringComparison.OrdinalIgnoreCase) ? "32" : "64";

            var exclude = ExcludedApps()
                .Concat(apps.Select(a => a.ToLowerInvariant()))
                .Distinct()
                .OrderBy(a => a, StringComparer.Ordinal)
                .ToList();

            var sb = new StringBuilder();
            sb.AppendLine("<Configuration>");
            sb.AppendLine("  <Add OfficeClientEdition=\"" + edition + "\" Channel=\"" + Channel + "\">");
            sb.AppendLine("    <Product ID=\"" + productId + "\">");
            sb.AppendLine("      <Language ID=\"" + language + "\" />");
            foreach (string app in exclude)
                sb.AppendLine("      <ExcludeApp ID=\"" + app + "\" />");
            sb.AppendLine("    </Product>");
            sb.AppendLine("  </Add>");
            sb.AppendLine("  <Display Level=\"Full\" AcceptEULA=\"TRUE\" />");
            sb.AppendLine("</Configuration>");

            string xmlPath = Path.Combine(ConfigsDir, "uninstall.xml");
            SaveText(xmlPath, sb.ToString());
            return RunSetup("configure", xmlPath);
        }

        public static void Msg(IWin32Window owner, string text, MessageBoxIcon icon)
        {
            MessageBox.Show(owner, text, Title, MessageBoxButtons.OK, icon);
        }
    }

    // ------------------------------------------------------------
    // Uninstall dialog
    // ------------------------------------------------------------
    class UninstallDialog : Form
    {
        readonly Dictionary<string, CheckBox> boxes = new Dictionary<string, CheckBox>();

        public UninstallDialog(List<string> installed)
        {
            Text = "Uninstall Office components";
            ClientSize = new Size(300, 400);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;

            var lbl = new Label();
            lbl.Text = "Tick the components to REMOVE:";
            lbl.Location = new Point(20, 15);
            lbl.Size = new Size(260, 20);
            Controls.Add(lbl);

            int y = 45;
            foreach (string app in installed)
            {
                var cb = new CheckBox();
                cb.Text = app == "Lync" ? "Lync (Skype for Business)" : app;
                cb.Location = new Point(25, y);
                cb.Size = new Size(240, 25);
                Controls.Add(cb);
                boxes[app] = cb;
                y += 28;
            }

            var ok = new Button();
            ok.Text = "Uninstall";
            ok.Size = new Size(120, 35);
            ok.Location = new Point(20, 340);
            ok.Click += OnUninstall;
            Controls.Add(ok);

            var cancel = new Button();
            cancel.Text = "Cancel";
            cancel.Size = new Size(120, 35);
            cancel.Location = new Point(160, 340);
            cancel.Click += (s, e) => Close();
            Controls.Add(cancel);

            CancelButton = cancel;
        }

        async void OnUninstall(object sender, EventArgs e)
        {
            List<string> selected = boxes.Where(kv => kv.Value.Checked).Select(kv => kv.Key).ToList();
            if (selected.Count == 0) return;

            DialogResult answer = MessageBox.Show(this,
                "Remove: " + string.Join(", ", selected.ToArray()) + "?\nClose all Office apps first.",
                "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (answer != DialogResult.Yes) return;

            try
            {
                Enabled = false;
                UseWaitCursor = true;
                int code = await Task.Run(() => Cfg.UninstallComponents(selected));
                Enabled = true;
                UseWaitCursor = false;
                Cfg.Msg(this, "Done (exit code " + code + ").", MessageBoxIcon.Information);
                Close();
            }
            catch (Exception ex)
            {
                Enabled = true;
                UseWaitCursor = false;
                Cfg.Msg(this, "Error: " + ex.Message, MessageBoxIcon.Error);
            }
        }
    }

    // ------------------------------------------------------------
    // Main window
    // ------------------------------------------------------------
    class MainForm : Form
    {
        static readonly string[] AppNames =
        {
            "Word", "Excel", "PowerPoint", "Outlook", "Access", "Publisher",
            "OneNote", "Lync", "OneDrive", "Teams", "Visio", "Project"
        };
        static readonly string[] DefaultOn = { "Word", "Excel", "PowerPoint", "Outlook" };

        readonly ComboBox lang = new ComboBox();
        readonly Dictionary<string, CheckBox> checks = new Dictionary<string, CheckBox>();

        public MainForm()
        {
            Text = "Office 2024 Installer";
            ClientSize = new Size(404, 660);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;

            var langLabel = new Label();
            langLabel.Text = "Choose Language:";
            langLabel.Location = new Point(20, 20);
            langLabel.Size = new Size(200, 20);
            Controls.Add(langLabel);

            lang.Location = new Point(20, 45);
            lang.Size = new Size(200, 25);
            lang.DropDownStyle = ComboBoxStyle.DropDownList;
            lang.Items.Add("fr-fr");
            lang.Items.Add("en-us");
            lang.SelectedIndex = 0;
            Controls.Add(lang);

            var panel = new Panel();
            panel.Location = new Point(20, 90);
            panel.Size = new Size(360, 380);
            panel.AutoScroll = true;
            Controls.Add(panel);

            int y = 10;
            foreach (string app in AppNames)
            {
                var cb = new CheckBox();
                cb.Text = app;
                cb.Checked = DefaultOn.Contains(app);
                cb.Location = new Point(10, y);
                cb.Size = new Size(200, 25);
                panel.Controls.Add(cb);
                checks[app] = cb;
                y += 30;
            }

            AddButton("Download", 20, 500, 150, OnDownload);
            AddButton("Install", 200, 500, 150, OnInstall);
            AddButton("Generate XML Only", 20, 550, 330, OnGenerate);
            AddButton("Cancel", 20, 600, 150, (s, e) => Close());
            AddButton("Uninstall Components", 200, 600, 150, OnUninstallDialog);
        }

        void AddButton(string text, int x, int y, int width, EventHandler handler)
        {
            var b = new Button();
            b.Text = text;
            b.Location = new Point(x, y);
            b.Size = new Size(width, 40);
            b.Click += handler;
            Controls.Add(b);
        }

        string Lang() { return (string)lang.SelectedItem; }

        // Unticked apps of ProPlus -> <ExcludeApp>
        List<string> SelectedExcludes()
        {
            return AppNames.Where(a => !Cfg.Extra.ContainsKey(a) && !checks[a].Checked).ToList();
        }

        // Ticked Visio / Project -> extra <Product>
        List<string> SelectedExtras()
        {
            return AppNames.Where(a => Cfg.Extra.ContainsKey(a) && checks[a].Checked).ToList();
        }

        bool CheckSetup()
        {
            if (File.Exists(Cfg.SetupExe)) return true;
            Cfg.Msg(this, "setup.exe was not found next to this program:\n" + Cfg.SetupExe, MessageBoxIcon.Error);
            return false;
        }

        void SetBusy(bool busy)
        {
            Enabled = !busy;
            UseWaitCursor = busy;
        }

        async void OnDownload(object sender, EventArgs e)
        {
            if (!CheckSetup()) return;
            try
            {
                SetBusy(true);
                // Download everything for the language (no ExcludeApp) so any later selection works
                string xml = Cfg.BuildXml(Lang(), null, SelectedExtras());
                string path = Path.Combine(Cfg.ConfigsDir, "download.xml");
                Cfg.SaveText(path, xml);
                int code = await Task.Run(() => Cfg.RunSetup("download", path));
                SetBusy(false);
                Cfg.Msg(this, "Download finished (exit code " + code + ").", MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                SetBusy(false);
                Cfg.Msg(this, "Error: " + ex.Message, MessageBoxIcon.Error);
            }
        }

        async void OnInstall(object sender, EventArgs e)
        {
            if (!CheckSetup()) return;
            try
            {
                SetBusy(true);
                string xml = Cfg.BuildXml(Lang(), SelectedExcludes(), SelectedExtras());
                string path = Path.Combine(Cfg.ConfigsDir, "generated.xml");
                Cfg.SaveText(path, xml);
                int code = await Task.Run(() => Cfg.RunSetup("configure", path));
                SetBusy(false);
                Cfg.Msg(this, "Installation finished (exit code " + code + ").", MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                SetBusy(false);
                Cfg.Msg(this, "Error: " + ex.Message, MessageBoxIcon.Error);
            }
        }

        void OnGenerate(object sender, EventArgs e)
        {
            try
            {
                string xml = Cfg.BuildXml(Lang(), SelectedExcludes(), SelectedExtras());
                string path = Path.Combine(Cfg.ConfigsDir, "generated.xml");
                Cfg.SaveText(path, xml);
                Cfg.Msg(this, "XML generated:\n" + path, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Cfg.Msg(this, "Error: " + ex.Message, MessageBoxIcon.Error);
            }
        }

        void OnUninstallDialog(object sender, EventArgs e)
        {
            if (!Cfg.OfficeInstalled())
            {
                Cfg.Msg(this, "No Office Click-to-Run installation detected.", MessageBoxIcon.Information);
                return;
            }

            List<string> excluded = Cfg.ExcludedApps();
            List<string> installed = Cfg.Excludable
                .Where(a => !excluded.Contains(a.ToLowerInvariant()))
                .ToList();

            if (installed.Count == 0)
            {
                Cfg.Msg(this, "Nothing left to remove.", MessageBoxIcon.Information);
                return;
            }

            using (var dlg = new UninstallDialog(installed))
            {
                dlg.ShowDialog(this);
            }
        }
    }

    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }
    }
}
