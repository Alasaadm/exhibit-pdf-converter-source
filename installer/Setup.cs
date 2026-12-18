using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Setup
{
    private const string Name = "Exhibit PDF Converter";
    private const string Version = "2.1";
    private const string RegistryPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ExhibitPDFConverter";
    private static readonly string InstallPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", Name);
    private static string InstalledApp { get { return Path.Combine(InstallPath, "App", "ExhibitPDFConverter.exe"); } }
    private static string Maintenance { get { return Path.Combine(InstallPath, "Maintenance.exe"); } }

    [STAThread]
    private static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        try
        {
            if (args.Length == 2 && args[0] == "--test-extract")
            {
                Directory.CreateDirectory(args[1]);
                Extract(args[1], delegate { });
                return 0;
            }
            if (args.Length == 1 && args[0] == "--uninstall")
            {
                StartUninstall();
                return 0;
            }
            if (args.Length == 2 && args[0] == "--remove")
            {
                try
                {
                    using (var original = Process.GetProcessById(int.Parse(args[1])))
                    {
                        if (!original.WaitForExit(10000))
                            throw new IOException("Close the maintenance window before removing the converter.");
                    }
                }
                catch (ArgumentException)
                {
                    // The maintenance program can exit before this helper starts.
                }
                Remove();
                return 0;
            }
            if (File.Exists(Maintenance) && File.Exists(InstalledApp))
            {
                using (var entry = Registry.CurrentUser.OpenSubKey(RegistryPath))
                {
                    if (entry == null || (string)entry.GetValue("DisplayVersion") != Version)
                    {
                        MessageBox.Show("Another version is installed. Close the converter and remove it from Installed apps in Windows Settings. Then run this setup again.",
                                        Name, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return 1;
                    }
                }
                Process.Start(InstalledApp);
                return 0;
            }
            using (var window = new SetupWindow())
            {
                Application.Run(window);
                return window.Failed ? 1 : 0;
            }
        }
        catch (Exception error)
        {
            if (args.Length == 2 && args[0] == "--test-extract")
            {
                File.WriteAllText(Path.Combine(args[1], "setup-error.txt"), error.ToString());
            }
            else
            {
                MessageBox.Show(error.Message, Name, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            return 1;
        }
    }

    private static void Extract(string location, Action<int> report)
    {
        var root = Path.GetFullPath(location).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        using (var executable = File.OpenRead(Application.ExecutablePath))
        using (var archive = new ZipArchive(executable, ZipArchiveMode.Read))
        {
            long size = archive.Entries.Sum(entry => entry.Length);
            long copied = 0;
            int previous = -1;
            var buffer = new byte[256 * 1024];
            foreach (var entry in archive.Entries)
            {
                string file = Path.GetFullPath(Path.Combine(root, entry.FullName));
                if (!file.StartsWith(root, StringComparison.OrdinalIgnoreCase) || entry.Name.Length == 0)
                    throw new IOException("The setup archive contains an invalid file path.");
                Directory.CreateDirectory(Path.GetDirectoryName(file));
                using (var input = entry.Open())
                using (var output = new FileStream(file, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    int count;
                    while ((count = input.Read(buffer, 0, buffer.Length)) != 0)
                    {
                        output.Write(buffer, 0, count);
                        copied += count;
                        int percent = Math.Min(99, (int)(copied * 100 / size));
                        if (percent != previous) { report(percent); previous = percent; }
                    }
                }
            }
        }
        report(100);
    }

    private static bool IsLite()
    {
        using (var executable = File.OpenRead(Application.ExecutablePath))
        using (var archive = new ZipArchive(executable, ZipArchiveMode.Read))
        {
            var entry = archive.GetEntry("Edition.txt");
            if (entry == null) return false;
            using (var reader = new StreamReader(entry.Open()))
                return reader.ReadToEnd().Trim().Equals("Lite", StringComparison.OrdinalIgnoreCase);
        }
    }

    private static bool Exists(string variable, string relative)
    {
        string root = Environment.GetEnvironmentVariable(variable);
        return !String.IsNullOrEmpty(root) && File.Exists(Path.Combine(root, relative));
    }

    private static bool LibreOfficeFound()
    {
        const string office = @"LibreOffice\program\soffice.exe";
        return Exists("ProgramW6432", office) || Exists("ProgramFiles", office)
            || Exists("ProgramFiles(x86)", office) || Exists("LocalAppData", @"Programs\" + office);
    }

    private static bool EdgeFound()
    {
        const string edge = @"Microsoft\Edge\Application\msedge.exe";
        return Exists("ProgramFiles(x86)", edge) || Exists("ProgramW6432", edge)
            || Exists("ProgramFiles", edge) || Exists("LocalAppData", edge);
    }

    private static void Install(Action<int> report)
    {
        if (Directory.Exists(InstallPath))
            throw new IOException("The installation folder already exists. Ask your administrator to check it.");
        Directory.CreateDirectory(Path.GetDirectoryName(InstallPath));
        string staging = InstallPath + ".install-" + Guid.NewGuid().ToString("N");
        Directory.CreateDirectory(staging);
        try
        {
            Extract(staging, report);
            Directory.Move(staging, InstallPath);
        }
        finally
        {
            if (Directory.Exists(staging)) Directory.Delete(staging, true);
        }

        using (var entry = Registry.CurrentUser.CreateSubKey(RegistryPath))
        {
            entry.SetValue("DisplayName", Name);
            entry.SetValue("DisplayVersion", Version);
            entry.SetValue("InstallLocation", InstallPath);
            entry.SetValue("DisplayIcon", InstalledApp);
            entry.SetValue("UninstallString", "\"" + Maintenance + "\" --uninstall");
        }
    }

    private static void CreateShortcuts()
    {
        Type shellType = Type.GetTypeFromProgID("WScript.Shell");
        if (shellType == null) throw new InvalidOperationException("Windows shortcuts are unavailable.");
        dynamic shell = Activator.CreateInstance(shellType);
        foreach (var folder in new[] { Environment.SpecialFolder.DesktopDirectory, Environment.SpecialFolder.Programs })
        {
            string path = Path.Combine(Environment.GetFolderPath(folder), Name + ".lnk");
            dynamic shortcut = shell.CreateShortcut(path);
            shortcut.TargetPath = InstalledApp;
            shortcut.WorkingDirectory = Path.GetDirectoryName(InstalledApp);
            shortcut.Save();
        }
    }

    private static void StartUninstall()
    {
        if (!String.Equals(Application.ExecutablePath, Maintenance, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Open Installed apps in Windows Settings to uninstall.");
        if (Process.GetProcessesByName("ExhibitPDFConverter").Length > 0)
            throw new InvalidOperationException("Close Exhibit PDF Converter before uninstalling.");
        if (MessageBox.Show("Remove the converter? Your saved exhibits will stay in their folders.",
                            Name, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        string helper = Path.Combine(Path.GetTempPath(), "ExhibitConverter-remove-" + Guid.NewGuid().ToString("N") + ".exe");
        File.Copy(Maintenance, helper);
        Process.Start(helper, "--remove " + Process.GetCurrentProcess().Id);
    }

    private static void Remove()
    {
        if (!File.Exists(Maintenance) || !File.Exists(InstalledApp))
            throw new InvalidOperationException("The converter installation could not be found.");
        foreach (string folder in new[] { "App", "Source and licenses" })
            Directory.Delete(Path.Combine(InstallPath, folder), true);
        File.Delete(Path.Combine(InstallPath, "Read me first.txt"));
        File.Delete(Path.Combine(InstallPath, "Edition.txt"));
        File.Delete(Maintenance);
        foreach (var folder in new[] { Environment.SpecialFolder.DesktopDirectory, Environment.SpecialFolder.Programs })
            File.Delete(Path.Combine(Environment.GetFolderPath(folder), Name + ".lnk"));
        Registry.CurrentUser.DeleteSubKeyTree(RegistryPath, false);
        if (!Directory.EnumerateFileSystemEntries(InstallPath).Any())
            Directory.Delete(InstallPath, false);
    }

    private sealed class SetupWindow : Form
    {
        private readonly Label status = new Label();
        private readonly ProgressBar progress = new ProgressBar();
        private readonly Button finish = new Button();
        private bool busy = true;
        public bool Failed { get; private set; }

        public SetupWindow()
        {
            Text = Name + " Setup";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(460, 200);
            Font = SystemFonts.MessageBoxFont;
            status.Bounds = new Rectangle(24, 22, 412, 84);
            status.Text = "Installing Exhibit PDF Converter and its offline conversion tools…";
            progress.Bounds = new Rectangle(24, 112, 412, 18);
            finish.Bounds = new Rectangle(306, 154, 130, 28);
            finish.Text = "Open converter";
            finish.Enabled = false;
            finish.Click += delegate
            {
                if (!Failed) Process.Start(InstalledApp);
                Close();
            };
            Controls.AddRange(new Control[] { status, progress, finish });
            AcceptButton = finish;
            FormClosing += delegate(object sender, FormClosingEventArgs args) { args.Cancel = busy; };
            Shown += RunSetup;
        }

        private async void RunSetup(object sender, EventArgs args)
        {
            var reporter = new Progress<int>(percent => progress.Value = percent);
            try
            {
                bool lite = await Task.Run(() => IsLite());
                if (lite) status.Text = "Installing Exhibit PDF Converter (Lite)…";
                await Task.Run(() => Install(value => ((IProgress<int>)reporter).Report(value)));
                string message;
                try
                {
                    CreateShortcuts();
                    message = "Setup is complete. You can also open the converter from the desktop.";
                }
                catch (Exception)
                {
                    message = "Setup is complete. Windows did not allow shortcuts on this account.";
                }
                if (lite)
                {
                    if (!LibreOfficeFound())
                        message += " Word, Excel and PowerPoint files need LibreOffice, which Lite does not include. Install it from libreoffice.org, then reopen the converter.";
                    if (!EdgeFound())
                        message += " Email files need Microsoft Edge.";
                }
                status.Text = message;
                progress.Value = 100;
            }
            catch (Exception error)
            {
                Failed = true;
                status.Text = error.Message;
                finish.Text = "Close";
                MessageBox.Show(error.Message, Name, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                busy = false;
                finish.Enabled = true;
                finish.Focus();
            }
        }
    }
}
