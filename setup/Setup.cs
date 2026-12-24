using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

namespace Vovremya.Setup
{
    static class Program
    {
        const string ProgId = "TelemostJoin.Connect";
        const string ClassName = "TelemostJoin.Addin.Connect";
        const string Clsid = "{E4A91C27-8B36-4F5D-A1E0-6C9D2B7F4835}";
        const string AssemblyName = "TelemostJoin.Addin, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null";

        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            bool update = Array.Exists(args, a => string.Equals(a, "/update", StringComparison.OrdinalIgnoreCase));
            Application.Run(update ? (Form)new UpdateWaitForm() : new SetupForm());
        }

        static string OwnVersion()
        {
            try
            {
                string v = FileVersionInfo.GetVersionInfo(Application.ExecutablePath).ProductVersion;
                if (!string.IsNullOrEmpty(v)) return v;
            }
            catch { }
            return "";
        }

        static bool OutlookRunning()
        {
            try { return Process.GetProcessesByName("OUTLOOK").Length > 0; }
            catch { return false; }
        }

        /// <summary>
        /// Started by the add-in or the tray with /update. Outlook keeps the add-in DLL locked,
        /// so wait until it exits, then install silently and keep the tray choice.
        /// </summary>
        sealed class UpdateWaitForm : Form
        {
            readonly Timer _poll;
            readonly string _version;
            bool _waited;
            bool _done;

            public UpdateWaitForm()
            {
                _version = OwnVersion();
                Text = "Вовремя — обновление";
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                StartPosition = FormStartPosition.CenterScreen;
                Font = new Font("Segoe UI", 10f);
                ClientSize = new Size(420, 148);
                try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
                catch { }

                var lead = new Label();
                lead.Text = "Обновление «Вовремя» до версии " + _version + " установится, как только вы выйдете из Outlook: Файл → Выход.";
                lead.Location = new Point(16, 16);
                lead.Size = new Size(388, 64);

                var cancel = new Button();
                cancel.Text = "Отменить";
                cancel.Location = new Point(292, 96);
                cancel.Size = new Size(112, 34);
                cancel.Click += delegate { Close(); };
                CancelButton = cancel;

                Controls.Add(lead);
                Controls.Add(cancel);

                _poll = new Timer();
                _poll.Interval = 300;
                _poll.Tick += OnPoll;
                _poll.Start();
            }

            void OnPoll(object sender, EventArgs e)
            {
                if (_done) return;
                if (OutlookRunning())
                {
                    _waited = true;
                    _poll.Interval = 2000;
                    return;
                }
                _done = true;
                _poll.Stop();
                // Outlook may still be releasing the DLL right after its process list entry disappears.
                if (_waited) System.Threading.Thread.Sleep(1500);
                try
                {
                    Install(TrayWasOn(), true);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Не удалось обновить «Вовремя»: " + ex.Message + Environment.NewLine
                        + "Запустите установщик ещё раз вручную.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    Close();
                    return;
                }
                Hide();
                if (_waited)
                {
                    DialogResult open = MessageBox.Show("«Вовремя» обновлена до версии " + _version + ". Открыть Outlook?",
                        Text, MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                    if (open == DialogResult.Yes) StartOutlook();
                }
                else
                {
                    MessageBox.Show("«Вовремя» обновлена до версии " + _version + ".",
                        Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                Close();
            }

            protected override void OnShown(EventArgs e)
            {
                base.OnShown(e);
                if (!OutlookRunning()) Hide();
            }
        }

        static bool TrayWasOn()
        {
            try
            {
                string flag = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "TelemostJoin", "tray.on");
                return File.Exists(flag) && File.ReadAllText(flag).Trim() == "1";
            }
            catch
            {
                return false;
            }
        }

        static void StartOutlook()
        {
            try
            {
                string path = FindOutlook();
                var start = new ProcessStartInfo();
                start.FileName = string.IsNullOrEmpty(path) ? "outlook.exe" : path;
                start.UseShellExecute = true;
                Process.Start(start);
            }
            catch { }
        }

        sealed class SetupForm : Form
        {
            public SetupForm()
            {
                Text = "Вовремя — установка";
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                MinimizeBox = false;
                StartPosition = FormStartPosition.CenterScreen;
                Font = new Font("Segoe UI", 10f);
                ClientSize = new Size(460, 228);

                var lead = new Label();
                lead.Text = "Надстройка для классического Outlook, 32- и 64-битного. Ставится только в ваш профиль Windows, права администратора не нужны. Перед установкой полностью выйдите из Outlook.";
                lead.Location = new Point(16, 16);
                lead.Size = new Size(428, 72);

                var tray = new CheckBox();
                tray.Text = "Показывать окно, даже когда Outlook закрыт";
                tray.AutoSize = true;
                tray.Location = new Point(16, 100);
                tray.Checked = false;

                var install = new Button();
                install.Text = "Установить";
                install.Location = new Point(16, 148);
                install.Size = new Size(200, 36);
                install.Click += delegate { Run(false, tray.Checked); };

                var remove = new Button();
                remove.Text = "Удалить";
                remove.Location = new Point(232, 148);
                remove.Size = new Size(200, 36);
                remove.Click += delegate { Run(true, false); };

                AcceptButton = install;
                Controls.Add(lead);
                Controls.Add(tray);
                Controls.Add(install);
                Controls.Add(remove);
                try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
                catch { }
            }

            void Run(bool remove, bool tray)
            {
                try
                {
                    if (Process.GetProcessesByName("OUTLOOK").Length > 0)
                    {
                        MessageBox.Show("Сначала полностью выйдите из Outlook: Файл → Выход. Затем запустите установку снова.",
                            Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    if (!remove && !OutlookIsSupportedOrMissing())
                    {
                        MessageBox.Show("Нужен классический Outlook. Новая версия Outlook эту надстройку не загружает.",
                            Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (remove) Uninstall();
                    else Install(tray, false);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        static void Install(bool tray, bool quiet)
        {
            string deploy = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TelemostJoin");
            Directory.CreateDirectory(deploy);
            DisableTray();
            string dll = Path.Combine(deploy, "TelemostJoin.Addin.dll");
            Extract("AddinDll", dll);
            Extract("ExtDll", Path.Combine(deploy, "Extensibility.dll"));
            string trayExe = Path.Combine(deploy, "Vovremya.exe");
            Extract("TrayExe", trayExe);
            if (tray) EnableTray(trayExe);

            string codeBase = new Uri(dll).AbsoluteUri;
            string clsidRel = @"Software\Classes\CLSID\" + Clsid;
            string inproc = clsidRel + @"\InprocServer32";
            string inprocVer = inproc + @"\1.0.0.0";

            SetDefault(@"Software\Classes\" + ProgId, ClassName);
            SetDefault(@"Software\Classes\" + ProgId + @"\CLSID", Clsid);
            SetDefault(clsidRel, ClassName);
            SetDefault(inproc, "mscoree.dll");
            SetString(inproc, "ThreadingModel", "Both");
            SetString(inproc, "Class", ClassName);
            SetString(inproc, "Assembly", AssemblyName);
            SetString(inproc, "RuntimeVersion", "v4.0.30319");
            SetString(inproc, "CodeBase", codeBase);
            SetString(inprocVer, "Class", ClassName);
            SetString(inprocVer, "Assembly", AssemblyName);
            SetString(inprocVer, "RuntimeVersion", "v4.0.30319");
            SetString(inprocVer, "CodeBase", codeBase);
            SetDefault(clsidRel + @"\ProgId", ProgId);
            using (Registry.CurrentUser.CreateSubKey(clsidRel + @"\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}")) { }

            string addin = @"Software\Microsoft\Office\Outlook\Addins\" + ProgId;
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(addin))
            {
                key.SetValue("FriendlyName", "Вовремя");
                key.SetValue("Description", "Открывает Яндекс Телемост к началу встречи");
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                key.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
            }
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"))
            {
                key.SetValue(ProgId, 1, RegistryValueKind.DWord);
            }

            string installedExe = Path.Combine(deploy, "Vovremya-setup.exe");
            string self = Application.ExecutablePath;
            if (!string.Equals(Path.GetFullPath(self), Path.GetFullPath(installedExe), StringComparison.OrdinalIgnoreCase))
                File.Copy(self, installedExe, true);
            CreateShortcut(ShortcutPath(), installedExe);
            if (quiet) return;

            string done = tray
                ? "Готово. Откройте Outlook: кнопка «Вовремя» на вкладке Календарь. Окно будет появляться и при закрытом Outlook — значок в трее."
                : "Готово. Откройте Outlook и перейдите на вкладку Календарь: там кнопка «Вовремя». Ярлык «Вовремя» лежит в меню Пуск.";
            MessageBox.Show(done, "Вовремя — установка", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        static void EnableTray(string exePath)
        {
            string flag = Path.Combine(Path.GetDirectoryName(exePath), "tray.on");
            File.WriteAllText(flag, "1");
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
            {
                key.SetValue("Vovremya", "\"" + exePath + "\"");
            }
            if (Process.GetProcessesByName("Vovremya").Length == 0)
            {
                var start = new ProcessStartInfo();
                start.FileName = exePath;
                start.WorkingDirectory = Path.GetDirectoryName(exePath);
                start.UseShellExecute = false;
                Process.Start(start);
            }
        }

        static void DisableTray()
        {
            try
            {
                string flag = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "TelemostJoin", "tray.on");
                if (File.Exists(flag)) File.Delete(flag);
            }
            catch { }
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run", true))
                {
                    if (key != null) key.DeleteValue("Vovremya", false);
                }
            }
            catch { }
            try
            {
                Process[] found = Process.GetProcessesByName("Vovremya");
                for (int i = 0; i < found.Length; i++)
                {
                    try { found[i].Kill(); } catch { }
                }
            }
            catch { }
        }

        static void Uninstall()
        {
            DisableTray();
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Office\Outlook\Addins\" + ProgId, false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\" + ProgId, false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\CLSID\" + Clsid, false); } catch { }
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList", true))
                {
                    if (key != null) key.DeleteValue(ProgId, false);
                }
            }
            catch { }
            try
            {
                string link = ShortcutPath();
                if (File.Exists(link)) File.Delete(link);
                string folder = Path.GetDirectoryName(link);
                if (Directory.Exists(folder) && Directory.GetFileSystemEntries(folder).Length == 0)
                    Directory.Delete(folder);
            }
            catch { }
            MessageBox.Show("Надстройка снята. Папку %LOCALAPPDATA%\\TelemostJoin можно удалить вручную.",
                "Вовремя — установка", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        static void Extract(string resourceName, string destPath)
        {
            using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (input == null) throw new InvalidOperationException("В установщике нет файла " + resourceName);
                using (FileStream output = File.Create(destPath))
                {
                    byte[] buffer = new byte[81920];
                    int read;
                    while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                        output.Write(buffer, 0, read);
                }
            }
        }

        static void SetDefault(string relative, string value)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(relative))
                key.SetValue("", value);
        }

        static void SetString(string relative, string name, string value)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(relative))
                key.SetValue(name, value, RegistryValueKind.String);
        }

        static bool OutlookIsSupportedOrMissing()
        {
            string path = FindOutlook();
            if (string.IsNullOrEmpty(path) || !File.Exists(path)) return true;
            try
            {
                ushort machine = ReadMachine(path);
                return machine == 0x14c || machine == 0x8664 || machine == 0xAA64;
            }
            catch
            {
                return true;
            }
        }

        static ushort ReadMachine(string path)
        {
            using (FileStream fs = File.OpenRead(path))
            using (var reader = new BinaryReader(fs))
            {
                fs.Seek(0x3C, SeekOrigin.Begin);
                int pe = reader.ReadInt32();
                fs.Seek(pe + 4, SeekOrigin.Begin);
                return reader.ReadUInt16();
            }
        }

        static string ShortcutPath()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                "Вовремя",
                "Вовремя.lnk");
        }

        static void CreateShortcut(string linkPath, string targetPath)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(linkPath));
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            object shell = Activator.CreateInstance(shellType);
            object shortcut = shellType.InvokeMember(
                "CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { linkPath });
            Type shortcutType = shortcut.GetType();
            shortcutType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath });
            shortcutType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { Path.GetDirectoryName(targetPath) });
            shortcutType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { "Открывает Яндекс Телемост к началу встречи" });
            shortcutType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath + ",0" });
            shortcutType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
        }

        static string FindOutlook()
        {
            string from64 = ReadOutlookPath(RegistryView.Registry64);
            if (!string.IsNullOrEmpty(from64)) return from64;
            string from32 = ReadOutlookPath(RegistryView.Registry32);
            if (!string.IsNullOrEmpty(from32)) return from32;
            string[] candidates = new string[]
            {
                @"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
                @"C:\Program Files\Microsoft Office\Office16\OUTLOOK.EXE",
                @"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE",
                @"C:\Program Files (x86)\Microsoft Office\Office16\OUTLOOK.EXE"
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) return candidates[i];
            }
            return null;
        }

        static string ReadOutlookPath(RegistryView view)
        {
            try
            {
                using (RegistryKey hive = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (RegistryKey key = hive.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"))
                {
                    if (key == null) return null;
                    object value = key.GetValue("");
                    if (value != null && File.Exists(value.ToString())) return value.ToString();
                }
            }
            catch { }
            return null;
        }
    }
}
