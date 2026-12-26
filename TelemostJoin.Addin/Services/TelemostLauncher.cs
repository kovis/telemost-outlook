using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace TelemostJoin.Addin.Services
{
    public static class TelemostLauncher
    {
        const string ExeName = "YandexTelemost.exe";
        const string InstallerKey = @"Software\Yandex\Yandex.Telemost.2.Installer";
        const string ProtocolKey = @"Software\Classes\telemost\shell\open\command";
        const string BrowserKey = @"Software\Yandex\Telemost\Browser";
        // Current MSI product code, plus the key of older Telemost builds.
        static readonly string[] UninstallKeys =
        {
            @"Software\Microsoft\Windows\CurrentVersion\Uninstall\{DC7296DE-47F0-5EA1-A6AF-BCB89814AFF0}",
            @"Software\Microsoft\Windows\CurrentVersion\Uninstall\YandexTelemost"
        };

        static string _cachedExe;

        /// <summary>
        /// Starts the installed Yandex Telemost with the meeting link.
        /// The public Telemost API only creates meetings; the desktop app
        /// joins through its telemost: protocol and --conf-url.
        /// If the app is not installed, the https link opens in the browser.
        /// </summary>
        public static bool TryOpen(string url)
        {
            string canon = TelemostLinks.Extract(url);
            if (canon == null) return false;
            string appUrl = TelemostLinks.ToAppUrl(canon);
            if (TryStartApp(appUrl)) return true;
            return TryBrowser(canon);
        }

        static bool TryStartApp(string appUrl)
        {
            string exe = FindExe();
            if (exe == null) return false;
            try
            {
                var info = new ProcessStartInfo();
                info.FileName = exe;
                info.Arguments = "--conf-url=\"" + appUrl + "\"";
                info.WorkingDirectory = Path.GetDirectoryName(exe);
                info.UseShellExecute = false;
                Process.Start(info);
                AddinLog.Info("Запущен Телемост: " + appUrl);
                return true;
            }
            catch (Exception ex)
            {
                AddinLog.Error("Запуск Телемоста", ex);
                _cachedExe = null;
                return false;
            }
        }

        static bool TryBrowser(string httpsUrl)
        {
            try
            {
                var info = new ProcessStartInfo();
                info.FileName = httpsUrl;
                info.UseShellExecute = true;
                Process.Start(info);
                AddinLog.Info("Приложения нет, открыто в браузере: " + httpsUrl);
                return true;
            }
            catch (Exception ex)
            {
                AddinLog.Error("Open " + httpsUrl, ex);
                return false;
            }
        }

        /// <summary>
        /// Looks for YandexTelemost.exe from the cheapest and most reliable source to the slowest.
        /// The installer writes the folder it used, for all users (HKLM) or for this user only (HKCU),
        /// so a custom folder or a per-user install is found too. The browser is the last resort.
        /// </summary>
        internal static string FindExe()
        {
            string cached = _cachedExe;
            if (cached != null && File.Exists(cached)) return cached;

            string exe = FromRegistry();
            if (exe == null) exe = FromDefaultFolders();
            if (exe == null) exe = FromRunningProcess();
            _cachedExe = exe;
            return exe;
        }

        static string FromRegistry()
        {
            // Machine-wide install first, then a per-user install of this account.
            RegistryHive[] hives = { RegistryHive.LocalMachine, RegistryHive.CurrentUser };
            foreach (RegistryHive hive in hives)
            {
                string dir = ReadString(hive, InstallerKey, "InstallDir");
                string name = ReadString(hive, InstallerKey, "MainExe");
                string exe = Existing(PathIn(dir, string.IsNullOrEmpty(name) ? ExeName : name));
                if (exe != null) return exe;

                exe = Existing(ExeFromCommand(ReadString(hive, ProtocolKey, null)));
                if (exe != null) return exe;

                exe = Existing(ReadString(hive, BrowserKey, "TargetPath"));
                if (exe != null) return exe;

                foreach (string key in UninstallKeys)
                {
                    exe = Existing(PathIn(ReadString(hive, key, "InstallLocation"), ExeName));
                    if (exe != null) return exe;
                }
            }
            return null;
        }

        static string FromDefaultFolders()
        {
            // MSI defaults: Program Files for a machine install, LocalAppData\Programs for a per-user install.
            string[] roots =
            {
                Environment.GetEnvironmentVariable("ProgramW6432"),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs")
            };
            foreach (string root in roots)
            {
                if (string.IsNullOrEmpty(root)) continue;
                string exe = Existing(Path.Combine(Path.Combine(root, @"Yandex\YandexTelemost"), ExeName));
                if (exe != null) return exe;
            }
            return null;
        }

        /// <summary>Slowest check: only helps when Telemost runs from a folder nothing else revealed.</summary>
        static string FromRunningProcess()
        {
            Process[] found;
            try { found = Process.GetProcessesByName("YandexTelemost"); }
            catch { return null; }
            string exe = null;
            foreach (Process p in found)
            {
                try
                {
                    if (exe == null && p.MainModule != null) exe = Existing(p.MainModule.FileName);
                }
                catch { }
                finally { p.Dispose(); }
            }
            return exe;
        }

        /// <summary>Reads the 64-bit registry view: Telemost is 64-bit, Outlook may be 32-bit.</summary>
        static string ReadString(RegistryHive hive, string subKey, string name)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, RegistryView.Registry64))
                using (RegistryKey key = root.OpenSubKey(subKey))
                {
                    if (key == null) return null;
                    return key.GetValue(name) as string;
                }
            }
            catch { return null; }
        }

        /// <summary>Path of the exe in a protocol command: "C:\...\YandexTelemost.exe" --conf-url="%1".</summary>
        internal static string ExeFromCommand(string command)
        {
            if (string.IsNullOrEmpty(command)) return null;
            command = command.Trim();
            string path;
            if (command.StartsWith("\"", StringComparison.Ordinal))
            {
                int end = command.IndexOf('"', 1);
                if (end < 2) return null;
                path = command.Substring(1, end - 1);
            }
            else
            {
                int exe = command.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
                path = exe < 0 ? command : command.Substring(0, exe + 4);
            }
            path = path.Trim();
            return path.Length == 0 ? null : path;
        }

        static string PathIn(string folder, string file)
        {
            if (string.IsNullOrEmpty(folder)) return null;
            try { return Path.Combine(folder.Trim().Trim('"'), file); }
            catch { return null; }
        }

        static string Existing(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;
            try { return File.Exists(path) ? path : null; }
            catch { return null; }
        }
    }
}
