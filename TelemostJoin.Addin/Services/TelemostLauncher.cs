using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace TelemostJoin.Addin.Services
{
    public static class TelemostLauncher
    {
        const string FallbackExe = @"C:\Program Files\Yandex\YandexTelemost\YandexTelemost.exe";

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

        static string FindExe()
        {
            string fromReg = ExeFromProtocol();
            if (!string.IsNullOrEmpty(fromReg) && File.Exists(fromReg)) return fromReg;
            if (File.Exists(FallbackExe)) return FallbackExe;
            return null;
        }

        static string ExeFromProtocol()
        {
            try
            {
                using (RegistryKey key = Registry.LocalMachine.OpenSubKey(@"Software\Classes\telemost\shell\open\command"))
                {
                    if (key == null) return null;
                    string cmd = key.GetValue(null) as string;
                    if (string.IsNullOrEmpty(cmd)) return null;
                    cmd = cmd.Trim();
                    if (cmd.Length > 2 && cmd[0] == '"')
                    {
                        int end = cmd.IndexOf('"', 1);
                        if (end > 1) return cmd.Substring(1, end - 1);
                    }
                }
            }
            catch { }
            return null;
        }
    }
}
