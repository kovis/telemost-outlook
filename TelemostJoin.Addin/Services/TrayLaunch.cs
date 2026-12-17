using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace TelemostJoin.Addin.Services
{
    /// <summary>
    /// Optional tray program. Off unless the user turns it on.
    /// The Outlook add-in never requires this program.
    /// </summary>
    public static class TrayLaunch
    {
        public const string RunValueName = "Vovremya";
        const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";

        public static string ExePath
        {
            get { return Path.Combine(AddinLog.Dir, "Vovremya.exe"); }
        }

        public static string FlagPath
        {
            get { return Path.Combine(AddinLog.Dir, "tray.on"); }
        }

        public static bool ExeInstalled()
        {
            return File.Exists(ExePath);
        }

        public static bool IsEnabled()
        {
            try
            {
                if (!File.Exists(FlagPath)) return false;
                string text = File.ReadAllText(FlagPath).Trim();
                return text == "1";
            }
            catch
            {
                return false;
            }
        }

        public static void SetEnabled(bool on)
        {
            try
            {
                if (!Directory.Exists(AddinLog.Dir)) Directory.CreateDirectory(AddinLog.Dir);
                if (!on)
                {
                    if (File.Exists(FlagPath)) File.Delete(FlagPath);
                    RemoveRun();
                    return;
                }
                if (!ExeInstalled()) return;
                File.WriteAllText(FlagPath, "1");
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RunKey))
                {
                    key.SetValue(RunValueName, "\"" + ExePath + "\"");
                }
                if (!IsProcessRunning())
                {
                    var start = new ProcessStartInfo();
                    start.FileName = ExePath;
                    start.WorkingDirectory = Path.GetDirectoryName(ExePath);
                    start.UseShellExecute = false;
                    Process.Start(start);
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Автозагрузка", ex);
            }
        }

        public static void RemoveRun()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunKey, true))
                {
                    if (key != null) key.DeleteValue(RunValueName, false);
                }
            }
            catch { }
        }

        static bool IsProcessRunning()
        {
            try { return Process.GetProcessesByName("Vovremya").Length > 0; }
            catch { return false; }
        }
    }
}
