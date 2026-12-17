using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace TelemostJoin.Addin.Services
{
    /// <summary>
    /// The add-in writes a heartbeat while Outlook is running.
    /// The optional tray program stays quiet until the file is gone or stale.
    /// </summary>
    public static class OutlookPresence
    {
        const int FreshSeconds = 45;

        public static string FilePath
        {
            get { return Path.Combine(AddinLog.Dir, "outlook-alive.txt"); }
        }

        public static void Pulse()
        {
            try
            {
                if (!Directory.Exists(AddinLog.Dir)) Directory.CreateDirectory(AddinLog.Dir);
                File.WriteAllText(FilePath, DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture), Encoding.ASCII);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Пульс Outlook", ex);
            }
        }

        public static void Stop()
        {
            try
            {
                if (File.Exists(FilePath)) File.Delete(FilePath);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Пульс Outlook", ex);
            }
        }

        public static bool IsAlive()
        {
            try
            {
                if (!File.Exists(FilePath)) return false;
                string text = File.ReadAllText(FilePath).Trim();
                long ticks;
                if (!long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out ticks))
                    return false;
                long age = DateTime.UtcNow.Ticks - ticks;
                if (age < 0) return true;
                return new TimeSpan(age).TotalSeconds <= FreshSeconds;
            }
            catch
            {
                return false;
            }
        }
    }
}
