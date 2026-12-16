using System;
using System.IO;
using System.Text;

namespace TelemostJoin.Addin.Services
{
    public static class AddinLog
    {
        const long MaxBytes = 512 * 1024;
        static readonly object Gate = new object();
        public static readonly string Dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "TelemostJoin");
        public static readonly string PathFile = Path.Combine(Dir, "join.log");

        public static void Info(string msg)
        {
            Write("INF", msg, null);
        }

        public static void Error(string msg, Exception ex)
        {
            Write("ERR", msg, ex);
        }

        static void Write(string level, string msg, Exception ex)
        {
            try
            {
                lock (Gate)
                {
                    if (!Directory.Exists(Dir)) Directory.CreateDirectory(Dir);
                    RotateIfNeeded();
                    var sb = new StringBuilder(256);
                    sb.Append(DateTime.Now.ToString("s"));
                    sb.Append(' ');
                    sb.Append(level);
                    sb.Append(' ');
                    sb.Append(msg ?? "");
                    if (ex != null)
                    {
                        sb.Append(" :: ");
                        sb.Append(ex.GetType().FullName);
                        sb.Append(": ");
                        sb.Append(ex.Message);
                    }
                    sb.AppendLine();
                    File.AppendAllText(PathFile, sb.ToString(), Encoding.UTF8);
                }
            }
            catch { }
        }

        static void RotateIfNeeded()
        {
            try
            {
                if (!File.Exists(PathFile)) return;
                var fi = new FileInfo(PathFile);
                if (fi.Length < MaxBytes) return;
                string bak = PathFile + ".old";
                if (File.Exists(bak)) File.Delete(bak);
                File.Move(PathFile, bak);
            }
            catch { }
        }
    }
}
