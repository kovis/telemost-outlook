using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace TelemostJoin.Addin.Services
{
    public sealed class JoinSettings
    {
        public bool Enabled = true;
        public bool PlaySound = true;
        public bool LatePrompt = true;
        public bool SkipTentative = true;
        public int GraceMinutes = 5;
        public int WarnMinutes = 2;

        public static string FilePath
        {
            get { return Path.Combine(AddinLog.Dir, "settings.txt"); }
        }

        public static JoinSettings Load()
        {
            var s = new JoinSettings();
            try
            {
                if (!File.Exists(FilePath)) return s;
                string[] lines = File.ReadAllLines(FilePath);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1).Trim();
                    if (key == "Enabled") s.Enabled = val == "1" || val.Equals("true", StringComparison.OrdinalIgnoreCase);
                    else if (key == "PlaySound") s.PlaySound = val == "1" || val.Equals("true", StringComparison.OrdinalIgnoreCase);
                    else if (key == "LatePrompt") s.LatePrompt = val == "1" || val.Equals("true", StringComparison.OrdinalIgnoreCase);
                    else if (key == "SkipTentative") s.SkipTentative = val == "1" || val.Equals("true", StringComparison.OrdinalIgnoreCase);
                    else if (key == "GraceMinutes")
                    {
                        int n;
                        if (int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out n))
                            s.GraceMinutes = n;
                    }
                    else if (key == "WarnMinutes")
                    {
                        int n;
                        if (int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out n))
                            s.WarnMinutes = n;
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Load settings", ex);
            }
            s.GraceMinutes = ClampGrace(s.GraceMinutes);
            s.WarnMinutes = ClampWarn(s.WarnMinutes);
            return s;
        }

        public void Save()
        {
            GraceMinutes = ClampGrace(GraceMinutes);
            WarnMinutes = ClampWarn(WarnMinutes);
            try
            {
                if (!Directory.Exists(AddinLog.Dir)) Directory.CreateDirectory(AddinLog.Dir);
                var sb = new StringBuilder();
                sb.Append("Enabled=").Append(Enabled ? "true" : "false").AppendLine();
                sb.Append("PlaySound=").Append(PlaySound ? "true" : "false").AppendLine();
                sb.Append("LatePrompt=").Append(LatePrompt ? "true" : "false").AppendLine();
                sb.Append("SkipTentative=").Append(SkipTentative ? "true" : "false").AppendLine();
                sb.Append("GraceMinutes=").Append(GraceMinutes.ToString(CultureInfo.InvariantCulture)).AppendLine();
                sb.Append("WarnMinutes=").Append(WarnMinutes.ToString(CultureInfo.InvariantCulture)).AppendLine();
                File.WriteAllText(FilePath, sb.ToString(), Encoding.UTF8);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Save settings", ex);
            }
        }

        public static int ClampGrace(int minutes)
        {
            if (minutes < 1) return 1;
            if (minutes > 15) return 15;
            return minutes;
        }

        public static int ClampWarn(int minutes)
        {
            if (minutes < 0) return 0;
            if (minutes > 5) return 5;
            return minutes;
        }
    }
}
