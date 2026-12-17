using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace TelemostJoin.Addin.Services
{
    public sealed class ScheduledMeeting
    {
        public string Key;
        public string Subject;
        public DateTime Start;
        public DateTime End;
        public string Url;
    }

    /// <summary>
    /// Meetings the add-in saved so the optional tray program can notify
    /// after Outlook has quit. The add-in does not read this file back.
    /// </summary>
    public static class MeetingSchedule
    {
        public static string FilePath
        {
            get { return Path.Combine(AddinLog.Dir, "upcoming.txt"); }
        }

        public static void Save(IList<ScheduledMeeting> items)
        {
            Save(FilePath, items);
        }

        public static void Save(string path, IList<ScheduledMeeting> items)
        {
            var sb = new StringBuilder();
            if (items != null)
            {
                for (int i = 0; i < items.Count; i++)
                {
                    ScheduledMeeting meeting = items[i];
                    if (meeting == null || string.IsNullOrEmpty(meeting.Key) || string.IsNullOrEmpty(meeting.Url))
                        continue;
                    DateTime startUtc = DateTime.SpecifyKind(meeting.Start, DateTimeKind.Local).ToUniversalTime();
                    DateTime endUtc = DateTime.SpecifyKind(meeting.End, DateTimeKind.Local).ToUniversalTime();
                    sb.Append(OneLine(meeting.Key));
                    sb.Append('\t');
                    sb.Append(startUtc.Ticks.ToString(CultureInfo.InvariantCulture));
                    sb.Append('\t');
                    sb.Append(endUtc.Ticks.ToString(CultureInfo.InvariantCulture));
                    sb.Append('\t');
                    sb.Append(OneLine(meeting.Url));
                    sb.Append('\t');
                    sb.Append(Convert.ToBase64String(Encoding.UTF8.GetBytes(meeting.Subject ?? "")));
                    sb.AppendLine();
                }
            }
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, sb.ToString(), Encoding.UTF8);
            if (File.Exists(path)) File.Delete(path);
            File.Move(tmp, path);
        }

        public static List<ScheduledMeeting> Load()
        {
            return Load(FilePath);
        }

        public static List<ScheduledMeeting> Load(string path)
        {
            var list = new List<ScheduledMeeting>();
            try
            {
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return list;
                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string[] parts = lines[i].Split('\t');
                    if (parts.Length != 5) continue;
                    long startTicks;
                    long endTicks;
                    if (!long.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out startTicks))
                        continue;
                    if (!long.TryParse(parts[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out endTicks))
                        continue;
                    string subject = "";
                    try
                    {
                        byte[] raw = Convert.FromBase64String(parts[4]);
                        subject = Encoding.UTF8.GetString(raw);
                    }
                    catch { }
                    var meeting = new ScheduledMeeting();
                    meeting.Key = parts[0];
                    meeting.Start = new DateTime(startTicks, DateTimeKind.Utc).ToLocalTime();
                    meeting.End = new DateTime(endTicks, DateTimeKind.Utc).ToLocalTime();
                    meeting.Url = parts[3];
                    meeting.Subject = subject;
                    list.Add(meeting);
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Список встреч", ex);
            }
            return list;
        }

        static string OneLine(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            return value.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
        }
    }
}
