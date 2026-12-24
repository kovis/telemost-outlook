using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Web.Script.Serialization;

namespace TelemostJoin.Addin.Services
{
    public sealed class UpdateInfo
    {
        public Version Version;
        public string Tag;
        public string DownloadUrl;
        public long Size;
        public string PageUrl;
    }

    /// <summary>
    /// Asks GitHub for the latest release at most once a day and downloads its installer.
    /// The installer runs with /update: it waits until Outlook exits, because Outlook keeps the add-in DLL locked.
    /// </summary>
    public static class UpdateCheck
    {
        public const string Repo = "kovis/telemost-outlook";
        public const string AssetName = "Vovremya-setup.exe";
        public const string ReleasesUrl = "https://github.com/" + Repo + "/releases";
        const string ApiUrl = "https://api.github.com/repos/" + Repo + "/releases/latest";
        const string DownloadPrefix = "https://github.com/" + Repo + "/releases/download/";
        static readonly TimeSpan Interval = TimeSpan.FromHours(24);

        static string StampPath
        {
            get { return Path.Combine(AddinLog.Dir, "update.txt"); }
        }

        public static Version Current
        {
            get
            {
                try
                {
                    string text = FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).ProductVersion;
                    Version v = ParseVersion(text);
                    if (v != null) return v;
                }
                catch { }
                return new Version(0, 0, 0);
            }
        }

        public static Version ParseVersion(string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            text = text.Trim();
            if (text.StartsWith("v", StringComparison.OrdinalIgnoreCase)) text = text.Substring(1);
            int cut = text.IndexOfAny(new[] { '-', '+', ' ' });
            if (cut > 0) text = text.Substring(0, cut);
            Version v;
            if (!Version.TryParse(text, out v)) return null;
            return new Version(v.Major, v.Minor, Math.Max(0, v.Build));
        }

        public static string Show(Version v)
        {
            return v == null ? "" : v.Major + "." + v.Minor + "." + Math.Max(0, v.Build);
        }

        /// <summary>Latest release from the GitHub API JSON, or null when it has no installer.</summary>
        public static UpdateInfo ParseRelease(string json)
        {
            var root = new JavaScriptSerializer().DeserializeObject(json) as Dictionary<string, object>;
            if (root == null) return null;
            object tagValue;
            if (!root.TryGetValue("tag_name", out tagValue)) return null;
            string tag = tagValue as string;
            Version version = ParseVersion(tag);
            if (version == null) return null;
            object assetsValue;
            if (!root.TryGetValue("assets", out assetsValue)) return null;
            var assets = assetsValue as IEnumerable;
            if (assets == null) return null;
            foreach (object raw in assets)
            {
                var asset = raw as Dictionary<string, object>;
                if (asset == null) continue;
                object name;
                if (!asset.TryGetValue("name", out name) || !AssetName.Equals(name as string, StringComparison.OrdinalIgnoreCase)) continue;
                object url;
                if (!asset.TryGetValue("browser_download_url", out url)) continue;
                string link = url as string;
                if (link == null || !link.StartsWith(DownloadPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                object size;
                asset.TryGetValue("size", out size);
                var info = new UpdateInfo();
                info.Version = version;
                info.Tag = tag;
                info.DownloadUrl = link;
                info.Size = size == null ? 0 : Convert.ToInt64(size, CultureInfo.InvariantCulture);
                info.PageUrl = ReleasesUrl + "/tag/" + tag;
                return info;
            }
            return null;
        }

        /// <summary>Newer release than the installed one, or null. Throws when GitHub cannot be reached.</summary>
        public static UpdateInfo FetchNewer()
        {
            string json;
            using (WebClient web = Client())
                json = web.DownloadString(ApiUrl);
            MarkChecked();
            UpdateInfo info = ParseRelease(json);
            if (info == null || info.Version <= Current) return null;
            return info;
        }

        public static bool Due()
        {
            DateTime last = ParseTime(ReadStamp("Checked"));
            return DateTime.UtcNow - last >= Interval;
        }

        public static bool IsSkipped(UpdateInfo info)
        {
            Version skipped = ParseVersion(ReadStamp("Skip"));
            return skipped != null && info != null && info.Version <= skipped;
        }

        public static void Skip(UpdateInfo info)
        {
            WriteStamp("Skip", Show(info.Version));
        }

        static void MarkChecked()
        {
            WriteStamp("Checked", DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture));
        }

        /// <summary>Downloads the installer to %TEMP% and checks its size and version.</summary>
        public static string Download(UpdateInfo info)
        {
            string dir = Path.Combine(Path.GetTempPath(), "Vovremya-" + Show(info.Version));
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, AssetName);
            string part = path + ".part";
            using (WebClient web = Client())
                web.DownloadFile(info.DownloadUrl, part);
            long length = new FileInfo(part).Length;
            if (info.Size > 0 && length != info.Size)
                throw new InvalidDataException("Файл скачался не полностью: " + length + " из " + info.Size + " байт.");
            Version got = ParseVersion(FileVersionInfo.GetVersionInfo(part).ProductVersion);
            if (got != info.Version)
                throw new InvalidDataException("В скачанном файле версия " + Show(got) + " вместо " + Show(info.Version) + ".");
            if (File.Exists(path)) File.Delete(path);
            File.Move(part, path);
            return path;
        }

        public static void RunInstaller(string path)
        {
            var start = new ProcessStartInfo();
            start.FileName = path;
            start.Arguments = "/update";
            start.WorkingDirectory = Path.GetDirectoryName(path);
            start.UseShellExecute = true;
            Process.Start(start);
        }

        static WebClient Client()
        {
            ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; // TLS 1.2
            var web = new WebClient();
            web.Encoding = Encoding.UTF8;
            web.Headers[HttpRequestHeader.UserAgent] = "Vovremya/" + Show(Current);
            web.Headers[HttpRequestHeader.Accept] = "application/vnd.github+json";
            return web;
        }

        static DateTime ParseTime(string text)
        {
            DateTime t;
            if (string.IsNullOrEmpty(text)) return DateTime.MinValue;
            return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out t)
                ? t.ToUniversalTime()
                : DateTime.MinValue;
        }

        static string ReadStamp(string key)
        {
            try
            {
                if (!File.Exists(StampPath)) return null;
                foreach (string line in File.ReadAllLines(StampPath))
                {
                    int eq = line.IndexOf('=');
                    if (eq > 0 && line.Substring(0, eq).Trim() == key) return line.Substring(eq + 1).Trim();
                }
            }
            catch { }
            return null;
        }

        static void WriteStamp(string key, string value)
        {
            try
            {
                var lines = new List<string>();
                if (File.Exists(StampPath))
                {
                    foreach (string line in File.ReadAllLines(StampPath))
                    {
                        int eq = line.IndexOf('=');
                        if (eq > 0 && line.Substring(0, eq).Trim() == key) continue;
                        if (line.Trim().Length > 0) lines.Add(line);
                    }
                }
                lines.Add(key + "=" + value);
                if (!Directory.Exists(AddinLog.Dir)) Directory.CreateDirectory(AddinLog.Dir);
                File.WriteAllLines(StampPath, lines.ToArray(), Encoding.UTF8);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Отметка обновлений", ex);
            }
        }
    }
}
