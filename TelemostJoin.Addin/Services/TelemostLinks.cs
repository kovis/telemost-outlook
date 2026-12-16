using System;
using System.Text.RegularExpressions;

namespace TelemostJoin.Addin.Services
{
    public static class TelemostLinks
    {
        // telemost.yandex.ru/j/… and telemost.360.yandex.ru/j/…
        static readonly Regex Re = new Regex(
            @"https?://telemost(?:\.360)?\.yandex\.(?:ru|com|by|kz|ua)/j/[A-Za-z0-9_-]+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string Extract(string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            Match m = Re.Match(text);
            if (!m.Success) return null;
            return m.Value;
        }

        /// <summary>
        /// The desktop app receives telemost://https//host/j/id
        /// (the colon after https is omitted) and turns it back into the join link.
        /// </summary>
        public static string ToAppUrl(string httpsUrl)
        {
            string canon = Extract(httpsUrl);
            if (canon == null) return null;
            string scheme = "https";
            string rest = canon;
            if (rest.StartsWith("http://", StringComparison.OrdinalIgnoreCase))
            {
                scheme = "http";
                rest = rest.Substring("http://".Length);
            }
            else if (rest.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                rest = rest.Substring("https://".Length);
            }
            return "telemost://" + scheme + "//" + rest;
        }

        public static string OccurrenceKey(string globalId, System.DateTime startLocal)
        {
            string id = string.IsNullOrEmpty(globalId) ? "no-id" : globalId;
            id = id.Replace("\t", " ").Replace("\r", " ").Replace("\n", " ");
            System.DateTime utc = System.DateTime.SpecifyKind(startLocal, System.DateTimeKind.Local).ToUniversalTime();
            return id + "|" + utc.ToString("yyyyMMddHHmm");
        }
    }
}
