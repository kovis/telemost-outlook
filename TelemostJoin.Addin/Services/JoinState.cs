using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace TelemostJoin.Addin.Services
{
    /// <summary>
    /// Remembers which occurrence was already opened or dismissed.
    /// Key is GlobalAppointmentID + start, so a weekly standup opens once per day.
    /// </summary>
    public sealed class JoinState
    {
        const char Opened = 'O';
        const char Dismissed = 'D';
        static readonly long KeepTicks = TimeSpan.FromHours(36).Ticks;
        readonly string _path;
        readonly object _gate = new object();
        readonly Dictionary<string, Entry> _items = new Dictionary<string, Entry>(StringComparer.Ordinal);

        sealed class Entry
        {
            public char Kind;
            public long Ticks;
        }

        public JoinState()
            : this(Path.Combine(AddinLog.Dir, "opened.txt"))
        {
        }

        public JoinState(string path)
        {
            _path = path;
            Load();
        }

        public bool IsOpened(string key)
        {
            lock (_gate) return Has(key, Opened);
        }

        public bool IsDismissed(string key)
        {
            lock (_gate) return Has(key, Dismissed);
        }

        public void MarkOpened(string key)
        {
            lock (_gate)
            {
                Put(key, Opened);
                Save();
            }
        }

        public void MarkDismissed(string key)
        {
            lock (_gate)
            {
                Put(key, Dismissed);
                Save();
            }
        }

        public void Reload()
        {
            lock (_gate)
            {
                _items.Clear();
                Load();
            }
        }

        public void ClearOpened(string key)
        {
            lock (_gate)
            {
                Entry e;
                if (_items.TryGetValue(key, out e) && e.Kind == Opened)
                {
                    _items.Remove(key);
                    Save();
                }
            }
        }

        bool Has(string key, char kind)
        {
            Entry e;
            return key != null && _items.TryGetValue(key, out e) && e.Kind == kind;
        }

        void Put(string key, char kind)
        {
            if (string.IsNullOrEmpty(key)) return;
            _items[key] = new Entry { Kind = kind, Ticks = DateTime.UtcNow.Ticks };
        }

        void Load()
        {
            try
            {
                if (!File.Exists(_path)) return;
                string[] lines = File.ReadAllLines(_path);
                long cutoff = DateTime.UtcNow.Ticks - KeepTicks;
                for (int i = 0; i < lines.Length; i++)
                {
                    string[] p = lines[i].Split('\t');
                    if (p.Length != 3 || p[0].Length != 1) continue;
                    long ticks;
                    if (!long.TryParse(p[2], out ticks)) continue;
                    if (ticks < cutoff) continue;
                    char kind = p[0][0];
                    if (kind != Opened && kind != Dismissed) continue;
                    _items[p[1]] = new Entry { Kind = kind, Ticks = ticks };
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Load state", ex);
            }
        }

        void Save()
        {
            try
            {
                string dir = Path.GetDirectoryName(_path);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
                long cutoff = DateTime.UtcNow.Ticks - KeepTicks;
                var sb = new StringBuilder();
                foreach (var pair in _items)
                {
                    if (pair.Value.Ticks < cutoff) continue;
                    sb.Append(pair.Value.Kind);
                    sb.Append('\t');
                    sb.Append(pair.Key);
                    sb.Append('\t');
                    sb.Append(pair.Value.Ticks);
                    sb.AppendLine();
                }
                File.WriteAllText(_path, sb.ToString(), Encoding.UTF8);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Save state", ex);
            }
        }
    }
}
