using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using TelemostJoin.Addin.Services;
using TelemostJoin.Addin.UI;

namespace Vovremya.Tray
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                if (!SetProcessDpiAwarenessContext(new IntPtr(-4)))
                    SetProcessDPIAware();
            }
            catch
            {
                try { SetProcessDPIAware(); } catch { }
            }
            bool created;
            using (var mutex = new Mutex(true, @"Local\Vovremya.Tray", out created))
            {
                if (!created) return;
                if (!TrayLaunch.IsEnabled()) return;
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new TrayApp());
            }
        }

        [DllImport("user32.dll")]
        static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();
    }

    /// <summary>
    /// Watches the meeting list the add-in saved. Stays quiet while Outlook is open.
    /// </summary>
    sealed class TrayApp : ApplicationContext
    {
        readonly NotifyIcon _icon;
        readonly System.Windows.Forms.Timer _clock;
        readonly JoinState _state = new JoinState();
        readonly Dictionary<string, EarlyAlertForm> _alerts = new Dictionary<string, EarlyAlertForm>(StringComparer.Ordinal);
        readonly HashSet<string> _busy = new HashSet<string>(StringComparer.Ordinal);
        readonly Dictionary<string, DateTime> _snoozeUntil = new Dictionary<string, DateTime>(StringComparer.Ordinal);
        readonly Dictionary<string, int> _fails = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<LateJoinForm> _late = new List<LateJoinForm>();
        readonly Icon _appIcon;
        readonly ContextMenuStrip _menu;
        readonly UpdateNotifier _updates;
        SettingsForm _settings;
        Icon _drawn;
        string _badge;
        bool _inTick;
        bool _quit;
        static readonly FieldInfo IconWindowField = typeof(NotifyIcon).GetField(
            "window", BindingFlags.Instance | BindingFlags.NonPublic);

        [DllImport("user32.dll")]
        static extern bool SetForegroundWindow(IntPtr hWnd);

        public TrayApp()
        {
            _icon = new NotifyIcon();
            try { _appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { _appIcon = null; }
            if (_appIcon == null) _appIcon = (Icon)SystemIcons.Application.Clone();
            _icon.Icon = _appIcon;
            _icon.Visible = true;
            _icon.Text = "Вовремя";
            _menu = new ContextMenuStrip();
            _icon.MouseUp += OnIconMouseUp;

            _clock = new System.Windows.Forms.Timer();
            _clock.Interval = 1000;
            _clock.Tick += OnTick;
            _clock.Start();

            _updates = new UpdateNotifier(OutlookPresence.IsAlive);
            _updates.Start();
        }

        void OnIconMouseUp(object sender, MouseEventArgs e)
        {
            if (_quit) return;
            if (e.Button != MouseButtons.Left && e.Button != MouseButtons.Right) return;
            if (_menu.Visible)
            {
                _menu.Close();
                return;
            }
            ShowRaisedMenu();
        }

        void ShowRaisedMenu()
        {
            FillMenu();
            NativeWindow window = IconWindowField == null ? null : IconWindowField.GetValue(_icon) as NativeWindow;
            if (window != null && window.Handle != IntPtr.Zero) SetForegroundWindow(window.Handle);
            Point cursor = Cursor.Position;
            Rectangle work = Screen.FromPoint(cursor).WorkingArea;
            Size size = _menu.GetPreferredSize(Size.Empty);
            if (size.Width < 40) size.Width = 180;
            if (size.Height < 24) size.Height = 48;
            const int gap = 20;
            int x = cursor.X;
            int y = cursor.Y < work.Top + 80
                ? work.Top + gap
                : work.Bottom - gap - size.Height;
            if (x + size.Width > work.Right) x = work.Right - size.Width;
            if (x < work.Left) x = work.Left;
            if (y + size.Height > work.Bottom - gap) y = work.Bottom - gap - size.Height;
            if (y < work.Top) y = work.Top;
            _menu.Show(new Point(x, y));
        }

        void FillMenu()
        {
            _menu.Items.Clear();
            if (AddOngoing(_menu) > 0) _menu.Items.Add(new ToolStripSeparator());
            var settings = new ToolStripMenuItem("Настройки…");
            settings.Click += delegate { ShowSettings(); };
            _menu.Items.Add(settings);
            UpdateInfo known = _updates.Known;
            var update = new ToolStripMenuItem(known != null
                ? "Обновить до " + UpdateCheck.Show(known.Version)
                : "Проверить обновления");
            update.Click += delegate { OnUpdateClick(); };
            _menu.Items.Add(update);
            var exit = new ToolStripMenuItem("Выход");
            exit.Click += delegate { Quit(); };
            _menu.Items.Add(exit);
        }

        int AddOngoing(ContextMenuStrip menu)
        {
            _state.Reload();
            List<ScheduledMeeting> ongoing = OngoingMeetings();
            for (int i = 0; i < ongoing.Count; i++)
            {
                ScheduledMeeting hit = ongoing[i];
                string url = hit.Url;
                string caption = OneLine(hit.Subject);
                if (caption.Length == 0) caption = "Встреча";
                if (caption.Length > 70) caption = caption.Substring(0, 67) + "...";
                var item = new ToolStripMenuItem(caption);
                item.ToolTipText = hit.Start.ToString("t") + "–" + hit.End.ToString("t");
                item.Click += delegate { TelemostLauncher.TryOpen(url); };
                menu.Items.Add(item);
            }
            return ongoing.Count;
        }

        List<ScheduledMeeting> OngoingMeetings()
        {
            var list = new List<ScheduledMeeting>();
            List<ScheduledMeeting> all = MeetingSchedule.Load();
            DateTime now = DateTime.Now;
            if (all == null) return list;
            for (int i = 0; i < all.Count; i++)
            {
                ScheduledMeeting hit = all[i];
                if (hit == null || string.IsNullOrEmpty(hit.Key) || string.IsNullOrEmpty(hit.Url)) continue;
                if (_state.IsDismissed(hit.Key)) continue;
                DateTime end = hit.End <= hit.Start ? hit.Start.AddMinutes(30) : hit.End;
                if (now < hit.Start || now >= end) continue;
                list.Add(hit);
            }
            list.Sort(delegate(ScheduledMeeting a, ScheduledMeeting b) { return b.Start.CompareTo(a.Start); });
            return list;
        }

        /// <summary>
        /// Non-modal, so meeting cards keep coming while the window is open.
        /// Settings live in the same settings.txt the add-in reads.
        /// </summary>
        void ShowSettings()
        {
            if (_settings != null && !_settings.IsDisposed)
            {
                if (_settings.WindowState == FormWindowState.Minimized) _settings.WindowState = FormWindowState.Normal;
                _settings.Activate();
                return;
            }
            _settings = new SettingsForm(false);
            _settings.FormClosed += delegate { _settings = null; };
            _settings.Show();
            _settings.Activate();
        }

        void OnUpdateClick()
        {
            if (_updates.Known != null)
            {
                _updates.Show(_updates.Known);
                return;
            }
            _updates.CheckNow(delegate(UpdateInfo info, Exception error)
            {
                if (_quit) return;
                if (info != null)
                {
                    _updates.Show(info);
                    return;
                }
                if (error != null)
                    _icon.ShowBalloonTip(5000, "Вовремя", "Не удалось проверить обновления. Проверьте интернет и попробуйте позже.", ToolTipIcon.Warning);
                else
                    _icon.ShowBalloonTip(5000, "Вовремя", "Установлена последняя версия " + UpdateCheck.Show(UpdateCheck.Current) + ".", ToolTipIcon.Info);
            });
        }

        void Quit()
        {
            if (_quit) return;
            _quit = true;
            ExitThread();
        }

        protected override void ExitThreadCore()
        {
            try { _clock.Stop(); _clock.Dispose(); } catch { }
            try { _updates.Dispose(); } catch { }
            try { if (_settings != null && !_settings.IsDisposed) _settings.Close(); } catch { }
            CloseAlerts(true);
            CloseLate();
            Icon shown = _icon.Icon;
            _icon.Visible = false;
            _icon.ContextMenuStrip = null;
            try { _menu.Dispose(); } catch { }
            _icon.Dispose();
            if (_drawn != null && _drawn != shown) _drawn.Dispose();
            if (shown != null && shown != _appIcon) shown.Dispose();
            if (_appIcon != null) _appIcon.Dispose();
            base.ExitThreadCore();
        }

        void OnTick(object sender, EventArgs e)
        {
            if (_quit || _inTick) return;
            _inTick = true;
            try
            {
                if (!TrayLaunch.IsEnabled())
                {
                    Quit();
                    return;
                }
                bool outlookOpen = OutlookPresence.IsAlive();
                if (outlookOpen)
                {
                    CloseAlerts(true);
                    CloseLate();
                }
                JoinSettings settings = JoinSettings.Load();
                _state.Reload();
                List<ScheduledMeeting> meetings = MeetingSchedule.Load();
                ShowCountdown(meetings);
                if (outlookOpen || !settings.Enabled)
                {
                    if (!settings.Enabled)
                    {
                        CloseAlerts(true);
                        CloseLate();
                    }
                    return;
                }
                for (int i = 0; i < meetings.Count; i++)
                    Consider(meetings[i], settings);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Трей", ex);
            }
            finally
            {
                _inTick = false;
            }
        }

        void ShowCountdown(List<ScheduledMeeting> meetings)
        {
            ScheduledMeeting next = NextMeeting(meetings);
            if (next == null)
            {
                SetBadge(null, false);
                _icon.Text = "Вовремя";
                return;
            }
            DateTime now = DateTime.Now;
            DateTime end = next.End <= next.Start ? next.Start.AddMinutes(30) : next.End;
            bool started = now >= next.Start && now < end;
            TimeSpan left = started ? TimeSpan.Zero : next.Start - now;
            if (left < TimeSpan.Zero) left = TimeSpan.Zero;
            SetBadge(started ? "0" : Badge(left), started || left.TotalSeconds <= 120);
            string subject = OneLine(next.Subject);
            if (subject.Length == 0) subject = "Встреча";
            _icon.Text = Tip(started ? "идёт " + subject : Clock(left) + "  " + subject);
        }

        ScheduledMeeting NextMeeting(List<ScheduledMeeting> meetings)
        {
            ScheduledMeeting best = null;
            DateTime now = DateTime.Now;
            if (meetings == null) return null;
            for (int i = 0; i < meetings.Count; i++)
            {
                ScheduledMeeting hit = meetings[i];
                if (hit == null || string.IsNullOrEmpty(hit.Key)) continue;
                if (_state.IsOpened(hit.Key) || _state.IsDismissed(hit.Key)) continue;
                DateTime end = hit.End <= hit.Start ? hit.Start.AddMinutes(30) : hit.End;
                if (now >= end) continue;
                if (best == null || hit.Start < best.Start) best = hit;
            }
            return best;
        }

        static string Badge(TimeSpan left)
        {
            if (left.TotalMinutes >= 60)
            {
                int hours = (int)Math.Ceiling(left.TotalHours);
                if (hours > 9) hours = 9;
                return hours.ToString() + "ч";
            }
            if (left.TotalMinutes >= 1)
            {
                int mins = (int)Math.Ceiling(left.TotalMinutes);
                if (mins > 99) mins = 99;
                return mins.ToString();
            }
            int sec = (int)Math.Ceiling(left.TotalSeconds);
            if (sec < 1) sec = 0;
            if (sec > 59) sec = 59;
            return sec.ToString();
        }

        static string Clock(TimeSpan left)
        {
            int hours = (int)left.TotalHours;
            if (hours > 0)
                return hours.ToString() + ":" + left.Minutes.ToString("00") + ":" + left.Seconds.ToString("00");
            return left.Minutes.ToString("00") + ":" + left.Seconds.ToString("00");
        }

        static string OneLine(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            return value.Replace('\r', ' ').Replace('\n', ' ').Trim();
        }

        static string Tip(string text)
        {
            if (string.IsNullOrEmpty(text)) return "Вовремя";
            if (text.Length <= 63) return text;
            return text.Substring(0, 60) + "...";
        }

        void SetBadge(string badge, bool urgent)
        {
            string key = (badge ?? "") + (urgent ? "!" : "") + "@" + TrayIconSize();
            if (key == _badge) return;
            _badge = key;
            if (string.IsNullOrEmpty(badge))
            {
                _icon.Icon = _appIcon;
                if (_drawn != null)
                {
                    _drawn.Dispose();
                    _drawn = null;
                }
                return;
            }
            Icon next = DrawBadge(badge, urgent);
            _icon.Icon = next;
            if (_drawn != null) _drawn.Dispose();
            _drawn = next;
        }

        static Icon DrawBadge(string label, bool urgent)
        {
            int size = TrayIconSize();
            using (var bmp = new Bitmap(size, size))
            using (Graphics g = Graphics.FromImage(bmp))
            using (var format = new StringFormat(StringFormat.GenericTypographic))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.Clear(Color.Transparent);
                Color disk = urgent ? Color.FromArgb(214, 40, 40) : Color.Black;
                using (var fill = new SolidBrush(disk))
                    g.FillEllipse(fill, 0.5f, 0.5f, size - 1.5f, size - 1.5f);

                float em = size * 0.62f;
                float maxW = size * 0.74f;
                using (var probe = new Font("Segoe UI", em, FontStyle.Bold, GraphicsUnit.Pixel))
                {
                    SizeF measured = g.MeasureString(label, probe, 200, format);
                    if (measured.Width > maxW && measured.Width > 0)
                        em = em * (maxW / measured.Width);
                }
                format.Alignment = StringAlignment.Near;
                format.LineAlignment = StringAlignment.Near;
                format.Trimming = StringTrimming.None;
                format.FormatFlags = StringFormatFlags.NoWrap | StringFormatFlags.NoClip;
                using (var font = new Font("Segoe UI", em, FontStyle.Bold, GraphicsUnit.Pixel))
                using (var text = new GraphicsPath())
                using (var brush = new SolidBrush(Color.White))
                {
                    text.AddString(label, font.FontFamily, (int)FontStyle.Bold, em, new PointF(0, 0), format);
                    RectangleF ink = text.GetBounds();
                    if (ink.Width > 0 && ink.Height > 0)
                    {
                        using (var shift = new Matrix())
                        {
                            shift.Translate(size / 2f - (ink.X + ink.Width / 2f), size / 2f - (ink.Y + ink.Height / 2f));
                            text.Transform(shift);
                        }
                    }
                    g.FillPath(brush, text);
                }
                return IconFromBitmap(bmp);
            }
        }

        static int TrayIconSize()
        {
            int n = GetSystemMetrics(49);
            if (n < 16) n = 16;
            if (n > 64) n = 64;
            return n;
        }

        static GraphicsPath Rounded(Rectangle rect, int radius)
        {
            var path = new GraphicsPath();
            int d = Math.Max(2, radius * 2);
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        static Icon IconFromBitmap(Bitmap bmp)
        {
            IntPtr handle = bmp.GetHicon();
            try
            {
                using (Icon tmp = Icon.FromHandle(handle))
                    return (Icon)tmp.Clone();
            }
            finally
            {
                DestroyIcon(handle);
            }
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        static extern bool DestroyIcon(IntPtr handle);

        [DllImport("user32.dll")]
        static extern int GetSystemMetrics(int nIndex);

        void Consider(ScheduledMeeting hit, JoinSettings settings)
        {
            if (_state.IsOpened(hit.Key) || _state.IsDismissed(hit.Key)) return;
            DateTime now = DateTime.Now;
            JoinDecision decision = JoinPlan.Decide(
                now, hit.Start, hit.End, settings.GraceMinutes, settings.LatePrompt);
            if (decision == JoinDecision.AutoOpen)
            {
                OpenNow(hit);
                return;
            }
            if (decision == JoinDecision.Prompt)
            {
                if (IsSnoozed(hit.Key, now)) return;
                if (!_busy.Contains(hit.Key)) ShowPrompt(hit, settings);
                return;
            }
            if (_busy.Contains(hit.Key)) return;
            if (IsSnoozed(hit.Key, now)) return;
            if (JoinPlan.ShouldWarn(now, hit.Start, settings.WarnMinutes))
                ShowEarly(hit, settings);
        }

        bool IsSnoozed(string key, DateTime now)
        {
            DateTime until;
            if (!_snoozeUntil.TryGetValue(key, out until)) return false;
            if (now >= until)
            {
                _snoozeUntil.Remove(key);
                return false;
            }
            return true;
        }

        void ShowEarly(ScheduledMeeting hit, JoinSettings settings)
        {
            _busy.Add(hit.Key);
            try
            {
                var form = new EarlyAlertForm(hit.Subject, hit.Start, settings.PlaySound);
                _alerts[hit.Key] = form;
                form.StartReached += delegate
                {
                    OpenNow(hit);
                };
                form.FormClosed += delegate
                {
                    bool suppress = form.SuppressCloseAction;
                    bool open = form.OpenRequested;
                    bool skip = form.SkipRequested;
                    DateTime? snooze = form.SnoozeUntil;
                    _busy.Remove(hit.Key);
                    _alerts.Remove(hit.Key);
                    if (suppress) return;
                    if (open)
                    {
                        _snoozeUntil.Remove(hit.Key);
                        _state.MarkOpened(hit.Key);
                        if (!TelemostLauncher.TryOpen(hit.Url))
                        {
                            _state.ClearOpened(hit.Key);
                            NoteFailure(hit.Key, hit.Subject);
                        }
                    }
                    else if (skip)
                    {
                        _snoozeUntil.Remove(hit.Key);
                        _state.MarkDismissed(hit.Key);
                    }
                    else if (snooze.HasValue && snooze.Value > DateTime.Now)
                    {
                        _snoozeUntil[hit.Key] = snooze.Value;
                    }
                };
                form.Show();
            }
            catch (Exception ex)
            {
                _busy.Remove(hit.Key);
                _alerts.Remove(hit.Key);
                AddinLog.Error("Трей", ex);
            }
        }

        void ShowPrompt(ScheduledMeeting hit, JoinSettings settings)
        {
            _busy.Add(hit.Key);
            try
            {
                var form = new LateJoinForm(hit.Subject, hit.Start, hit.End);
                _late.Add(form);
                form.FormClosed += delegate
                {
                    _busy.Remove(hit.Key);
                    _late.Remove(form);
                    if (form.OpenRequested)
                    {
                        _state.MarkOpened(hit.Key);
                        if (!TelemostLauncher.TryOpen(hit.Url))
                        {
                            _state.ClearOpened(hit.Key);
                            NoteFailure(hit.Key, hit.Subject);
                        }
                    }
                    else if (form.SkipRequested)
                    {
                        _snoozeUntil.Remove(hit.Key);
                        _state.MarkDismissed(hit.Key);
                    }
                    else
                    {
                        DateTime? snooze = form.SnoozeUntil;
                        if (snooze.HasValue && snooze.Value > DateTime.Now)
                            _snoozeUntil[hit.Key] = snooze.Value;
                    }
                };
                if (settings.PlaySound && !AlarmSound.TryPlayBurst()) form.ShowSilenced();
                form.Show();
            }
            catch (Exception ex)
            {
                _busy.Remove(hit.Key);
                AddinLog.Error("Трей", ex);
            }
        }

        void OpenNow(ScheduledMeeting hit)
        {
            if (_state.IsOpened(hit.Key) || _state.IsDismissed(hit.Key)) return;
            _state.MarkOpened(hit.Key);
            if (!TelemostLauncher.TryOpen(hit.Url))
            {
                _state.ClearOpened(hit.Key);
                NoteFailure(hit.Key, hit.Subject);
            }
        }

        void NoteFailure(string key, string subject)
        {
            int n;
            _fails.TryGetValue(key, out n);
            n++;
            _fails[key] = n;
            AddinLog.Error("Не удалось открыть ссылку (" + n + "): " + subject, null);
            if (n >= 3) _state.MarkDismissed(key);
        }

        void CloseAlert(string key, bool suppress)
        {
            EarlyAlertForm form;
            if (!_alerts.TryGetValue(key, out form)) return;
            if (suppress) form.SuppressCloseAction = true;
            try { form.Close(); } catch { }
        }

        void CloseAlerts(bool suppress)
        {
            var keys = new string[_alerts.Count];
            _alerts.Keys.CopyTo(keys, 0);
            for (int i = 0; i < keys.Length; i++) CloseAlert(keys[i], suppress);
        }

        void CloseLate()
        {
            var forms = _late.ToArray();
            for (int i = 0; i < forms.Length; i++)
            {
                try { forms[i].Close(); } catch { }
            }
        }
    }
}
