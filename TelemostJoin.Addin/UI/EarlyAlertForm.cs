using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using TelemostJoin.Addin.Services;

namespace TelemostJoin.Addin.UI
{
    /// <summary>
    /// Countdown on top of other windows, from BetterReminders / NextUp:
    /// the Outlook reminder is easy to miss because it stays behind.
    /// Closing the window does not cancel the meeting.
    /// </summary>
    public sealed class EarlyAlertForm : Form
    {
        readonly DateTime _start;
        readonly bool _playSound;
        readonly Label _count;
        readonly Label _eyebrow;
        readonly Label _hint;
        readonly Button _snooze;
        readonly Timer _clock;
        readonly bool _customHint;
        readonly PopupDpi _dpi;
        bool _finalBurst;
        bool _startFired;
        bool _latePaint;
        public bool OpenRequested;
        public bool SkipRequested;
        public bool SuppressCloseAction;
        public DateTime? SnoozeUntil;

        public EarlyAlertForm(string subject, DateTime start, bool playSound)
            : this(subject, start, playSound, null)
        {
        }

        public EarlyAlertForm(string subject, DateTime start, bool playSound, string hintOverride)
        {
            _start = start;
            _playSound = playSound;
            Text = Trim(subject);
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            Font = PopupDpi.Px(9f, FontStyle.Regular);
            BackColor = Color.White;
            ForeColor = Color.FromArgb(28, 28, 28);
            DoubleBuffered = true;
            ClientSize = new Size(360, 132);
            Padding = new Padding(0);

            _eyebrow = new Label();
            _eyebrow.Text = "Вовремя на встречу";
            _eyebrow.Font = PopupDpi.Px(8f, FontStyle.Regular);
            _eyebrow.ForeColor = Green;
            _eyebrow.BackColor = Color.White;
            _eyebrow.AutoSize = false;
            _eyebrow.Location = new Point(16, 12);
            _eyebrow.Size = new Size(280, 16);

            var title = new Label();
            title.Text = Trim(subject);
            title.Font = PopupDpi.Px(11f, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(28, 28, 28);
            title.BackColor = Color.White;
            title.AutoSize = false;
            title.UseMnemonic = false;
            title.AutoEllipsis = true;
            title.Location = new Point(16, 28);
            title.Size = new Size(300, 22);

            var close = new Button();
            close.Text = "×";
            close.FlatStyle = FlatStyle.Flat;
            close.FlatAppearance.BorderSize = 0;
            close.FlatAppearance.MouseOverBackColor = Color.FromArgb(244, 245, 247);
            close.BackColor = Color.White;
            close.ForeColor = Color.FromArgb(140, 144, 152);
            close.Font = PopupDpi.Px(12f, FontStyle.Regular);
            close.Location = new Point(324, 8);
            close.Size = new Size(28, 28);
            close.Cursor = Cursors.Hand;
            close.Click += delegate { Close(); };

            _count = new Label();
            _count.Font = PopupDpi.Px(18f, FontStyle.Bold);
            _count.ForeColor = Color.FromArgb(28, 28, 28);
            _count.BackColor = Color.White;
            _count.AutoSize = false;
            _count.TextAlign = ContentAlignment.MiddleLeft;
            _count.Location = new Point(14, 52);
            _count.Size = new Size(78, 32);

            _customHint = !string.IsNullOrEmpty(hintOverride);
            _hint = new Label();
            _hint.Text = _customHint
                ? hintOverride
                : "Откроется за " + JoinPlan.LeadSeconds + " секунд до начала";
            _hint.Font = PopupDpi.Px(8.5f, FontStyle.Regular);
            _hint.ForeColor = Color.FromArgb(120, 124, 132);
            _hint.BackColor = Color.White;
            _hint.AutoSize = false;
            _hint.UseMnemonic = false;
            _hint.Location = new Point(96, 54);
            _hint.Size = new Size(248, 32);

            bool canSnooze = start.AddSeconds(-20) > DateTime.Now.AddSeconds(5);
            var open = Pill("Открыть", Green, Color.White, Green, 16, 108);
            open.Click += delegate { OpenRequested = true; Close(); };
            _snooze = Pill("За 20 с", Color.White, Color.FromArgb(28, 28, 28), Color.FromArgb(226, 228, 232), 132, 96);
            _snooze.Enabled = canSnooze;
            if (!canSnooze) _snooze.ForeColor = Color.FromArgb(180, 184, 190);
            _snooze.Click += delegate
            {
                if (_latePaint)
                {
                    Close();
                    return;
                }
                SnoozeUntil = _start.AddSeconds(-20);
                Close();
            };
            var skip = Pill("Пропустить", Color.White, Color.FromArgb(120, 124, 132), Color.White, 236, 108);
            skip.Click += delegate { SkipRequested = true; Close(); };

            AcceptButton = open;
            Controls.Add(_eyebrow);
            Controls.Add(title);
            Controls.Add(close);
            Controls.Add(_count);
            Controls.Add(_hint);
            Controls.Add(open);
            Controls.Add(_snooze);
            Controls.Add(skip);

            if (!string.IsNullOrEmpty(hintOverride) && hintOverride.Length > 48)
            {
                _hint.Height = 48;
                ClientSize = new Size(360, 148);
                open.Top += 16;
                _snooze.Top += 16;
                skip.Top += 16;
            }

            MouseDown += BeginDrag;
            _eyebrow.MouseDown += BeginDrag;
            title.MouseDown += BeginDrag;
            _count.MouseDown += BeginDrag;
            _hint.MouseDown += BeginDrag;

            Point anchor = Cursor.Position;
            _dpi = new PopupDpi(this);
            _dpi.Apply(PopupDpi.FactorAt(anchor));
            _dpi.PlaceInCorner(anchor);

            if ((_start - DateTime.Now).TotalSeconds <= 20) _finalBurst = true;
            TickCount(DateTime.Now);
            if (_playSound && !AlarmSound.TryPlayBurst()) ShowSilenced();
            _clock = new Timer();
            _clock.Interval = 1000;
            _clock.Tick += OnTick;
            _clock.Start();
            FormClosed += delegate { try { _clock.Stop(); _clock.Dispose(); } catch { } };
        }

        public event EventHandler StartReached;

        /// <summary>Tells why the card came without the alarm.</summary>
        public void ShowSilenced()
        {
            _eyebrow.Text = "Вовремя на встречу · без звука: идёт звонок";
        }

        static readonly Color Green = Color.FromArgb(34, 176, 90);
        static readonly Color LateRed = Color.FromArgb(214, 40, 40);

        protected override CreateParams CreateParams
        {
            get
            {
                const int CS_DROPSHADOW = 0x00020000;
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
                cp.ExStyle |= 0x00000008; // WS_EX_TOPMOST: the TopMost property would activate the window
                return cp;
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int round = 2;
                DwmSetWindowAttribute(Handle, 33, ref round, 4);
            }
            catch { }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (var pen = new Pen(Color.FromArgb(232, 234, 238)))
                e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
            using (var accent = new SolidBrush(_latePaint ? LateRed : Green))
                e.Graphics.FillRectangle(accent, 0, _dpi.Scale(14), _dpi.Scale(3), _dpi.Scale(28));
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == PopupDpi.WM_DPICHANGED && _dpi != null)
            {
                _dpi.OnDpiChanged(ref m);
                return;
            }
            base.WndProc(ref m);
        }

        Button Pill(string text, Color back, Color fore, Color border, int x, int width)
        {
            var button = new Button();
            button.Text = text;
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderSize = 1;
            button.FlatAppearance.BorderColor = border;
            button.FlatAppearance.MouseOverBackColor = back == Green
                ? Color.FromArgb(28, 156, 78)
                : Color.FromArgb(246, 247, 249);
            button.BackColor = back;
            button.ForeColor = fore;
            button.Font = PopupDpi.Px(8.5f, FontStyle.Regular);
            button.Location = new Point(x, 96);
            button.Size = new Size(width, 26);
            button.Cursor = Cursors.Hand;
            button.HandleCreated += delegate { RoundPill(button); };
            button.SizeChanged += delegate { if (button.IsHandleCreated) RoundPill(button); };
            return button;
        }

        static void RoundPill(Button button)
        {
            int radius = Math.Max(2, button.Height * 14 / 26);
            IntPtr region = CreateRoundRectRgn(0, 0, button.Width + 1, button.Height + 1, radius, radius);
            SetWindowRgn(button.Handle, region, true);
        }

        void BeginDrag(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            ReleaseCapture();
            SendMessage(Handle, 0xA1, 2, 0);
        }

        /// <summary>
        /// Stays on top without taking focus: a key typed into another window
        /// must not press «Открыть» (the AcceptButton) before the meeting.
        /// </summary>
        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Flash();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!_startFired && !OpenRequested && !SkipRequested && !SuppressCloseAction && !SnoozeUntil.HasValue)
                SnoozeUntil = JoinPlan.SnoozeWake(DateTime.Now, _start, 45, 20);
            base.OnFormClosing(e);
        }

        void OnTick(object sender, EventArgs e)
        {
            DateTime now = DateTime.Now;
            TickCount(now);
            if (now >= _start.AddSeconds(JoinPlan.LateHoldSeconds))
            {
                SuppressCloseAction = true;
                Close();
                return;
            }
            if (now >= JoinPlan.OpenAt(_start))
            {
                if (_startFired) return;
                _startFired = true;
                if (StartReached != null) StartReached(this, EventArgs.Empty);
                return;
            }
            if (!_finalBurst && (_start - now).TotalSeconds <= 20)
            {
                _finalBurst = true;
                Flash();
                if (_playSound && !AlarmSound.TryPlayBurst()) ShowSilenced();
            }
        }

        void TickCount(DateTime now)
        {
            TimeSpan until = _start - now;
            if (until > TimeSpan.Zero)
            {
                int mins = (int)until.TotalMinutes;
                _count.Text = mins.ToString("00") + ":" + until.Seconds.ToString("00");
                _count.ForeColor = until.TotalSeconds <= 20
                    ? Green
                    : Color.FromArgb(28, 28, 28);
                return;
            }
            TimeSpan late = now - _start;
            int lateMins = (int)late.TotalMinutes;
            _count.Text = lateMins.ToString("00") + ":" + late.Seconds.ToString("00");
            _count.ForeColor = LateRed;
            if (_latePaint) return;
            _latePaint = true;
            _snooze.Text = "Закрыть";
            _snooze.Enabled = true;
            _snooze.ForeColor = Color.FromArgb(28, 28, 28);
            if (!_customHint) _hint.Text = "Опоздание";
            Invalidate();
        }

        void Flash()
        {
            try
            {
                var info = new FLASHWINFO();
                info.cbSize = (uint)Marshal.SizeOf(typeof(FLASHWINFO));
                info.hwnd = Handle;
                info.dwFlags = 3 | 12; // FLASHW_ALL | FLASHW_TIMERNOFG
                info.uCount = 6;
                info.dwTimeout = 0;
                FlashWindowEx(ref info);
            }
            catch { }
        }

        static string Trim(string subject)
        {
            if (string.IsNullOrEmpty(subject)) return "(без темы)";
            subject = subject.Replace("\r", " ").Replace("\n", " ");
            if (subject.Length <= 80) return subject;
            return subject.Substring(0, 77) + "...";
        }

        [DllImport("user32.dll")]
        static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        static extern int SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("gdi32.dll")]
        static extern IntPtr CreateRoundRectRgn(int left, int top, int right, int bottom, int widthEllipse, int heightEllipse);

        [DllImport("user32.dll")]
        static extern int SetWindowRgn(IntPtr hWnd, IntPtr hRgn, bool redraw);

        [DllImport("user32.dll")]
        static extern bool FlashWindowEx(ref FLASHWINFO pwfi);

        [StructLayout(LayoutKind.Sequential)]
        struct FLASHWINFO
        {
            public uint cbSize;
            public IntPtr hwnd;
            public uint dwFlags;
            public uint uCount;
            public uint dwTimeout;
        }
    }
}
