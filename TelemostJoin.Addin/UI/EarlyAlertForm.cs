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
        const int ReplaySeconds = 15;
        readonly DateTime _start;
        readonly bool _playSound;
        readonly Label _count;
        readonly Timer _clock;
        int _sinceSound;
        bool _finalBurst;
        bool _startFired;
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
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Font = new Font("Segoe UI", 9f);
            BackColor = Color.White;
            ForeColor = Color.FromArgb(28, 28, 28);
            DoubleBuffered = true;
            ClientSize = new Size(360, 132);
            Padding = new Padding(0);

            var eyebrow = new Label();
            eyebrow.Text = "Вовремя";
            eyebrow.Font = new Font("Segoe UI", 8f);
            eyebrow.ForeColor = Green;
            eyebrow.BackColor = Color.White;
            eyebrow.AutoSize = false;
            eyebrow.Location = new Point(16, 12);
            eyebrow.Size = new Size(280, 16);

            var title = new Label();
            title.Text = Trim(subject);
            title.Font = new Font("Segoe UI", 11f, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(28, 28, 28);
            title.BackColor = Color.White;
            title.AutoSize = false;
            title.UseMnemonic = false;
            title.Location = new Point(16, 28);
            title.Size = new Size(300, 22);

            var close = new Button();
            close.Text = "×";
            close.FlatStyle = FlatStyle.Flat;
            close.FlatAppearance.BorderSize = 0;
            close.FlatAppearance.MouseOverBackColor = Color.FromArgb(244, 245, 247);
            close.BackColor = Color.White;
            close.ForeColor = Color.FromArgb(140, 144, 152);
            close.Font = new Font("Segoe UI", 12f);
            close.Location = new Point(324, 8);
            close.Size = new Size(28, 28);
            close.Cursor = Cursors.Hand;
            close.Click += delegate { Close(); };

            _count = new Label();
            _count.Font = new Font("Segoe UI", 18f, FontStyle.Bold);
            _count.ForeColor = Color.FromArgb(28, 28, 28);
            _count.BackColor = Color.White;
            _count.AutoSize = false;
            _count.TextAlign = ContentAlignment.MiddleLeft;
            _count.Location = new Point(14, 52);
            _count.Size = new Size(78, 32);
            TickCount();

            var hint = new Label();
            hint.Text = string.IsNullOrEmpty(hintOverride)
                ? "Откроется само в " + start.ToString("t")
                : hintOverride;
            hint.Font = new Font("Segoe UI", 8.5f);
            hint.ForeColor = Color.FromArgb(120, 124, 132);
            hint.BackColor = Color.White;
            hint.AutoSize = false;
            hint.UseMnemonic = false;
            hint.Location = new Point(96, 54);
            hint.Size = new Size(248, 32);

            bool canSnooze = start.AddSeconds(-20) > DateTime.Now.AddSeconds(5);
            var open = Pill("Открыть", Green, Color.White, Green, 16, 108);
            open.Click += delegate { OpenRequested = true; Close(); };
            var snooze = Pill("Ещё 20 с", Color.White, Color.FromArgb(28, 28, 28), Color.FromArgb(226, 228, 232), 132, 96);
            snooze.Enabled = canSnooze;
            if (!canSnooze) snooze.ForeColor = Color.FromArgb(180, 184, 190);
            snooze.Click += delegate
            {
                SnoozeUntil = _start.AddSeconds(-20);
                Close();
            };
            var skip = Pill("Пропустить", Color.White, Color.FromArgb(120, 124, 132), Color.White, 236, 108);
            skip.Click += delegate { SkipRequested = true; Close(); };

            AcceptButton = open;
            Controls.Add(eyebrow);
            Controls.Add(title);
            Controls.Add(close);
            Controls.Add(_count);
            Controls.Add(hint);
            Controls.Add(open);
            Controls.Add(snooze);
            Controls.Add(skip);

            if (!string.IsNullOrEmpty(hintOverride) && hintOverride.Length > 48)
            {
                hint.Height = 48;
                ClientSize = new Size(360, 148);
                open.Top += 16;
                snooze.Top += 16;
                skip.Top += 16;
            }

            MouseDown += BeginDrag;
            eyebrow.MouseDown += BeginDrag;
            title.MouseDown += BeginDrag;
            _count.MouseDown += BeginDrag;
            hint.MouseDown += BeginDrag;

            Rectangle wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            Location = new Point(wa.Right - Width - 20, wa.Bottom - Height - 20);

            if (_playSound) AlarmSound.PlayBurst();
            _clock = new Timer();
            _clock.Interval = 1000;
            _clock.Tick += OnTick;
            _clock.Start();
            FormClosed += delegate { try { _clock.Stop(); _clock.Dispose(); } catch { } };
        }

        public event EventHandler StartReached;

        static readonly Color Green = Color.FromArgb(34, 176, 90);

        protected override CreateParams CreateParams
        {
            get
            {
                const int CS_DROPSHADOW = 0x00020000;
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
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
            using (var accent = new SolidBrush(Green))
                e.Graphics.FillRectangle(accent, 0, 14, 3, 28);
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
            button.Font = new Font("Segoe UI", 8.5f);
            button.Location = new Point(x, 96);
            button.Size = new Size(width, 26);
            button.Cursor = Cursors.Hand;
            button.HandleCreated += delegate
            {
                IntPtr region = CreateRoundRectRgn(0, 0, button.Width + 1, button.Height + 1, 14, 14);
                SetWindowRgn(button.Handle, region, true);
            };
            return button;
        }

        void BeginDrag(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            ReleaseCapture();
            SendMessage(Handle, 0xA1, 2, 0);
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            try
            {
                Activate();
                SetForegroundWindow(Handle);
                Flash();
            }
            catch { }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!OpenRequested && !SkipRequested && !SuppressCloseAction && !SnoozeUntil.HasValue)
                SnoozeUntil = JoinPlan.SnoozeWake(DateTime.Now, _start, 45, 20);
            base.OnFormClosing(e);
        }

        void OnTick(object sender, EventArgs e)
        {
            TickCount();
            _sinceSound++;
            DateTime now = DateTime.Now;
            if (now >= _start)
            {
                if (_startFired) return;
                _startFired = true;
                if (StartReached != null) StartReached(this, EventArgs.Empty);
                return;
            }
            double left = (_start - now).TotalSeconds;
            if (!_finalBurst && left <= 20)
            {
                _finalBurst = true;
                Burst();
            }
            else if (_sinceSound >= ReplaySeconds)
            {
                Burst();
            }
        }

        void Burst()
        {
            _sinceSound = 0;
            Flash();
            if (_playSound) AlarmSound.PlayBurst();
        }

        void TickCount()
        {
            TimeSpan left = _start - DateTime.Now;
            if (left < TimeSpan.Zero) left = TimeSpan.Zero;
            int mins = (int)left.TotalMinutes;
            _count.Text = mins.ToString("00") + ":" + left.Seconds.ToString("00");
            _count.ForeColor = left.TotalSeconds <= 20 && left.TotalSeconds > 0
                ? Green
                : Color.FromArgb(28, 28, 28);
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
        static extern bool SetForegroundWindow(IntPtr hWnd);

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
