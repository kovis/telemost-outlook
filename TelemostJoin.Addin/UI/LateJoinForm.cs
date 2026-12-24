using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TelemostJoin.Addin.UI
{
    public sealed class LateJoinForm : Form
    {
        readonly DateTime _start;
        readonly DateTime _end;
        readonly Label _count;
        readonly Label _eyebrow;
        readonly Timer _clock;
        readonly PopupDpi _dpi;
        public bool SkipRequested;
        public bool OpenRequested;
        public DateTime? SnoozeUntil;

        static readonly Color Green = Color.FromArgb(34, 176, 90);
        static readonly Color LateRed = Color.FromArgb(214, 40, 40);

        public LateJoinForm(string subject, DateTime start, DateTime end)
        {
            _start = start;
            _end = end;
            Text = "Вовремя";
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            Font = PopupDpi.Px(9f, FontStyle.Regular);
            BackColor = Color.White;
            ForeColor = Color.FromArgb(28, 28, 28);
            DoubleBuffered = true;
            ClientSize = new Size(360, 132);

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
            _count.ForeColor = LateRed;
            _count.BackColor = Color.White;
            _count.AutoSize = false;
            _count.TextAlign = ContentAlignment.MiddleLeft;
            _count.Location = new Point(14, 52);
            _count.Size = new Size(78, 32);

            var hint = new Label();
            hint.Text = "Встреча уже идёт, " + start.ToString("t") + "–" + end.ToString("t");
            hint.Font = PopupDpi.Px(8.5f, FontStyle.Regular);
            hint.ForeColor = Color.FromArgb(120, 124, 132);
            hint.BackColor = Color.White;
            hint.AutoSize = false;
            hint.UseMnemonic = false;
            hint.Location = new Point(96, 54);
            hint.Size = new Size(248, 32);

            var open = Pill("Открыть", Green, Color.White, Green, 16, 100);
            open.Click += delegate { OpenRequested = true; Close(); };
            var later = Pill("Не сейчас", Color.White, Color.FromArgb(28, 28, 28), Color.FromArgb(226, 228, 232), 124, 108);
            later.Click += delegate
            {
                SnoozeUntil = DateTime.Now.AddMinutes(5);
                Close();
            };
            var skip = Pill("Пропустить", Color.White, Color.FromArgb(120, 124, 132), Color.White, 240, 104);
            skip.Click += delegate { SkipRequested = true; Close(); };

            AcceptButton = open;
            CancelButton = later;
            Controls.Add(_eyebrow);
            Controls.Add(title);
            Controls.Add(close);
            Controls.Add(_count);
            Controls.Add(hint);
            Controls.Add(open);
            Controls.Add(later);
            Controls.Add(skip);

            MouseDown += BeginDrag;
            _eyebrow.MouseDown += BeginDrag;
            title.MouseDown += BeginDrag;
            _count.MouseDown += BeginDrag;
            hint.MouseDown += BeginDrag;

            Point anchor = Cursor.Position;
            _dpi = new PopupDpi(this);
            _dpi.Apply(PopupDpi.FactorAt(anchor));
            _dpi.PlaceInCorner(anchor);

            Tick();
            _clock = new Timer();
            _clock.Interval = 1000;
            _clock.Tick += delegate
            {
                if (DateTime.Now >= _end)
                {
                    Close();
                    return;
                }
                Tick();
            };
            _clock.Start();
            FormClosed += delegate { try { _clock.Stop(); _clock.Dispose(); } catch { } };
        }

        /// <summary>Tells why the card came without the alarm.</summary>
        public void ShowSilenced()
        {
            _eyebrow.Text = "Вовремя на встречу · без звука: идёт звонок";
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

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
            using (var accent = new SolidBrush(LateRed))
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

        void Tick()
        {
            TimeSpan late = DateTime.Now - _start;
            if (late < TimeSpan.Zero) late = TimeSpan.Zero;
            int mins = (int)late.TotalMinutes;
            _count.Text = mins.ToString("00") + ":" + late.Seconds.ToString("00");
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
    }
}
