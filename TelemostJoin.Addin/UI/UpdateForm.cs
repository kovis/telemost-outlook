using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using TelemostJoin.Addin.Services;

namespace TelemostJoin.Addin.UI
{
    /// <summary>
    /// «Доступна версия …» card. «Обновить» downloads the installer from GitHub and starts it;
    /// the installer itself waits until Outlook exits.
    /// </summary>
    public sealed class UpdateForm : Form
    {
        readonly UpdateInfo _info;
        readonly Label _hint;
        readonly Button _update;
        readonly Button _later;
        readonly Button _skip;
        readonly PopupDpi _dpi;
        bool _failed;

        static readonly Color Green = Color.FromArgb(34, 176, 90);

        public UpdateForm(UpdateInfo info)
        {
            _info = info;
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

            var eyebrow = new Label();
            eyebrow.Text = "Вовремя";
            eyebrow.Font = PopupDpi.Px(8f, FontStyle.Regular);
            eyebrow.ForeColor = Green;
            eyebrow.BackColor = Color.White;
            eyebrow.Location = new Point(16, 12);
            eyebrow.Size = new Size(280, 16);

            var title = new Label();
            title.Text = "Доступна версия " + UpdateCheck.Show(info.Version);
            title.Font = PopupDpi.Px(11f, FontStyle.Bold);
            title.BackColor = Color.White;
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
            close.Font = PopupDpi.Px(12f, FontStyle.Regular);
            close.Location = new Point(324, 8);
            close.Size = new Size(28, 28);
            close.Cursor = Cursors.Hand;
            close.Click += delegate { Close(); };

            _hint = new Label();
            _hint.Text = "Сейчас " + UpdateCheck.Show(UpdateCheck.Current) + ". " + InstallHint();
            _hint.Font = PopupDpi.Px(8.5f, FontStyle.Regular);
            _hint.ForeColor = Color.FromArgb(120, 124, 132);
            _hint.BackColor = Color.White;
            _hint.UseMnemonic = false;
            _hint.Location = new Point(16, 54);
            _hint.Size = new Size(328, 36);

            _update = Pill("Обновить", Green, Color.White, Green, 16, 108);
            _update.Click += delegate { OnUpdate(); };
            _later = Pill("Позже", Color.White, Color.FromArgb(28, 28, 28), Color.FromArgb(226, 228, 232), 132, 96);
            _later.Click += delegate { Close(); };
            _skip = Pill("Пропустить", Color.White, Color.FromArgb(120, 124, 132), Color.White, 236, 108);
            _skip.Click += delegate
            {
                UpdateCheck.Skip(_info);
                Close();
            };

            Controls.Add(eyebrow);
            Controls.Add(title);
            Controls.Add(close);
            Controls.Add(_hint);
            Controls.Add(_update);
            Controls.Add(_later);
            Controls.Add(_skip);

            Point anchor = Cursor.Position;
            _dpi = new PopupDpi(this);
            _dpi.Apply(PopupDpi.FactorAt(anchor));
            _dpi.PlaceInCorner(anchor);
        }

        static string InstallHint()
        {
            return OutlookRunning()
                ? "Установится, когда вы выйдете из Outlook."
                : "Установится сразу.";
        }

        static bool OutlookRunning()
        {
            try { return Process.GetProcessesByName("OUTLOOK").Length > 0; }
            catch { return false; }
        }

        void OnUpdate()
        {
            if (_failed)
            {
                OpenPage();
                Close();
                return;
            }
            _update.Enabled = false;
            _later.Enabled = false;
            _skip.Enabled = false;
            _hint.Text = "Скачиваю установщик " + UpdateCheck.Show(_info.Version) + "…";
            ThreadPool.QueueUserWorkItem(delegate
            {
                string path = null;
                Exception error = null;
                try { path = UpdateCheck.Download(_info); }
                catch (Exception ex) { error = ex; }
                try { BeginInvoke(new Action(delegate { OnDownloaded(path, error); })); }
                catch (InvalidOperationException) { }
            });
        }

        void OnDownloaded(string path, Exception error)
        {
            if (IsDisposed) return;
            if (error == null)
            {
                try
                {
                    UpdateCheck.RunInstaller(path);
                    Close();
                    return;
                }
                catch (Exception ex) { error = ex; }
            }
            AddinLog.Error("Обновление", error);
            _failed = true;
            _hint.Text = "Не удалось скачать: " + error.Message;
            _update.Text = "Страница";
            _update.Enabled = true;
            _later.Enabled = true;
        }

        void OpenPage()
        {
            try { Process.Start(new ProcessStartInfo { FileName = _info.PageUrl, UseShellExecute = true }); }
            catch { }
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
            using (var accent = new SolidBrush(Green))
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

        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("gdi32.dll")]
        static extern IntPtr CreateRoundRectRgn(int left, int top, int right, int bottom, int widthEllipse, int heightEllipse);

        [DllImport("user32.dll")]
        static extern int SetWindowRgn(IntPtr hWnd, IntPtr hRgn, bool redraw);
    }

    /// <summary>
    /// Checks GitHub in the background once a day and shows <see cref="UpdateForm"/> when a newer release exists.
    /// </summary>
    public sealed class UpdateNotifier : IDisposable
    {
        const int IdleMs = 60000;
        const int BusyMs = 2000;

        readonly System.Windows.Forms.Timer _timer;
        readonly Control _ui;
        readonly Func<bool> _quiet;
        volatile UpdateInfo _found;
        volatile bool _busy;
        DateTime _retryAfterUtc;
        UpdateForm _card;

        /// <param name="quiet">True while this process must not show the card (the tray defers to Outlook).</param>
        public UpdateNotifier(Func<bool> quiet)
        {
            _quiet = quiet;
            _ui = new Control();
            IntPtr handle = _ui.Handle;
            _timer = new System.Windows.Forms.Timer();
            _timer.Interval = IdleMs;
            _timer.Tick += OnTick;
        }

        public UpdateInfo Known { get; private set; }

        public void Start()
        {
            _timer.Start();
        }

        public void Dispose()
        {
            try { _timer.Stop(); _timer.Dispose(); } catch { }
            try { if (_card != null && !_card.IsDisposed) _card.Close(); } catch { }
            try { _ui.Dispose(); } catch { }
        }

        void OnTick(object sender, EventArgs e)
        {
            if (_quiet != null && _quiet()) return;
            UpdateInfo found = _found;
            if (found != null)
            {
                _found = null;
                _timer.Interval = IdleMs;
                Show(found);
                return;
            }
            if (_busy)
            {
                _timer.Interval = BusyMs;
                return;
            }
            _timer.Interval = IdleMs;
            if (DateTime.UtcNow < _retryAfterUtc || !UpdateCheck.Due()) return;
            _busy = true;
            _timer.Interval = BusyMs;
            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    UpdateInfo info = UpdateCheck.FetchNewer();
                    if (info != null && !UpdateCheck.IsSkipped(info)) _found = info;
                }
                catch (Exception ex)
                {
                    AddinLog.Error("Проверка обновлений", ex);
                    _retryAfterUtc = DateTime.UtcNow.AddHours(1);
                }
                finally
                {
                    _busy = false;
                }
            });
        }

        /// <summary>Manual check: always asks GitHub, ignores «Пропустить».</summary>
        public void CheckNow(Action<UpdateInfo, Exception> done)
        {
            CheckAsync(_ui, delegate(UpdateInfo info, Exception error)
            {
                if (info != null) Known = info;
                done(info, error);
            });
        }

        public void Show(UpdateInfo info)
        {
            if (info == null) return;
            Known = info;
            if (_card != null && !_card.IsDisposed) return;
            _card = new UpdateForm(info);
            _card.Show();
        }

        /// <summary>Asks GitHub on a worker thread and calls <paramref name="done"/> on the UI thread of <paramref name="ui"/>.</summary>
        public static void CheckAsync(Control ui, Action<UpdateInfo, Exception> done)
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                UpdateInfo info = null;
                Exception error = null;
                try { info = UpdateCheck.FetchNewer(); }
                catch (Exception ex)
                {
                    error = ex;
                    AddinLog.Error("Проверка обновлений", ex);
                }
                try { ui.BeginInvoke(new Action(delegate { done(info, error); })); }
                catch (InvalidOperationException) { }
            });
        }
    }
}
