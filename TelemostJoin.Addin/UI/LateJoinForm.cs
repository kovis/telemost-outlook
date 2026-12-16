using System;
using System.Drawing;
using System.Windows.Forms;

namespace TelemostJoin.Addin.UI
{
    public sealed class LateJoinForm : Form
    {
        readonly DateTime _end;
        readonly Timer _clock;
        public bool UserDismissed;
        public bool OpenRequested;

        public LateJoinForm(string subject, DateTime start, DateTime end)
        {
            _end = end;
            Text = "Вовремя";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Font = new Font("Segoe UI", 10f);
            ClientSize = new Size(420, 148);

            var title = new Label();
            title.Text = Trim(subject);
            title.Font = new Font(Font, FontStyle.Bold);
            title.AutoSize = false;
            title.UseMnemonic = false;
            title.Location = new Point(16, 14);
            title.Size = new Size(388, 44);

            var info = new Label();
            info.Text = "Встреча уже идёт, " + start.ToString("t") + "–" + end.ToString("t") + ".";
            info.AutoSize = true;
            info.UseMnemonic = false;
            info.Location = new Point(16, 62);

            var open = new Button();
            open.Text = "Открыть";
            open.Location = new Point(196, 100);
            open.Size = new Size(100, 30);
            open.Click += delegate { OpenRequested = true; Close(); };

            var dismiss = new Button();
            dismiss.Text = "Не сейчас";
            dismiss.Location = new Point(304, 100);
            dismiss.Size = new Size(100, 30);
            dismiss.Click += delegate { UserDismissed = true; Close(); };

            AcceptButton = open;
            CancelButton = dismiss;
            Controls.Add(title);
            Controls.Add(info);
            Controls.Add(open);
            Controls.Add(dismiss);

            Rectangle wa = Screen.FromPoint(Cursor.Position).WorkingArea;
            Location = new Point(wa.Right - Width - 16, wa.Bottom - Height - 16);

            _clock = new Timer();
            _clock.Interval = 10000;
            _clock.Tick += delegate
            {
                if (DateTime.Now >= _end) Close();
            };
            _clock.Start();
            FormClosed += delegate
            {
                try { _clock.Stop(); _clock.Dispose(); } catch { }
            };
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        static string Trim(string subject)
        {
            if (string.IsNullOrEmpty(subject)) return "(без темы)";
            subject = subject.Replace("\r", " ").Replace("\n", " ");
            if (subject.Length <= 90) return subject;
            return subject.Substring(0, 87) + "...";
        }
    }
}
