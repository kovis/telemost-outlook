using System;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using TelemostJoin.Addin.Services;

namespace TelemostJoin.Addin.UI
{
    public sealed class SettingsForm : Form
    {
        const string PageUrl = "https://github.com/kovis/telemost-outlook";
        public bool PreviewRequested;
        readonly CheckBox _enabled;
        readonly CheckBox _sound;
        readonly CheckBox _late;
        readonly CheckBox _skipTentative;
        readonly CheckBox _tray;
        readonly NumericUpDown _grace;
        readonly NumericUpDown _warn;
        readonly PopupDpi _dpi;

        public SettingsForm()
            : this(true)
        {
        }

        /// <param name="canPreview">False in the tray: the preview needs the Outlook calendar.</param>
        public SettingsForm(bool canPreview)
        {
            Text = "Вовремя";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.None;
            Font = PopupDpi.Px(10f, FontStyle.Regular);
            ClientSize = new Size(460, 428);

            JoinSettings s = JoinSettings.Load();

            var lead = new Label();
            lead.Text = "За пару минут до начала окно встаёт поверх других программ. Ссылка открывается за 5 секунд до начала.";
            lead.AutoSize = false;
            lead.Location = new Point(16, 12);
            lead.Size = new Size(428, 52);

            _enabled = Check("Открывать Телемост при начале встречи", s.Enabled, 72);
            _sound = Check("Звук", s.PlaySound, 100);
            _late = Check("Спрашивать, если встреча уже идёт", s.LatePrompt, 128);
            _skipTentative = Check("Не уведомлять, если статус «Под вопросом»", s.SkipTentative, 156);
            _tray = Check("Показывать окно, даже когда Outlook закрыт", TrayLaunch.IsEnabled(), 184);

            var warnLabel = new Label();
            warnLabel.Text = "Предупреждать заранее";
            warnLabel.AutoSize = true;
            warnLabel.Location = new Point(16, 220);
            _warn = Number(JoinSettings.ClampWarn(s.WarnMinutes), 0, 5, 220);
            var warnMin = Unit(220);

            var graceLabel = new Label();
            graceLabel.Text = "Само открывать, если опоздание не больше";
            graceLabel.AutoSize = false;
            graceLabel.Location = new Point(16, 252);
            graceLabel.Size = new Size(300, 36);
            _grace = Number(JoinSettings.ClampGrace(s.GraceMinutes), 1, 15, 256);
            var graceMin = Unit(256);

            var version = new Label();
            version.Text = VersionText();
            version.AutoSize = true;
            version.ForeColor = Color.FromArgb(120, 124, 132);
            version.Font = PopupDpi.Px(9f, FontStyle.Regular);
            version.Location = new Point(16, 308);

            var page = new LinkLabel();
            page.Text = "github.com/kovis/telemost-outlook";
            page.AutoSize = true;
            page.Font = PopupDpi.Px(9f, FontStyle.Regular);
            page.LinkColor = Color.FromArgb(34, 120, 70);
            page.ActiveLinkColor = Color.FromArgb(24, 90, 52);
            page.Location = new Point(120, 308);
            page.LinkClicked += delegate
            {
                try
                {
                    Process.Start(new ProcessStartInfo { FileName = PageUrl, UseShellExecute = true });
                }
                catch { }
            };

            var updates = new LinkLabel();
            updates.Text = "Проверить обновления";
            updates.AutoSize = true;
            updates.Font = PopupDpi.Px(9f, FontStyle.Regular);
            updates.LinkColor = Color.FromArgb(34, 120, 70);
            updates.ActiveLinkColor = Color.FromArgb(24, 90, 52);
            updates.DisabledLinkColor = Color.FromArgb(120, 124, 132);
            updates.Location = new Point(16, 332);
            UpdateInfo found = null;
            updates.LinkClicked += delegate
            {
                if (found != null)
                {
                    new UpdateForm(found).Show();
                    return;
                }
                updates.Enabled = false;
                updates.Text = "Проверяю…";
                UpdateNotifier.CheckAsync(this, delegate(UpdateInfo info, Exception error)
                {
                    if (IsDisposed) return;
                    updates.Enabled = true;
                    if (error != null)
                    {
                        updates.Text = "Не удалось проверить, повторить";
                        return;
                    }
                    if (info == null)
                    {
                        updates.Text = "Установлена последняя версия";
                        updates.Enabled = false;
                        return;
                    }
                    found = info;
                    updates.Text = "Обновить до " + UpdateCheck.Show(info.Version);
                    new UpdateForm(info).Show();
                });
            };

            var preview = new Button();
            preview.Text = "Показать, как сработает";
            preview.Location = new Point(16, 372);
            preview.Size = new Size(188, 32);
            preview.Visible = canPreview;
            preview.Click += delegate
            {
                PreviewRequested = true;
                Close();
            };

            var ok = new Button();
            ok.Text = "Сохранить";
            ok.Location = new Point(248, 372);
            ok.Size = new Size(96, 32);
            ok.Click += delegate { SaveAndClose(); };

            var cancel = new Button();
            cancel.Text = "Отмена";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.Location = new Point(352, 372);
            cancel.Size = new Size(92, 32);
            cancel.Click += delegate { Close(); };

            AcceptButton = ok;
            CancelButton = cancel;
            Controls.Add(lead);
            Controls.Add(_enabled);
            Controls.Add(_sound);
            Controls.Add(_late);
            Controls.Add(_skipTentative);
            Controls.Add(_tray);
            Controls.Add(warnLabel);
            Controls.Add(_warn);
            Controls.Add(warnMin);
            Controls.Add(graceLabel);
            Controls.Add(_grace);
            Controls.Add(graceMin);
            Controls.Add(version);
            Controls.Add(page);
            Controls.Add(updates);
            Controls.Add(preview);
            Controls.Add(ok);
            Controls.Add(cancel);

            _dpi = new PopupDpi(this);
            _dpi.Apply(PopupDpi.FactorAt(Cursor.Position));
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

        CheckBox Check(string text, bool on, int y)
        {
            var box = new CheckBox();
            box.Text = text;
            box.Checked = on;
            box.AutoSize = true;
            box.Location = new Point(16, y);
            return box;
        }

        NumericUpDown Number(int value, int min, int max, int y)
        {
            var box = new NumericUpDown();
            box.Minimum = min;
            box.Maximum = max;
            box.Value = value;
            box.Location = new Point(328, y);
            box.Width = 56;
            return box;
        }

        static Label Unit(int y)
        {
            var label = new Label();
            label.Text = "мин.";
            label.AutoSize = true;
            label.Location = new Point(390, y + 2);
            return label;
        }

        static string VersionText()
        {
            try
            {
                FileVersionInfo info = FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location);
                string file = info.ProductVersion;
                if (string.IsNullOrEmpty(file)) file = info.FileVersion;
                if (!string.IsNullOrEmpty(file))
                {
                    string[] parts = file.Split('.');
                    if (parts.Length >= 3) return "Версия " + parts[0] + "." + parts[1] + "." + parts[2];
                    return "Версия " + file;
                }
            }
            catch { }
            return "Версия 1.2.7";
        }

        void SaveAndClose()
        {
            var s = new JoinSettings();
            s.Enabled = _enabled.Checked;
            s.PlaySound = _sound.Checked;
            s.LatePrompt = _late.Checked;
            s.SkipTentative = _skipTentative.Checked;
            s.GraceMinutes = (int)_grace.Value;
            s.WarnMinutes = (int)_warn.Value;
            s.Save();
            if (_tray.Checked && !TrayLaunch.ExeInstalled())
            {
                MessageBox.Show(
                    "Программа для уведомлений без Outlook ещё не установлена. Запустите установщик «Вовремя» ещё раз. Надстройка работает и без неё.",
                    "Вовремя", MessageBoxButtons.OK, MessageBoxIcon.Information);
                _tray.Checked = false;
            }
            TrayLaunch.SetEnabled(_tray.Checked);
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
