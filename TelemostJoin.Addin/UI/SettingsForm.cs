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
        readonly NumericUpDown _grace;
        readonly NumericUpDown _warn;

        public SettingsForm()
        {
            Text = "Вовремя";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 10f);
            ClientSize = new Size(460, 348);

            JoinSettings s = JoinSettings.Load();

            var lead = new Label();
            lead.Text = "За пару минут до начала окно встаёт поверх других программ и повторяет звук. В момент начала открывается приложение Яндекс Телемост с этой ссылкой.";
            lead.AutoSize = false;
            lead.Location = new Point(16, 12);
            lead.Size = new Size(428, 52);

            _enabled = Check("Открывать Телемост при начале встречи", s.Enabled, 72);
            _sound = Check("Звук", s.PlaySound, 100);
            _late = Check("Спрашивать, если встреча уже идёт", s.LatePrompt, 128);

            var warnLabel = new Label();
            warnLabel.Text = "Предупреждать заранее";
            warnLabel.AutoSize = true;
            warnLabel.Location = new Point(16, 168);
            _warn = Number(JoinSettings.ClampWarn(s.WarnMinutes), 0, 5, 168);
            var warnMin = Unit(168);

            var graceLabel = new Label();
            graceLabel.Text = "Само открывать, если с начала прошло не больше";
            graceLabel.AutoSize = false;
            graceLabel.Location = new Point(16, 200);
            graceLabel.Size = new Size(300, 36);
            _grace = Number(JoinSettings.ClampGrace(s.GraceMinutes), 1, 15, 204);
            var graceMin = Unit(204);

            var version = new Label();
            version.Text = VersionText();
            version.AutoSize = true;
            version.ForeColor = Color.FromArgb(120, 124, 132);
            version.Font = new Font("Segoe UI", 9f);
            version.Location = new Point(16, 252);

            var page = new LinkLabel();
            page.Text = "github.com/kovis/telemost-outlook";
            page.AutoSize = true;
            page.Font = new Font("Segoe UI", 9f);
            page.LinkColor = Color.FromArgb(34, 120, 70);
            page.ActiveLinkColor = Color.FromArgb(24, 90, 52);
            page.Location = new Point(120, 252);
            page.LinkClicked += delegate
            {
                try
                {
                    Process.Start(new ProcessStartInfo { FileName = PageUrl, UseShellExecute = true });
                }
                catch { }
            };

            var preview = new Button();
            preview.Text = "Показать, как сработает";
            preview.Location = new Point(16, 292);
            preview.Size = new Size(188, 32);
            preview.Click += delegate
            {
                PreviewRequested = true;
                Close();
            };

            var ok = new Button();
            ok.Text = "Сохранить";
            ok.Location = new Point(248, 292);
            ok.Size = new Size(96, 32);
            ok.Click += delegate { SaveAndClose(); };

            var cancel = new Button();
            cancel.Text = "Отмена";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.Location = new Point(352, 292);
            cancel.Size = new Size(92, 32);

            AcceptButton = ok;
            CancelButton = cancel;
            Controls.Add(lead);
            Controls.Add(_enabled);
            Controls.Add(_sound);
            Controls.Add(_late);
            Controls.Add(warnLabel);
            Controls.Add(_warn);
            Controls.Add(warnMin);
            Controls.Add(graceLabel);
            Controls.Add(_grace);
            Controls.Add(graceMin);
            Controls.Add(version);
            Controls.Add(page);
            Controls.Add(preview);
            Controls.Add(ok);
            Controls.Add(cancel);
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
                Version version = Assembly.GetExecutingAssembly().GetName().Version;
                if (version != null) return "Версия " + version.ToString(3);
            }
            catch { }
            return "Версия 1.0.0";
        }

        void SaveAndClose()
        {
            var s = new JoinSettings();
            s.Enabled = _enabled.Checked;
            s.PlaySound = _sound.Checked;
            s.LatePrompt = _late.Checked;
            s.GraceMinutes = (int)_grace.Value;
            s.WarnMinutes = (int)_warn.Value;
            s.Save();
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
