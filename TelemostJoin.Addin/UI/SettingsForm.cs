using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using TelemostJoin.Addin.Services;

namespace TelemostJoin.Addin.UI
{
    public sealed class SettingsForm : Form
    {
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
            ClientSize = new Size(460, 360);

            JoinSettings s = JoinSettings.Load();

            var lead = new Label();
            lead.Text = "За пару минут до начала окно встаёт поверх других программ и повторяет звук. В момент начала открывается приложение Яндекс Телемост с этой ссылкой.";
            lead.AutoSize = false;
            lead.Location = new Point(16, 12);
            lead.Size = new Size(428, 52);

            _enabled = Check("Открывать Телемост при начале встречи", s.Enabled, 72);
            _sound = Check("Звук", s.PlaySound, 104);
            _late = Check("Спрашивать, если встреча уже идёт", s.LatePrompt, 136);

            var warnLabel = new Label();
            warnLabel.Text = "Предупреждать заранее";
            warnLabel.AutoSize = true;
            warnLabel.Location = new Point(16, 176);

            _warn = new NumericUpDown();
            _warn.Minimum = 0;
            _warn.Maximum = 5;
            _warn.Value = JoinSettings.ClampWarn(s.WarnMinutes);
            _warn.Location = new Point(360, 172);
            _warn.Width = 48;

            var warnMin = new Label();
            warnMin.Text = "мин.";
            warnMin.AutoSize = true;
            warnMin.Location = new Point(412, 176);

            var graceLabel = new Label();
            graceLabel.Text = "Само открывать, если с начала прошло не больше";
            graceLabel.AutoSize = true;
            graceLabel.Location = new Point(16, 212);

            _grace = new NumericUpDown();
            _grace.Minimum = 1;
            _grace.Maximum = 15;
            _grace.Value = JoinSettings.ClampGrace(s.GraceMinutes);
            _grace.Location = new Point(360, 208);
            _grace.Width = 48;

            var minLabel = new Label();
            minLabel.Text = "мин.";
            minLabel.AutoSize = true;
            minLabel.Location = new Point(412, 212);

            var log = new LinkLabel();
            log.Text = "Открыть журнал";
            log.AutoSize = true;
            log.Location = new Point(16, 252);
            log.LinkClicked += delegate
            {
                try { Process.Start(new ProcessStartInfo { FileName = AddinLog.PathFile, UseShellExecute = true }); }
                catch { }
            };

            var ok = new Button();
            ok.Text = "Сохранить";
            ok.Location = new Point(248, 316);
            ok.Size = new Size(96, 30);
            ok.Click += delegate { SaveAndClose(); };

            var cancel = new Button();
            cancel.Text = "Отмена";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.Location = new Point(352, 316);
            cancel.Size = new Size(92, 30);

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
            Controls.Add(minLabel);
            var preview = new Button();
            preview.Text = "Показать, как сработает";
            preview.Location = new Point(16, 278);
            preview.Size = new Size(220, 30);
            preview.Click += delegate
            {
                PreviewRequested = true;
                Close();
            };

            Controls.Add(log);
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

        void SaveAndClose()
        {
            var s = new JoinSettings();
            s.Enabled = _enabled.Checked;
            s.PlaySound = _sound.Checked;
            s.LatePrompt = _late.Checked;
            s.GraceMinutes = (int)_grace.Value;
            s.WarnMinutes = (int)_warn.Value;
            s.Save();
            AddinLog.Info("Настройки сохранены, автооткрытие " + (s.Enabled ? "включено" : "выключено"));
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
