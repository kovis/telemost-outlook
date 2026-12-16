using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using TelemostJoin.Addin.Services;
using TelemostJoin.Addin.UI;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace TelemostJoin.Addin
{
    // AutoDual: ribbon onAction is late-bound through IDispatch.
    [ComVisible(true)]
    [Guid("e4a91c27-8b36-4f5d-a1e0-6c9d2b7f4835")]
    [ProgId("TelemostJoin.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        Outlook.Application _app;
        CalendarWatch _watch;

        const string ExplorerRibbon =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
            "<ribbon><tabs>" +
            "<tab idMso=\"TabMail\">" +
            "<group id=\"grpTelemostMail\" label=\"Вовремя\">" +
            "<button id=\"btnSettingsMail\" label=\"Автооткрытие\" size=\"large\" " +
            "onAction=\"OnSettings\" imageMso=\"CalendarToolToday\" " +
            "screentip=\"Открывать Телемост при начале встречи\" " +
            "supertip=\"За 2 минуты окно поверх других программ и звук. В момент начала откроется приложение Телемост\"/>" +
            "</group></tab>" +
            "<tab idMso=\"TabCalendar\">" +
            "<group id=\"grpTelemostCal\" label=\"Вовремя\">" +
            "<button id=\"btnSettingsCal\" label=\"Автооткрытие\" size=\"large\" " +
            "onAction=\"OnSettings\" imageMso=\"CalendarToolToday\" " +
            "screentip=\"Открывать Телемост при начале встречи\" " +
            "supertip=\"За 2 минуты окно поверх других программ и звук. В момент начала откроется приложение Телемост\"/>" +
            "</group></tab>" +
            "</tabs></ribbon></customUI>";

        const string AppointmentRibbon =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
            "<ribbon><tabs>" +
            "<tab idMso=\"TabAppointment\">" +
            "<group id=\"grpTelemostAppt\" label=\"Вовремя\">" +
            "<button id=\"btnSettingsAppt\" label=\"Автооткрытие\" size=\"large\" imageMso=\"CalendarToolToday\" " +
            "onAction=\"OnSettings\" " +
            "screentip=\"Открывать Телемост при начале встречи\"/>" +
            "</group></tab>" +
            "</tabs></ribbon></customUI>";

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                AddinLog.Info("OnConnection mode=" + connectMode + " asm=" + Assembly.GetExecutingAssembly().Location);
                _app = (Outlook.Application)application;
                _watch = new CalendarWatch(_app);
                _watch.Start();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnConnection", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            AddinLog.Info("OnDisconnection " + removeMode);
            try
            {
                if (_watch != null) _watch.Dispose();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnDisconnection", ex);
            }
            _watch = null;
            _app = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonID)
        {
            try
            {
                AddinLog.Info("GetCustomUI " + ribbonID);
                if (ribbonID == "Microsoft.Outlook.Explorer") return ExplorerRibbon;
                if (ribbonID == "Microsoft.Outlook.Appointment") return AppointmentRibbon;
            }
            catch (Exception ex)
            {
                AddinLog.Error("GetCustomUI", ex);
            }
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"></customUI>";
        }

        public void OnSettings(IRibbonControl control)
        {
            try
            {
                bool preview = false;
                using (var form = new SettingsForm())
                {
                    form.ShowDialog();
                    preview = form.PreviewRequested;
                }
                if (preview) RunPreview();
            }
            catch (Exception ex)
            {
                AddinLog.Error("Настройки", ex);
                MessageBox.Show("Не удалось открыть настройки Телемоста." + Environment.NewLine + ex.Message,
                    "Вовремя", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void OnPreview(IRibbonControl control)
        {
            RunPreview();
        }

        void RunPreview()
        {
            try
            {
                if (_watch == null)
                {
                    MessageBox.Show("Надстройка ещё не следит за календарём.", "Вовремя",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                string subject;
                string url;
                DateTime when;
                if (!_watch.TryPeekNext(out subject, out url, out when))
                {
                    MessageBox.Show("В календаре нет ближайшей встречи со ссылкой Телемоста.", "Вовремя",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                JoinSettings settings = JoinSettings.Load();
                DateTime demoAt = DateTime.Now.AddSeconds(8);
                string hint = "Проверка. Настоящее начало " + when.ToString("g")
                    + ". По нулю откроется Телемост. «Пропустить» — не входить.";
                var form = new EarlyAlertForm(
                    string.IsNullOrEmpty(subject) ? "(без темы)" : subject,
                    demoAt, settings.PlaySound, hint);
                bool opened = false;
                form.StartReached += delegate
                {
                    if (opened) return;
                    opened = true;
                    form.SuppressCloseAction = true;
                    TelemostLauncher.TryOpen(url);
                    AddinLog.Info("Проверка: открыт Телемост, «" + subject + "»");
                    try { form.Close(); } catch { }
                };
                form.FormClosed += delegate
                {
                    bool suppress = form.SuppressCloseAction;
                    bool openNow = form.OpenRequested;
                    if (suppress || opened || !openNow) return;
                    opened = true;
                    TelemostLauncher.TryOpen(url);
                    AddinLog.Info("Проверка: открыт Телемост сразу, «" + subject + "»");
                };
                form.Show();
                AddinLog.Info("Проверка предупреждения: " + subject + " " + when.ToString("g"));
            }
            catch (Exception ex)
            {
                AddinLog.Error("Проверка", ex);
                MessageBox.Show("Не удалось показать проверку." + Environment.NewLine + ex.Message,
                    "Вовремя", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
