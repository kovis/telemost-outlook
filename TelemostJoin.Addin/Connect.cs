using System;
using System.Drawing;
using System.IO;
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
        UpdateNotifier _updates;

        const string ExplorerRibbon =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
            "<ribbon><tabs>" +
            "<tab idMso=\"TabCalendar\">" +
            "<group id=\"grpTelemostCal\" label=\"Вовремя\">" +
            "<button id=\"btnSettingsCal\" label=\"Вовремя\" size=\"large\" " +
            "onAction=\"OnSettings\" getImage=\"GetButtonImage\" " +
            "screentip=\"Открывать Телемост при начале встречи\" " +
            "supertip=\"За 2 минуты окно поверх других программ. За 5 секунд до начала откроется Телемост и ещё 2 минуты окно показывает опоздание.\"/>" +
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
            try
            {
                _updates = new UpdateNotifier(null);
                _updates.Start();
            }
            catch (Exception ex)
            {
                AddinLog.Error("Обновления", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            AddinLog.Info("OnDisconnection " + removeMode);
            try
            {
                if (_watch != null) _watch.Dispose();
                if (_updates != null) _updates.Dispose();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnDisconnection", ex);
            }
            _watch = null;
            _updates = null;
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
            }
            catch (Exception ex)
            {
                AddinLog.Error("GetCustomUI", ex);
            }
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"></customUI>";
        }

        static object _ribbonImage;

        public object GetButtonImage(IRibbonControl control)
        {
            if (_ribbonImage != null) return _ribbonImage;
            try
            {
                using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("Vovremya.ico"))
                {
                    if (stream == null) return null;
                    using (Icon icon = new Icon(stream, 32, 32))
                    {
                        IntPtr copy = CopyIcon(icon.Handle);
                        var desc = new PICTDESC();
                        desc.cbSizeOfStruct = Marshal.SizeOf(typeof(PICTDESC));
                        desc.picType = 3;
                        desc.hicon = copy;
                        Guid iid = new Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB");
                        object picture;
                        OleCreatePictureIndirect(ref desc, ref iid, true, out picture);
                        _ribbonImage = picture;
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Значок ленты", ex);
            }
            return _ribbonImage;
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
                    + ". За 5 секунд до нуля откроется Телемост. «Пропустить» — не входить.";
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

        [DllImport("user32.dll", SetLastError = true)]
        static extern IntPtr CopyIcon(IntPtr hIcon);

        [DllImport("oleaut32.dll", PreserveSig = false)]
        static extern void OleCreatePictureIndirect(ref PICTDESC desc, ref Guid iid, bool own, [MarshalAs(UnmanagedType.IUnknown)] out object picture);

        [StructLayout(LayoutKind.Sequential)]
        struct PICTDESC
        {
            public int cbSizeOfStruct;
            public int picType;
            public IntPtr hicon;
            public int unused1;
            public int unused2;
        }
    }
}
