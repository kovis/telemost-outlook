using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TelemostJoin.Addin.UI
{
    /// <summary>
    /// Popups are laid out in 96-DPI units with pixel fonts, then scaled to the
    /// DPI the window really gets. Point fonts alone grow with Windows scaling
    /// while fixed bounds do not, which clips the text at 125–200%.
    /// </summary>
    sealed class PopupDpi
    {
        public const int WM_DPICHANGED = 0x02E0;

        readonly Form _form;
        readonly Size _client;
        readonly Font _formFont;
        readonly List<Entry> _entries = new List<Entry>();

        public float Factor { get; private set; }

        public PopupDpi(Form form)
        {
            _form = form;
            _client = form.ClientSize;
            _formFont = form.Font;
            Factor = 1f;
            foreach (Control c in form.Controls)
                _entries.Add(new Entry { Control = c, Bounds = c.Bounds, Font = c.Font });
        }

        public static Font Px(float points, FontStyle style)
        {
            return new Font("Segoe UI", points * 96f / 72f, style, GraphicsUnit.Pixel);
        }

        public int Scale(int value)
        {
            return (int)Math.Round(value * Factor);
        }

        public void Apply(float factor)
        {
            if (factor <= 0f) factor = 1f;
            Factor = factor;
            _form.SuspendLayout();
            _form.Font = ScaleFont(_formFont, factor);
            foreach (Entry e in _entries)
            {
                e.Control.Font = ScaleFont(e.Font, factor);
                e.Control.Bounds = new Rectangle(
                    Scale(e.Bounds.X), Scale(e.Bounds.Y),
                    Scale(e.Bounds.Width), Scale(e.Bounds.Height));
            }
            _form.ClientSize = new Size(Scale(_client.Width), Scale(_client.Height));
            _form.ResumeLayout(false);
            _form.Invalidate(true);
        }

        /// <summary>
        /// Bottom-right corner of the anchor's screen, above any meeting card already shown there,
        /// so two meetings at the same time do not cover each other.
        /// </summary>
        public void PlaceInCorner(Point anchor)
        {
            Rectangle wa = Screen.FromPoint(anchor).WorkingArea;
            int margin = Scale(20);
            int gap = Scale(10);
            int bottom = wa.Bottom - margin;
            foreach (Form other in Application.OpenForms)
            {
                if (other == _form || !other.Visible) continue;
                if (!(other is EarlyAlertForm) && !(other is LateJoinForm) && !(other is UpdateForm)) continue;
                if (!wa.IntersectsWith(other.Bounds)) continue;
                bottom = Math.Min(bottom, other.Top - gap);
            }
            int top = bottom - _form.Height;
            if (top < wa.Top) top = wa.Bottom - margin - _form.Height;
            _form.Location = new Point(wa.Right - _form.Width - margin, top);
        }

        /// <summary>Scale for a window that will appear at <paramref name="screenPoint"/>.</summary>
        public static float FactorAt(Point screenPoint)
        {
            int dpi = 0;
            try
            {
                int awareness = GetAwarenessFromDpiAwarenessContext(GetThreadDpiAwarenessContext());
                if (awareness == 0) return 1f;
                if (awareness == 2)
                {
                    IntPtr monitor = MonitorFromPoint(screenPoint, 2);
                    uint x, y;
                    if (GetDpiForMonitor(monitor, 0, out x, out y) == 0) dpi = (int)x;
                }
            }
            catch (EntryPointNotFoundException) { }
            catch (DllNotFoundException) { }
            if (dpi <= 0)
            {
                using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
                    dpi = (int)Math.Round(g.DpiX);
            }
            return dpi > 0 ? dpi / 96f : 1f;
        }

        /// <summary>Handles WM_DPICHANGED when the popup is dragged to a monitor with another scale.</summary>
        public void OnDpiChanged(ref Message m)
        {
            int dpi = (int)((long)m.WParam & 0xFFFF);
            if (dpi <= 0) return;
            Apply(dpi / 96f);
            var r = (RECT)Marshal.PtrToStructure(m.LParam, typeof(RECT));
            _form.Location = new Point(r.Left, r.Top);
        }

        static Font ScaleFont(Font logical, float factor)
        {
            return new Font(logical.FontFamily, logical.Size * factor, logical.Style, GraphicsUnit.Pixel);
        }

        sealed class Entry
        {
            public Control Control;
            public Rectangle Bounds;
            public Font Font;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("user32.dll")]
        static extern IntPtr GetThreadDpiAwarenessContext();

        [DllImport("user32.dll")]
        static extern int GetAwarenessFromDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll")]
        static extern IntPtr MonitorFromPoint(Point pt, uint flags);

        [DllImport("shcore.dll")]
        static extern int GetDpiForMonitor(IntPtr monitor, int dpiType, out uint dpiX, out uint dpiY);
    }
}
