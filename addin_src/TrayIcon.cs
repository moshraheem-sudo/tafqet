using System;
using System.Drawing;
using System.Windows.Forms;

namespace TafqeetOffice
{
    // أيقونة درج النظام (بجانب الساعة): الطريق المضمون دائماً لفتح النافذة
    // أو إيقاف/إعادة تفعيل الزر العائم — حتى لو اختفى الزر أو النافذة.
    public class TrayIcon : IDisposable
    {
        private readonly NotifyIcon _notify;
        private readonly Func<bool> _getEnabled;
        private readonly Action<bool> _setEnabled;
        private readonly Action _openRequested;
        private ToolStripMenuItem _toggleItem;

        public TrayIcon(Action openRequested, Func<bool> getEnabled, Action<bool> setEnabled, bool showFloatingToggle = true)
        {
            _openRequested = openRequested;
            _getEnabled = getEnabled;
            _setEnabled = setEnabled;

            ContextMenuStrip menu = new ContextMenuStrip();
            ToolStripMenuItem openItem = new ToolStripMenuItem("فتح نافذة التفقيط");
            openItem.Click += (s, e) => { if (_openRequested != null) _openRequested(); };
            menu.Items.Add(openItem);

            if (showFloatingToggle)
            {
                _toggleItem = new ToolStripMenuItem("الزر العائم مفعّل");
                _toggleItem.Click += (s, e) => _setEnabled(!_getEnabled());
                menu.Items.Add(_toggleItem);

                menu.Opening += (s, e) =>
                {
                    if (_toggleItem == null) return;
                    _toggleItem.Checked = _getEnabled();
                    _toggleItem.Text = _getEnabled() ? "الزر العائم: يعمل" : "الزر العائم: متوقف (انقر للتفعيل)";
                };
            }

            _notify = new NotifyIcon();
            _notify.Text = "TafqeetPro — التفقيط (نقر مزدوج للفتح)";
            _notify.Icon = MakeIcon();
            _notify.ContextMenuStrip = menu;
            _notify.Visible = true;
            _notify.DoubleClick += (s, e) => { if (_openRequested != null) _openRequested(); };
        }

        private static Icon MakeIcon()
        {
            // أيقونة «ت» دائرية زرقاء مولّدة برمجياً (لا ملف خارجي مطلوب)
            Bitmap bmp = new Bitmap(32, 32);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using (Brush b = new SolidBrush(Color.FromArgb(59, 74, 220)))
                    g.FillEllipse(b, 1, 1, 30, 30);
                using (Font f = new Font("Segoe UI", 15f, FontStyle.Bold))
                using (Brush w = new SolidBrush(Color.White))
                {
                    StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                    g.DrawString("ت", f, w, new RectangleF(0, 0, 32, 32), sf);
                }
            }
            return Icon.FromHandle(bmp.GetHbitmap());
        }

        public void Dispose()
        {
            try { _notify.Visible = false; _notify.Dispose(); } catch { }
        }
    }
}
