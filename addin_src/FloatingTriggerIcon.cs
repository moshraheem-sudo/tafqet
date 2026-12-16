using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TafqeetOffice
{
    // الزر العائم «ت»: يظهر قرب الرقم المحدد فقط، ويختفي تلقائياً عند:
    //  - مغادرة نافذة Office (تطبيق آخر في المقدمة) — كان سابقاً يتجمد في الشاشة
    //  - مرور 12 ثانية دون استخدام (انتهاء صلاحية تلقائي)
    //  - النقر بالزر الأيمن عليه أو على علامة × عند تمرير المؤشر (إلغاء من المستخدم)
    // وهو قابل للسحب بالفأرة، ولا يسرق التركيز من Word/Excel أبداً (NOACTIVATE).
    public class FloatingTriggerIcon : Form
    {
        private const int WS_EX_NOACTIVATE = 0x08000000;
        private const int WS_EX_TOOLWINDOW = 0x00000080;
        private const int WS_EX_TOPMOST = 0x00000008;

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        public event EventHandler IconClicked;
        public event EventHandler Dismissed;

        private bool _isHovered;
        private bool _dragging;
        private bool _moved;
        private Point _dragOffset;
        private Point _dragStart;
        private Point _lastPoint = new Point(-1, -1);
        private Point _dismissedPoint = new Point(-1, -1);
        private bool _dismissed;
        private string _dismissedKey;
        private string _currentKey;
        private DateTime _dismissedAt = DateTime.MinValue;
        private DateTime _hideAt = DateTime.MaxValue;
        private readonly Timer _watcher;
        private readonly uint _ownPid;

        public FloatingTriggerIcon()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Size = new Size(40, 40);
            Cursor = Cursors.Hand;
            DoubleBuffered = true;

            GraphicsPath path = new GraphicsPath();
            path.AddEllipse(0, 0, Width, Height);
            Region = new Region(path);

            _ownPid = (uint)Process.GetCurrentProcess().Id;
            _watcher = new Timer { Interval = 300 };
            _watcher.Tick += WatcherTick;
            _watcher.Start();

            MouseEnter += (s, e) => { _isHovered = true; Invalidate(); };
            MouseLeave += (s, e) => { _isHovered = false; Invalidate(); };
            MouseDown += OnMouseDown;
            MouseMove += OnMouseMove;
            MouseUp += OnMouseUp;
        }

        private Rectangle BadgeRect
        {
            get { return new Rectangle(Width - 17, 1, 16, 16); } // علامة × للإلغاء عند التمرير
        }

        private void OnMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                Dismiss();
                return;
            }
            if (e.Button == MouseButtons.Left)
            {
                _dragging = true;
                _moved = false;
                _dragStart = Location;
                _dragOffset = new Point(Control.MousePosition.X - Location.X,
                                        Control.MousePosition.Y - Location.Y);
            }
        }

        private void OnMouseMove(object sender, MouseEventArgs e)
        {
            if (!_dragging) return;
            Point p = new Point(Control.MousePosition.X - _dragOffset.X,
                                Control.MousePosition.Y - _dragOffset.Y);
            if (Math.Abs(p.X - _dragStart.X) + Math.Abs(p.Y - _dragStart.Y) > 4) _moved = true;
            if (_moved)
            {
                Location = p;
                _lastPoint = p;
                Cursor = Cursors.SizeAll;
            }
        }

        private void OnMouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left || !_dragging) return;
            _dragging = false;
            Cursor = Cursors.Hand;
            RenewDeadline();
            if (_moved) return; // كان سحباً لا نقراً
            Point client = PointToClient(Cursor.Position);
            if (_isHovered && BadgeRect.Contains(client))
            {
                Dismiss();
                return;
            }
            if (IconClicked != null) IconClicked(this, EventArgs.Empty);
        }

        public void Dismiss()
        {
            _dismissed = true;
            _dismissedPoint = Location;
            _dismissedKey = _currentKey;
            _dismissedAt = DateTime.Now;
            Hide();
            if (Dismissed != null) Dismissed(this, EventArgs.Empty);
        }

        private void RenewDeadline()
        {
            _hideAt = DateTime.Now.AddSeconds(12);
        }

        private void WatcherTick(object sender, EventArgs e)
        {
            if (!Visible) return;
            // انتقل المستخدم لتطبيق آخر؟ الزر ينتمي لجلسة Office الحالية فقط
            IntPtr fg = GetForegroundWindow();
            uint pid;
            if (fg == IntPtr.Zero || GetWindowThreadProcessId(fg, out pid) == 0 || pid != _ownPid)
            {
                Hide();
                return;
            }
            if (!_isHovered && !_dragging && DateTime.Now >= _hideAt) Hide();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _watcher != null) { _watcher.Stop(); _watcher.Dispose(); }
            base.Dispose(disposing);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= (WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST);
                return cp;
            }
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color c1 = _isHovered ? Color.FromArgb(77, 92, 230) : Color.FromArgb(41, 53, 180);
            Color c2 = _isHovered ? Color.FromArgb(110, 121, 255) : Color.FromArgb(88, 101, 242);
            Rectangle rect = new Rectangle(1, 1, Width - 2, Height - 2);
            using (LinearGradientBrush brush = new LinearGradientBrush(rect, c1, c2, LinearGradientMode.ForwardDiagonal))
                g.FillEllipse(brush, rect);
            using (Pen pen = new Pen(Color.FromArgb(210, 255, 255, 255), 1.5f))
                g.DrawEllipse(pen, rect);

            // تاء واضحة وموسّطة (كانت تُقصّ سابقاً بحجم خط أكبر من الدائرة)
            using (Font f = new Font("Segoe UI", 16f, FontStyle.Bold))
            using (Brush b = new SolidBrush(Color.White))
            {
                StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                g.DrawString("ت", f, b, new RectangleF(1, 0, Width - 2, Height), sf);
            }

            if (_isHovered)
            {
                Rectangle badge = BadgeRect;
                RectangleF circle = new RectangleF(badge.X, badge.Y, badge.Width, badge.Width);
                using (Brush bb = new SolidBrush(Color.FromArgb(220, 53, 69)))
                    g.FillEllipse(bb, circle);
                using (Pen xp = new Pen(Color.White, 2f))
                {
                    g.DrawLine(xp, badge.X + 4, badge.Y + 4, badge.Right - 4, badge.Bottom - 4);
                    g.DrawLine(xp, badge.Right - 4, badge.Y + 4, badge.X + 4, badge.Bottom - 4);
                }
            }
        }

        public void ShowAt(int x, int y)
        {
            ShowAt(x, y, null);
        }

        // key: بصمة الموضع/القيمة (خلية+قيمتها في Excel). الكتم بعد × أو يمين-نقر
        // ينتهي فوراً عند: تغيّر القيمة (كتب رقماً جديداً)، أو انتقال بعيد، أو 20 ثانية.
        public void ShowAt(int x, int y, string key)
        {
            Point target = new Point(x, y);
            if (_dismissed)
            {
                double d = Math.Sqrt(Math.Pow(target.X - _dismissedPoint.X, 2) + Math.Pow(target.Y - _dismissedPoint.Y, 2));
                bool expired = (DateTime.Now - _dismissedAt).TotalSeconds > 20;
                bool newValue = key != null && _dismissedKey != null && key != _dismissedKey;
                bool noKeyYet = key != null && _dismissedKey == null;
                if (expired || newValue || noKeyYet || d >= 80) _dismissed = false;
                else return;
            }
            if (key != null) _currentKey = key;
            Location = target;
            _lastPoint = target;
            RenewDeadline();
            if (!Visible) Show();
        }

        // إرجاع الزر بعد إخفاء/تصغير نافذة التفقيط في آخر موضع ظهر فيه
        public void ShowLast()
        {
            if (_lastPoint.X >= 0 && !_dismissed) ShowAt(_lastPoint.X, _lastPoint.Y);
        }
    }
}
