using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace TafqeetOffice
{
    // نتيجة التفقيط مع البدائل الإملائية المحتملة (مائة/مائتان...) واحتمالاتها
    public class TafqeetVariant
    {
        public string Text;
        public double Probability;
    }

    public class TafqeetDetailedResult
    {
        public string Text = "";
        public List<TafqeetVariant> Variants = new List<TafqeetVariant>();
    }

    public class FloatingTafqeetPopup : Form
    {
        private const int WS_EX_TOPMOST = 0x00000008;
        private const int WM_NCLBUTTONDOWN = 0x00A1;
        private const int HTCAPTION = 0x0002;
        private const int HTLEFT = 10, HTRIGHT = 11, HTTOP = 12, HTTOPLEFT = 13,
                          HTTOPRIGHT = 14, HTBOTTOM = 15, HTBOTTOMLEFT = 16, HTBOTTOMRIGHT = 17;
        private const string RegKey = @"Software\TafqeetPro\FloatingPopup";

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();
        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

        public event Action<string> InsertAfterRequested;
        public event Action<string> ReplaceRequested;
        // نتيجة آخر إجراء إدراج/استبدال من المضيف: عند الفشل تبقى النافذة مفتوحة وتظهر الرسالة
        public bool ActionSucceeded { get; set; }
        public string ActionError { get; set; }
        // يُرفع عند الإخفاء اليدوي (✕ أو تصغير) ليعيد المضيف إظهار الزر العائم
        public event EventHandler PopupHidden;

        private Panel pnlHeader;
        private Label lblHeaderTitle;
        private Button btnWinClose, btnWinMin, btnWinMax;
        private Label lblAmountPreview;
        private TextBox txtAmount;
        private ComboBox cmbCurrency, cmbLang, cmbCase;
        private CheckBox chkAffix;
        private TextBox txtResult;
        private Label lblVariants;
        private Button btnCopy, btnInsertAfter, btnReplace;
        private Label lblFooter, lblGrip;
        private List<TafqeetVariant> _variants = new List<TafqeetVariant>();
        private bool _restoring;
        private bool _isMax;
        private Rectangle _normalBounds;
        private bool _syncingFloating;
        private CheckBox chkFloating;
        private Timer _debounce;
        private int _requestSeq;

        // مقابض التحجيم الثمانية (سحب من أي جهة/زاوية)
        private Panel[] _edges = new Panel[8];

        public FloatingTafqeetPopup()
        {
            InitializeComponent();
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WS_EX_TOPMOST;
                return cp;
            }
        }

        private void InitializeComponent()
        {
            // ملحوظة: لا RightToLeftLayout — النسخ السابق كان يعكس إحداثيات
            // الأزرار فيقصّ نص «إدراج بعد التحديد». التخطيط الآن يدوي LTR
            // وحقول النص وحدها RTL عند الكتابة العربية.
            // بلا إطار نظامي إطلاقاً: أزرار النافذة (✕/تصغير/تكبير) من رسمنا فقط
            // — سابقاً كان شريط النظام يضيف نسخة ثانية فبدت مكررة (خروج مرتين).
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = true;
            MinimizeBox = false;
            MaximizeBox = false;
            MinimumSize = new Size(560, 420);
            Text = "تفقيط سريع — Tafqeet Pro";
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Size = new Size(580, 440);
            RightToLeft = RightToLeft.No;
            BackColor = Color.FromArgb(24, 27, 34);
            DoubleBuffered = true;

            pnlHeader = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Color.FromArgb(34, 38, 48) };
            pnlHeader.MouseDown += Header_MouseDown;
            pnlHeader.MouseDoubleClick += (s, e) => ToggleMaximize();

            lblHeaderTitle = new Label
            {
                Text = "⚡ تفقيط TafqeetPro المالي",
                ForeColor = Color.FromArgb(240, 243, 250),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                AutoSize = true,
                Cursor = Cursors.SizeAll
            };
            lblHeaderTitle.MouseDown += Header_MouseDown;
            lblHeaderTitle.MouseDoubleClick += (s, e) => ToggleMaximize();
            pnlHeader.Controls.Add(lblHeaderTitle);

            btnWinClose = MakeWinButton("✕", 8);
            btnWinClose.Click += (s, e) => HideManually();
            btnWinMin = MakeWinButton("─", 42);
            btnWinMin.Click += (s, e) => WindowState = FormWindowState.Minimized;
            btnWinMax = MakeWinButton("☐", 76);
            btnWinMax.Click += (s, e) => ToggleMaximize();
            pnlHeader.Controls.Add(btnWinClose);
            pnlHeader.Controls.Add(btnWinMax);
            pnlHeader.Controls.Add(btnWinMin);

            Controls.Add(pnlHeader);

            lblAmountPreview = new Label
            {
                Text = "المبلغ بالأرقام:",
                ForeColor = Color.FromArgb(170, 180, 200),
                Font = new Font("Segoe UI", 8.5f),
                Location = new Point(16, 56),
                AutoSize = true
            };
            Controls.Add(lblAmountPreview);

            txtAmount = new TextBox
            {
                Location = new Point(16, 80),
                Size = new Size(540, 34),
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                BackColor = Color.FromArgb(18, 20, 26),
                ForeColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                RightToLeft = RightToLeft.Yes
            };
            txtAmount.TextChanged += (s, e) => RefreshTafqeet();
            Controls.Add(txtAmount);

            cmbCurrency = MakeCombo(16, 126, 120);
            cmbCurrency.Items.AddRange(new object[] { "IQD", "USD", "EUR", "SAR", "AED", "KWD", "EGP" });
            cmbCurrency.SelectedIndex = 0;
            Controls.Add(cmbCurrency);

            cmbLang = MakeCombo(144, 126, 120);
            cmbLang.Items.Add("العربية");
            cmbLang.Items.Add("English");
            cmbLang.SelectedIndex = 0;
            Controls.Add(cmbLang);

            cmbCase = MakeCombo(292, 126, 120);
            cmbCase.Items.AddRange(new object[] { "رفع", "نصب / جرّ" });
            cmbCase.SelectedIndex = 0;
            Controls.Add(cmbCase);

            // خانة تفعيل/إيقاف الزر العائم (محفوظة، وتزامَنها أيقونة درج النظام)
            chkFloating = new CheckBox
            {
                Text = "الزر العائم",
                Checked = true,
                ForeColor = Color.FromArgb(200, 210, 230),
                Font = new Font("Segoe UI", 8.5f),
                Size = new Size(115, 28),
                RightToLeft = RightToLeft.Yes
            };
            chkFloating.CheckedChanged += (s, e) =>
            {
                if (!_syncingFloating) AddinSettings.FloatingEnabled = chkFloating.Checked;
            };
            AddinSettings.FloatingEnabledChanged += delegate(bool v)
            {
                if (chkFloating.Checked != v)
                {
                    _syncingFloating = true;
                    chkFloating.Checked = v;
                    _syncingFloating = false;
                }
            };
            Controls.Add(chkFloating);
            chkFloating.Checked = AddinSettings.FloatingEnabled;

            chkAffix = new CheckBox
            {
                Text = "فقط لا غير",
                Checked = true,
                ForeColor = Color.FromArgb(200, 210, 230),
                Font = new Font("Segoe UI", 8.5f),
                Location = new Point(424, 128),
                Size = new Size(125, 28),
                RightToLeft = RightToLeft.Yes
            };
            chkAffix.CheckedChanged += (s, e) => RefreshTafqeet();
            Controls.Add(chkAffix);

            txtResult = new TextBox
            {
                Location = new Point(16, 168),
                Size = new Size(540, 140),
                Multiline = true,
                ReadOnly = true,
                Font = new Font("Segoe UI", 10f, FontStyle.Regular),
                BackColor = Color.FromArgb(18, 22, 30),
                ForeColor = Color.FromArgb(185, 205, 255),
                BorderStyle = BorderStyle.FixedSingle,
                ScrollBars = ScrollBars.Vertical,
                RightToLeft = RightToLeft.Yes
            };
            Controls.Add(txtResult);

            lblVariants = new Label
            {
                ForeColor = Color.FromArgb(150, 160, 190),
                Font = new Font("Segoe UI", 7.5f),
                Location = new Point(16, 314),
                Size = new Size(540, 18),
                TextAlign = ContentAlignment.MiddleLeft,
                Cursor = Cursors.Hand,
                AutoEllipsis = true
            };
            lblVariants.Click += (s, e) =>
            {
                if (_variants.Count > 0)
                {
                    txtResult.Text = _variants[0].Text;
                    lblVariants.Text = "تم تطبيق البديل الإملائي ✓";
                }
            };
            Controls.Add(lblVariants);

            btnCopy = MakeActionButton("نسخ", Color.FromArgb(50, 56, 70), 8.5f);
            btnCopy.Click += (s, e) =>
            {
                if (!string.IsNullOrEmpty(txtResult.Text))
                {
                    Clipboard.SetText(txtResult.Text);
                    btnCopy.Text = "تم النسخ ✓";
                    Timer t = new Timer { Interval = 1200 };
                    t.Tick += (st, et) => { btnCopy.Text = "نسخ"; t.Stop(); t.Dispose(); };
                    t.Start();
                }
            };
            Controls.Add(btnCopy);

            btnInsertAfter = MakeActionButton("إدراج بعد التحديد", Color.FromArgb(35, 135, 90), 9f);
            btnInsertAfter.Click += (s, e) =>
            {
                if (InsertAfterRequested != null && !string.IsNullOrEmpty(txtResult.Text))
                {
                    ActionSucceeded = true; ActionError = null;
                    InsertAfterRequested(txtResult.Text);
                    if (ActionSucceeded) Hide(); else ShowActionError();
                }
            };
            Controls.Add(btnInsertAfter);

            btnReplace = MakeActionButton("استبدال", Color.FromArgb(77, 92, 230), 8.5f);
            btnReplace.Click += (s, e) =>
            {
                if (ReplaceRequested != null && !string.IsNullOrEmpty(txtResult.Text))
                {
                    ActionSucceeded = true; ActionError = null;
                    ReplaceRequested(txtResult.Text);
                    if (ActionSucceeded) Hide(); else ShowActionError();
                }
            };
            Controls.Add(btnReplace);

            Label lblFooterLocal = new Label
            {
                Text = "يعمل محلياً عبر محرك TafqeetPro",
                ForeColor = Color.FromArgb(120, 130, 150),
                Font = new Font("Segoe UI", 7f),
                TextAlign = ContentAlignment.MiddleCenter
            };
            lblFooter = lblFooterLocal;
            Controls.Add(lblFooter);

            lblGrip = new Label
            {
                Text = "◢",
                ForeColor = Color.FromArgb(120, 130, 150),
                Font = new Font("Segoe UI", 9f),
                Size = new Size(18, 18),
                Cursor = Cursors.SizeNWSE,
                TextAlign = ContentAlignment.BottomRight
            };
            lblGrip.MouseDown += (s, e) => BeginWindowResize(HTBOTTOMRIGHT);
            Controls.Add(lblGrip);

            MakeResizeEdges();

            // تأخير قصير بعد الكتابة ثم حساب واحد (بدل طلب عند كل حرف)
            _debounce = new Timer { Interval = 250 };
            _debounce.Tick += (s, e) => { _debounce.Stop(); DoRefresh(); };

            Resize += (s, e) =>
            {
                LayoutControls();
                UpdateMaxButton();
                if (WindowState == FormWindowState.Minimized && PopupHidden != null)
                    PopupHidden(this, EventArgs.Empty);
            };
            Move += (s, e) => { if (!_restoring && WindowState == FormWindowState.Normal) SavePrefs(); };
            LayoutControls();
        }

        private Button MakeWinButton(string text, int x)
        {
            Button b = new Button
            {
                Text = text,
                Location = new Point(x, 9),
                Size = new Size(30, 28),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.Transparent,
                ForeColor = Color.FromArgb(200, 205, 220),
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Cursor = Cursors.Hand,
                UseMnemonic = false
            };
            b.FlatAppearance.BorderSize = 0;
            b.MouseEnter += (s, e) => b.BackColor = Color.FromArgb(60, 66, 82);
            b.MouseLeave += (s, e) => b.BackColor = Color.Transparent;
            return b;
        }

        private ComboBox MakeCombo(int x, int y, int w)
        {
            ComboBox c = new ComboBox
            {
                Location = new Point(x, y),
                Size = new Size(w, 30),
                DropDownStyle = ComboBoxStyle.DropDownList,
                BackColor = Color.FromArgb(34, 38, 48),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 8.5f)
            };
            c.SelectedIndexChanged += (s, e) => RefreshTafqeet();
            return c;
        }

        private Button MakeActionButton(string text, Color bg, float fontSize)
        {
            Button b = new Button
            {
                Text = text,
                Size = new Size(140, 40),
                BackColor = bg,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", fontSize, FontStyle.Bold),
                Cursor = Cursors.Hand,
                UseMnemonic = false,
                TextAlign = ContentAlignment.MiddleCenter,
                AutoSize = false
            };
            b.FlatAppearance.BorderSize = 0;
            return b;
        }

        private void MakeResizeEdges()
        {
            // 8 مقابض: N, S, W, E, NW, NE, SW, SE — تحجيم فعلي من أي جهة
            int[] codes = { HTTOP, HTBOTTOM, HTLEFT, HTRIGHT, HTTOPLEFT, HTTOPRIGHT, HTBOTTOMLEFT, HTBOTTOMRIGHT };
            Cursor[] cursors = { Cursors.SizeNS, Cursors.SizeNS, Cursors.SizeWE, Cursors.SizeWE,
                                 Cursors.SizeNWSE, Cursors.SizeNESW, Cursors.SizeNESW, Cursors.SizeNWSE };
            for (int i = 0; i < 8; i++)
            {
                Panel p = new Panel { BackColor = BackColor, Cursor = cursors[i] };
                int code = codes[i];
                p.MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) BeginWindowResize(code); };
                p.MouseUp += (s, e) => SavePrefs();
                _edges[i] = p;
                Controls.Add(p);
            }
        }

        private void LayoutControls()
        {
            if (ClientSize.Width < 40 || ClientSize.Height < 40) return;
            int w = ClientSize.Width, h = ClientSize.Height;
            const int m = 16; // هامش جانبي

            // أزرار النافذة جهة اليسار، والعنوان جهة اليمين (قراءة عربية)
            lblHeaderTitle.Location = new Point(Math.Max(112, w - lblHeaderTitle.Width - 12), 12);

            txtAmount.Location = new Point(m, 80);
            txtAmount.Width = w - 2 * m;

            // صف العملة/اللغة/الحالة/«فقط» — من اليمين لليسار بصرياً
            int avail = w - 2 * m;
            chkAffix.Location = new Point(w - m - 125, 128);
            cmbCase.Location = new Point(w - m - 125 - 8 - 120, 126);
            cmbLang.Location = new Point(w - m - 125 - 8 - 120 - 8 - 120, 126);
            cmbCurrency.Location = new Point(m, 126);
            cmbCurrency.Width = Math.Max(90, avail - 125 - 120 - 120 - 24);

            int buttonsY = h - 82;
            int variantsY = buttonsY - 24;
            txtResult.Location = new Point(m, 168);
            txtResult.Width = avail;
            txtResult.Height = Math.Max(70, variantsY - txtResult.Top - 6);

            lblVariants.Location = new Point(m, variantsY);
            lblVariants.Width = avail;

            // توزيع عادل: «إدراج بعد التحديد» أطول نص → أكبر حصة، حتى لا يُقصّ أبداً
            int inner = avail - 16; // فجوتان × 8
            int copyW = (int)(inner * 0.20);
            int insertW = (int)(inner * 0.48);
            int replaceW = inner - copyW - insertW;
            btnCopy.Location = new Point(m, buttonsY);
            btnCopy.Size = new Size(copyW, 40);
            btnInsertAfter.Location = new Point(m + copyW + 8, buttonsY);
            btnInsertAfter.Size = new Size(insertW, 40);
            btnReplace.Location = new Point(m + copyW + 8 + insertW + 8, buttonsY);
            btnReplace.Size = new Size(replaceW, 40);

            chkFloating.Location = new Point(m, h - 32);
            lblFooter.Location = new Point(m + 122, h - 32);
            lblFooter.Size = new Size(avail - 122, 20);
            lblGrip.Location = new Point(w - 20, h - 20);

            // مقابض الحواف (سمك 6)
            const int t = 6;
            _edges[0].SetBounds(0, 0, w, t);                 // N
            _edges[1].SetBounds(0, h - t, w, t);             // S
            _edges[2].SetBounds(0, 0, t, h);                 // W
            _edges[3].SetBounds(w - t, 0, t, h);             // E
            _edges[4].SetBounds(0, 0, t, t);                 // NW
            _edges[5].SetBounds(w - t, 0, t, t);             // NE
            _edges[6].SetBounds(0, h - t, t, t);             // SW
            _edges[7].SetBounds(w - t, h - t, t, t);         // SE
            pnlHeader.BringToFront();
            lblGrip.BringToFront();
            for (int i = 0; i < _edges.Length; i++) _edges[i].BringToFront();
            pnlHeader.SendToBack();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (Pen pen = new Pen(Color.FromArgb(88, 101, 242), 1.5f))
            {
                e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
            }
        }

        // --- السحب والتحجيم عبر رسائل النظام (موثوقة مهما كان موضع المؤشر) ---
        private void Header_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                ReleaseCapture();
                SendMessage(Handle, WM_NCLBUTTONDOWN, HTCAPTION, 0);
                SavePrefs();
            }
        }

        private void BeginWindowResize(int hitCode)
        {
            if (WindowState != FormWindowState.Normal) return;
            ReleaseCapture();
            SendMessage(Handle, WM_NCLBUTTONDOWN, hitCode, 0);
            SavePrefs();
        }

        // تكبير يدوي داخل منطقة العمل (الإطار بلا حدود نظامية فلا يغطي شريط المهام)
        private void ToggleMaximize()
        {
            if (!_isMax)
            {
                _normalBounds = Bounds;
                Bounds = Screen.FromPoint(Location).WorkingArea;
                _isMax = true;
            }
            else
            {
                Bounds = _normalBounds;
                _isMax = false;
                SavePrefs();
            }
            UpdateMaxButton();
        }

        private void UpdateMaxButton()
        {
            if (btnWinMax != null)
                btnWinMax.Text = _isMax ? "❐" : "☐";
        }

        private void HideManually()
        {
            Hide();
            if (PopupHidden != null) PopupHidden(this, EventArgs.Empty);
        }

        // Excel: لا زر عائم ولا خيار له في النافذة (الدخول من تبويب الشريط فقط)
        public void SetFloatingToggleVisible(bool v)
        {
            if (chkFloating != null) chkFloating.Visible = v;
        }

        // لاستدعاء من أيقونة الدرج عند تغيير الإعداد خارج النافذة
        public void SetFloatingEnabled(bool enabled)
        {
            if (chkFloating != null && chkFloating.Checked != enabled)
            {
                _syncingFloating = true;
                chkFloating.Checked = enabled;
                _syncingFloating = false;
            }
        }

        // --- حفظ/استعادة الموضع والحجم (الموضع الذي سحبت إليه الأداة) ---
        private void SavePrefs()
        {
            try
            {
                if (WindowState != FormWindowState.Normal || _restoring || _isMax) return;
                Microsoft.Win32.RegistryKey k = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(RegKey);
                if (k == null) return;
                k.SetValue("X", Location.X); k.SetValue("Y", Location.Y);
                k.SetValue("W", Width); k.SetValue("H", Height);
                k.Close();
            }
            catch { }
        }

        private bool TryRestorePrefs()
        {
            try
            {
                Microsoft.Win32.RegistryKey k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(RegKey);
                if (k == null) return false;
                int x = Convert.ToInt32(k.GetValue("X", -1));
                int y = Convert.ToInt32(k.GetValue("Y", -1));
                int w = Convert.ToInt32(k.GetValue("W", Width));
                int h = Convert.ToInt32(k.GetValue("H", Height));
                k.Close();
                if (x < -10000 || y < -10000) return false;
                Rectangle rect = new Rectangle(x, y, Math.Max(MinimumSize.Width, w), Math.Max(MinimumSize.Height, h));
                foreach (Screen s in Screen.AllScreens)
                    if (s.WorkingArea.IntersectsWith(rect)) { _restoring = true; Location = rect.Location; Size = rect.Size; _restoring = false; return true; }
                return false;
            }
            catch { return false; }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            SavePrefs();
            base.OnFormClosing(e);
        }

        private void ShowActionError()
        {
            lblVariants.ForeColor = Color.FromArgb(255, 110, 110);
            lblVariants.Text = string.IsNullOrEmpty(ActionError) ? "تعذّر تنفيذ الإجراء" : ActionError;
        }

        public void SetAmountAndShow(string amount, int screenX, int screenY)
        {
            txtAmount.Text = amount;
            if (!TryRestorePrefs())
            {
                Rectangle bounds = Screen.FromPoint(new Point(screenX, screenY)).WorkingArea;
                Location = new Point(Math.Max(bounds.Left, Math.Min(screenX, bounds.Right - Width)),
                    Math.Max(bounds.Top, Math.Min(screenY, bounds.Bottom - Height)));
            }
            DoRefresh();
            Show();
            if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
            txtAmount.Focus();
            txtAmount.SelectAll();
        }

        // جدولة مؤجلة: لا حساب فوري عند كل تغيير (يمنع التجميد أثناء الكتابة)
        private void RefreshTafqeet()
        {
            if (_debounce == null) { DoRefresh(); return; }
            _debounce.Stop();
            _debounce.Start();
        }

        // الحساب في خيط خلفي: واجهة Excel/Word (نفس الخيط الرئيسي) لا تتجمد أبداً،
        // وزر الإغلاق يعمل دائماً. النتائج القديمة تُهمل برقم تسلسلي.
        private void DoRefresh()
        {
            if (txtResult == null) return;
            string amount = txtAmount.Text.Trim();
            int seq = ++_requestSeq;
            if (string.IsNullOrEmpty(amount))
            {
                txtResult.Text = "";
                _variants.Clear();
                lblVariants.Text = "";
                return;
            }

            string curr = cmbCurrency.SelectedItem != null ? cmbCurrency.SelectedItem.ToString() : "IQD";
            string lang = cmbLang.SelectedIndex == 1 ? "en" : "ar";
            bool affix = chkAffix.Checked;
            string grammar = cmbCase.SelectedIndex == 1 ? "oblique" : "nominative";

            try
            {
                System.Threading.Tasks.Task<TafqeetDetailedResult>.Factory.StartNew(
                    delegate { return PythonBridgeClient.Instance.TafqeetDetailed(amount, curr, lang, affix, grammar); })
                    .ContinueWith(
                        delegate(System.Threading.Tasks.Task<TafqeetDetailedResult> t) { ApplyRefreshResult(seq, t); },
                        System.Threading.Tasks.TaskScheduler.FromCurrentSynchronizationContext());
            }
            catch
            {
                BeginInvoke((MethodInvoker)delegate { DoRefresh(); });
            }
        }

        private void ApplyRefreshResult(int seq, System.Threading.Tasks.Task<TafqeetDetailedResult> t)
        {
            if (IsDisposed || Disposing || seq != _requestSeq) return;
            lblVariants.ForeColor = Color.FromArgb(150, 160, 190);
            if (t.IsFaulted || t.Result == null)
            {
                txtResult.Text = "خطأ: تعذّر الاتصال بمحرك التفقيط";
                _variants.Clear();
                lblVariants.Text = "";
                return;
            }
            TafqeetDetailedResult res = t.Result;
            txtResult.Text = res.Text;
            _variants = res.Variants;
            if (_variants.Count > 0)
            {
                TafqeetVariant v = _variants[0];
                lblVariants.Text = "بديل إملائي محتمل (انقر للتطبيق): " + v.Text + "  (" + (int)Math.Round(v.Probability * 100) + "%)";
            }
            else lblVariants.Text = "";
        }
    }
}
