using System;
using System.Runtime.InteropServices;
using Extensibility;
using Excel = Microsoft.Office.Interop.Excel;

namespace TafqeetOffice
{
    [Guid("89CB4012-7F32-4821-A954-4E38129C2B54")]
    [ProgId("TafqeetPro.ExcelAddin")]
    [ComVisible(true)]
    public class ExcelAddin : IDTExtensibility2, Microsoft.Office.Core.IRibbonExtensibility
    {
        private Excel.Application _excelApp;
        private FloatingTriggerIcon _triggerIcon;
        private FloatingTafqeetPopup _popup;
        private TrayIcon _tray;
        private string _lastNumericText;
        private Excel.Range _selectedCell;
        private Excel.Worksheet _targetSheet;
        private string _targetAddress;
        private DateTime _lastChangeShownAt = DateTime.MinValue;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                Logger.Log("ExcelAddin.OnConnection started");
                _excelApp = (Excel.Application)Application;

                // Wire SheetSelectionChange event
                _excelApp.SheetSelectionChange += ExcelApp_SheetSelectionChange;
                // SheetChange: يظهر الزر بعد كتابة الرقم مباشرة (حتى لو انتقل التحديد لخلية فارغة عند Enter)
                _excelApp.SheetChange += ExcelApp_SheetChange;

                // Excel: الزر العائم مُلغى نهائياً — الدخول من تبويب TafqeetPro في الشريط أو أيقونة الدرج.
                // _triggerIcon يبقى null؛ كل الاستخدامات محمية بـ != null وتتبُّع الخلية المحددة مستمر لزر الشريط.
                _popup = new FloatingTafqeetPopup();
                _popup.SetFloatingToggleVisible(false);
                _popup.InsertAfterRequested += Popup_InsertAdjacentRequested;
                _popup.ReplaceRequested += Popup_ReplaceRequested;
                _popup.PopupHidden += (s, e) =>
                {
                    if (AddinSettings.FloatingEnabled && _triggerIcon != null) _triggerIcon.ShowLast();
                };
                _tray = new TrayIcon(OpenPopupAtCursor,
                    () => AddinSettings.FloatingEnabled,
                    v => { AddinSettings.FloatingEnabled = v; if (!v && _triggerIcon != null) _triggerIcon.Hide(); },
                    false);

                Logger.Log("ExcelAddin initialized successfully");
            }
            catch (Exception ex)
            {
                Logger.LogError("ExcelAddin.OnConnection", ex);
            }
        }

        private void ExcelApp_SheetSelectionChange(object Sh, Excel.Range Target)
        {
            try
            {
                Logger.Log("ExcelApp_SheetSelectionChange triggered: " + (Target != null && Target.Value2 != null ? Target.Value2.ToString() : "null/empty"));
                if (Target == null)
                {
                    if (_triggerIcon != null && _triggerIcon.Visible) _triggerIcon.Hide();
                    return;
                }

                // If multiple cells selected, count them
                int cellCount = Target.Count;
                if (cellCount > 1)
                {
                    Excel.Range firstCell = (Excel.Range)Target.Cells[1, 1];
                    string cleanNumeric;
                    if (NumberDetector.IsValidNumeric(CellText(firstCell), out cleanNumeric))
                    {
                        _lastNumericText = cleanNumeric;
                        _selectedCell = firstCell;
                        ShowIconNearCell(firstCell, cleanNumeric);
                    }
                    else HideIconUnlessJustChanged();
                    return;
                }

                // Single cell selected
                string numeric;
                if (NumberDetector.IsValidNumeric(CellText(Target), out numeric))
                {
                    _lastNumericText = numeric;
                    _selectedCell = Target;
                    ShowIconNearCell(Target, numeric);
                }
                else HideIconUnlessJustChanged();
            }
            catch (Exception ex)
            {
                Logger.LogError("ExcelApp_SheetSelectionChange", ex);
            }
        }

        // نص الخلية بدقة: Value2 الرقمي يُنسَّق G15 حتى لا تتحول الأعداد الكبيرة لصيغة E+15 فتُرفض
        private static string CellText(Excel.Range cell)
        {
            object v = null;
            try { v = cell.Value2; } catch { return ""; }
            if (v == null) return "";
            if (v is double) return ((double)v).ToString("G15", System.Globalization.CultureInfo.InvariantCulture);
            return v.ToString();
        }

        private void HideIconUnlessJustChanged()
        {
            // بعد Enter إثر كتابة رقم ينتقل التحديد لخلية فارغة فوراً؛ لا تُخفِ الزر الذي أظهرته للتو
            if ((DateTime.Now - _lastChangeShownAt).TotalSeconds < 3) return;
            if (_triggerIcon != null && _triggerIcon.Visible) _triggerIcon.Hide();
        }

        private void ExcelApp_SheetChange(object Sh, Excel.Range Target)
        {
            try
            {
                if (!AddinSettings.FloatingEnabled || Target == null || Target.Count != 1) return;
                string numeric;
                if (NumberDetector.IsValidNumeric(CellText(Target), out numeric))
                {
                    _lastNumericText = numeric;
                    _selectedCell = Target;
                    _lastChangeShownAt = DateTime.Now;
                    ShowIconNearCell(Target, numeric);
                }
            }
            catch (Exception ex) { Logger.LogError("ExcelApp_SheetChange", ex); }
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWnd, EnumProc lpEnumFunc, IntPtr lParam);
        private delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
        [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder lpClassName, int nMaxCount);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        // مستطيل لوحة الشبكة EXCEL7 (مرجع الشاشة الحقيقي للخلية؛ PointsToScreenPixels غير موثوق مع RTL/شاشات متعددة)
        private bool TryGetGridPaneRect(out System.Drawing.Rectangle paneRect)
        {
            paneRect = System.Drawing.Rectangle.Empty;
            try
            {
                long bestArea = -1;
                System.Drawing.Rectangle best = System.Drawing.Rectangle.Empty;
                EnumProc cb = delegate(IntPtr h, IntPtr l)
                {
                    System.Text.StringBuilder sb = new System.Text.StringBuilder(256);
                    GetClassName(h, sb, 256);
                    if (sb.ToString() == "EXCEL7")
                    {
                        RECT r;
                        if (GetWindowRect(h, out r))
                        {
                            long area = (long)(r.Right - r.Left) * (r.Bottom - r.Top);
                            if (area > bestArea)
                            {
                                bestArea = area;
                                best = System.Drawing.Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
                            }
                        }
                    }
                    return true;
                };
                EnumChildWindows(new IntPtr(_excelApp.Hwnd), cb, IntPtr.Zero);
                paneRect = best;
                return bestArea > 0;
            }
            catch { return false; }
        }

        private void ShowIconNearCell(Excel.Range cell, string cleanNumeric)
        {
            // الزر العائم مُحذوف من Excel نهائياً (قرار المستخدم) — تبويب الشريط هو المدخل.
            // تتبُّع الخلية/الرقم يتم في المعالجات قبل هذا الاستدعاء ليعمل زر الشريط.
            return;
            try
            {
                if (!AddinSettings.FloatingEnabled) { if (_triggerIcon != null) _triggerIcon.Hide(); return; }
                if (_excelApp.ActiveWindow == null) return;
                Excel.Window win = _excelApp.ActiveWindow;

                Excel.Range vis = null;
                try { Excel.Pane pane = win.ActivePane; if (pane != null) vis = pane.VisibleRange; } catch { }
                if (vis == null) { try { vis = win.VisibleRange; } catch { } }
                if (vis == null) return;

                // مقياس بكسل/نقطة مُقاس من فرق PointsToScreenPixels (الميل فقط، لا الأصل المكسور مع الشاشات المتعددة)
                double visW = Convert.ToDouble(vis.Width), visH = Convert.ToDouble(vis.Height);
                double px0 = Convert.ToDouble(win.PointsToScreenPixelsX(0));
                double px1 = Convert.ToDouble(win.PointsToScreenPixelsX(Convert.ToInt32(visW)));
                double py0 = Convert.ToDouble(win.PointsToScreenPixelsY(0));
                double py1 = Convert.ToDouble(win.PointsToScreenPixelsY(Convert.ToInt32(visH)));
                double scaleX = Math.Abs(px1 - px0) / visW;
                double scaleY = Math.Abs(py1 - py0) / visH;
                double zoom = Convert.ToDouble(win.Zoom);
                if (scaleX < 0.1 || scaleX > 10) scaleX = (96.0 / 72.0) * (zoom / 100.0);
                if (scaleY < 0.1 || scaleY > 10) scaleY = (96.0 / 72.0) * (zoom / 100.0);

                bool rtl = false;
                try { rtl = cell.Worksheet.DisplayRightToLeft; } catch { }

                System.Drawing.Point cur = System.Windows.Forms.Cursor.Position;
                int screenX, screenY;
                System.Drawing.Rectangle paneRect;
                if (TryGetGridPaneRect(out paneRect))
                {
                    double gridRight = paneRect.Right - 17 * scaleX;   // قبل شريط التمرير العمودي
                    double gridLeft = paneRect.Left + 32 * scaleX;     // بعد عناوين الصفوف (يساراً في LTR)
                    double gridTop = paneRect.Top + 15 * scaleY;       // بعد عناوين الأعمدة
                    if (rtl)
                    {
                        // ورقة RTL: العمود الأول مرئي أقصى اليمين؛ حافة الخلية اليمنى تُقاس من حافة الشبكة اليمنى
                        screenX = (int)(gridRight - (Convert.ToDouble(cell.Left) - Convert.ToDouble(vis.Left)) * scaleX) + 6;
                    }
                    else
                    {
                        screenX = (int)(gridLeft + (Convert.ToDouble(cell.Left) + Convert.ToDouble(cell.Width) - Convert.ToDouble(vis.Left)) * scaleX) + 6;
                    }
                    screenY = (int)(gridTop + (Convert.ToDouble(cell.Top) - Convert.ToDouble(vis.Top)) * scaleY) - 4;
                }
                else
                {
                    double relRight = Convert.ToDouble(cell.Left) + Convert.ToDouble(cell.Width) - Convert.ToDouble(vis.Left);
                    screenX = win.PointsToScreenPixelsX(Convert.ToInt32(relRight)) + 6;
                    screenY = win.PointsToScreenPixelsY(Convert.ToInt32(Convert.ToDouble(cell.Top) - Convert.ToDouble(vis.Top))) - 4;
                }

                // حماية أخيرة: إن بقي الموضع بعيداً جداً عن نقرة المستخدم (داخل نافذة Excel) فالزم المؤشر
                int dx = screenX - cur.X, dy = screenY - cur.Y;
                bool cursorInExcel = paneRect.Contains(cur);
                if (cursorInExcel && (dx * dx + dy * dy > 600 * 600))
                {
                    screenX = cur.X + 14;
                    screenY = cur.Y + 10;
                }
                System.Drawing.Rectangle wa = System.Windows.Forms.Screen.FromPoint(new System.Drawing.Point(screenX, screenY)).WorkingArea;
                screenX = Math.Max(wa.Left, Math.Min(screenX, wa.Right - 45));
                screenY = Math.Max(wa.Top, Math.Min(screenY, wa.Bottom - 45));

                if (_triggerIcon != null)
                {
                    string key = cleanNumeric + "|" + cell.Address;
                    _triggerIcon.ShowAt(screenX, screenY, key);
                }
            }
            catch (Exception ex)
            {
                Logger.LogError("ShowIconNearCell", ex);
            }
        }

        // التقاط هدف الكتابة لحظة فتح النافذة (ورقة+عنوان) حتى لا يعتمد على مرجع قديم
        private void CaptureTarget()
        {
            try
            {
                if (_selectedCell != null)
                {
                    _targetSheet = (Excel.Worksheet)_selectedCell.Worksheet;
                    _targetAddress = _selectedCell.Address;
                }
            }
            catch { }
        }

        private Excel.Range ResolveTargetCell()
        {
            try
            {
                if (_targetSheet != null && !string.IsNullOrEmpty(_targetAddress))
                    return _targetSheet.Range[_targetAddress];
            }
            catch { }
            try { if (_selectedCell != null) return _selectedCell; } catch { }
            try { return _excelApp.ActiveCell; } catch { return null; }
        }

        private void OpenPopupAtCursor()
        {
            try
            {
                if (_popup == null) return;
                CaptureTarget();
                if (_triggerIcon != null) _triggerIcon.Hide();
                System.Drawing.Point p = System.Windows.Forms.Cursor.Position;
                _popup.SetAmountAndShow(_lastNumericText ?? "", p.X, p.Y);
            }
            catch (Exception ex) { Logger.LogError("Excel.OpenPopupAtCursor", ex); }
        }

        private void TriggerIcon_Clicked(object sender, EventArgs e)
        {
            try
            {
                if (_popup != null && _triggerIcon != null)
                {
                    CaptureTarget();
                    int popupX = _triggerIcon.Location.X + 42;
                    int popupY = _triggerIcon.Location.Y;
                    _triggerIcon.Hide();
                    _popup.SetAmountAndShow(_lastNumericText, popupX, popupY);
                }
            }
            catch (Exception ex)
            {
                Logger.LogError("Excel.TriggerIcon_Clicked", ex);
            }
        }

        private void Popup_InsertAdjacentRequested(string resultText)
        {
            try
            {
                Excel.Range target = ResolveTargetCell();
                if (target == null)
                {
                    FailAction("حدّد خلية الرقم في Excel أولاً ثم افتح نافذة التفقيط");
                    return;
                }
                // الإرفاق: أول خلية فارغة يمين الرقم (لا يُمحى محتوى قائم)
                Excel.Range dest = null;
                for (int i = 1; i <= 20; i++)
                {
                    Excel.Range cand = (Excel.Range)target.Offset[0, i];
                    dest = cand;
                    object v = cand.Value2;
                    if (v == null || string.IsNullOrEmpty(v.ToString())) break;
                }
                dest.Value2 = resultText;
            }
            catch (Exception ex)
            {
                Logger.LogError("Popup_InsertAdjacentRequested", ex);
                FailAction("تعذّر الإدراج في Excel: " + ex.Message);
            }
        }

        private void Popup_ReplaceRequested(string resultText)
        {
            try
            {
                Excel.Range target = ResolveTargetCell();
                if (target == null)
                {
                    FailAction("حدّد خلية الرقم في Excel أولاً ثم افتح نافذة التفقيط");
                    return;
                }
                target.Value2 = resultText;
            }
            catch (Exception ex)
            {
                Logger.LogError("Popup_ReplaceRequested", ex);
                FailAction("تعذّر الاستبدال في Excel: " + ex.Message);
            }
        }

        private void FailAction(string message)
        {
            if (_popup != null)
            {
                _popup.ActionSucceeded = false;
                _popup.ActionError = message;
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                Logger.Log("ExcelAddin.OnDisconnection");
                if (_excelApp != null)
                {
                    _excelApp.SheetSelectionChange -= ExcelApp_SheetSelectionChange;
                    _excelApp.SheetChange -= ExcelApp_SheetChange;
                    _excelApp = null;
                }
                if (_triggerIcon != null)
                {
                    _triggerIcon.Dispose();
                    _triggerIcon = null;
                }
                if (_popup != null)
                {
                    _popup.Dispose();
                    _popup = null;
                }
                if (_tray != null) { _tray.Dispose(); _tray = null; }
                PythonBridgeClient.Instance.Dispose();
            }
            catch (Exception ex)
            {
                Logger.LogError("ExcelAddin.OnDisconnection", ex);
            }
        }

        // --- Ribbon: تبويب «التفقيط» ضمن قوائم Excel ---
        public string GetCustomUI(string ribbonID) { return RibbonUi.XmlExcel; }
        public void OnRibbonLoad(Microsoft.Office.Core.IRibbonUI ribbonUI) { }
        public void OnTafqeetButton(Microsoft.Office.Core.IRibbonControl control) { OpenPopupAtCursor(); }
        public bool GetFloatingPressed(Microsoft.Office.Core.IRibbonControl control) { return AddinSettings.FloatingEnabled; }
        public void OnToggleFloating(Microsoft.Office.Core.IRibbonControl control, bool pressed)
        {
            AddinSettings.FloatingEnabled = pressed;
            if (!pressed && _triggerIcon != null) _triggerIcon.Hide();
        }

        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
    }
}
