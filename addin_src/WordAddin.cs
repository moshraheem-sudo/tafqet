using System;
using System.Runtime.InteropServices;
using Extensibility;
using Word = Microsoft.Office.Interop.Word;

namespace TafqeetOffice
{
    [Guid("41FA6055-6E54-4632-B833-8C2652A1DC11")]
    [ProgId("TafqeetPro.WordAddin")]
    [ComVisible(true)]
    public class WordAddin : IDTExtensibility2, Microsoft.Office.Core.IRibbonExtensibility
    {
        private Word.Application _wordApp;
        private FloatingTriggerIcon _triggerIcon;
        private FloatingTafqeetPopup _popup;
        private TrayIcon _tray;
        private string _lastNumericText;
        private Word.Range _numericRange;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                Logger.Log("WordAddin.OnConnection started");
                _wordApp = (Word.Application)Application;

                // Wire WindowSelectionChange event
                _wordApp.WindowSelectionChange += WordApp_WindowSelectionChange;

                // Initialize floating UI components
                _triggerIcon = new FloatingTriggerIcon();
                _triggerIcon.IconClicked += TriggerIcon_Clicked;

                _popup = new FloatingTafqeetPopup();
                _popup.InsertAfterRequested += Popup_InsertAfterRequested;
                _popup.ReplaceRequested += Popup_ReplaceRequested;
                // إخفاء/تصغير النافذة يعيد الزر العائم دائماً (لا طريق مسدود)
                _popup.PopupHidden += (s, e) =>
                {
                    if (AddinSettings.FloatingEnabled && _triggerIcon != null) _triggerIcon.ShowLast();
                };
                // أيقونة درج النظام: فتح النافذة وإيقاف/تفعيل الزر العائم من أي مكان
                _tray = new TrayIcon(OpenPopupAtCursor,
                    () => AddinSettings.FloatingEnabled,
                    v => { AddinSettings.FloatingEnabled = v; if (!v && _triggerIcon != null) _triggerIcon.Hide(); });

                Logger.Log("WordAddin initialized successfully");
            }
            catch (Exception ex)
            {
                Logger.LogError("WordAddin.OnConnection", ex);
            }
        }

        private void WordApp_WindowSelectionChange(Word.Selection Sel)
        {
            try
            {
                Logger.Log("WordApp_WindowSelectionChange triggered: " + (Sel != null ? Sel.Text : "null"));
                if (Sel == null)
                {
                    if (_triggerIcon != null) _triggerIcon.Hide();
                    return;
                }

                Word.Range candidate = Sel.Range.Duplicate;
                string selText = Sel.Text;
                if (Sel.Type == Word.WdSelectionType.wdSelectionIP && candidate.Start > 0)
                {
                    int end = candidate.Start;
                    candidate.Start = Math.Max(0, end - 35);
                    string prefix = candidate.Text;
                    int start = prefix.Length;
                    while (start > 0 && "0123456789٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹,.،٫٬+-".IndexOf(prefix[start - 1]) >= 0) start--;
                    candidate.Start = end - (prefix.Length - start);
                    selText = candidate.Text;
                }
                string cleanNumeric;
                if (NumberDetector.IsValidNumeric(selText, out cleanNumeric))
                {
                    _lastNumericText = cleanNumeric;
                    _numericRange = candidate.Duplicate;

                    // Get screen coordinates using Word ActiveWindow.GetPoint
                    int left = 0, top = 0, width = 0, height = 0;
                    try
                    {
                        if (_wordApp.ActiveWindow != null)
                        {
                            _wordApp.ActiveWindow.GetPoint(out left, out top, out width, out height, Sel.Range);
                        }
                    }
                    catch
                    {
                        // Fallback to Information coordinates
                        try
                        {
                            object pLeft = Sel.get_Information(Word.WdInformation.wdHorizontalPositionRelativeToPage);
                            object pTop = Sel.get_Information(Word.WdInformation.wdVerticalPositionRelativeToPage);
                            if (pLeft != null && pTop != null)
                            {
                                left = Convert.ToInt32(pLeft);
                                top = Convert.ToInt32(pTop);
                            }
                        }
                        catch { }
                    }

                    if (left >= 0 && top >= 0 && AddinSettings.FloatingEnabled)
                    {
                        int targetX = left + width + 5;
                        int targetY = top - 10;
                        if (_triggerIcon != null)
                        {
                            _triggerIcon.ShowAt(targetX, targetY, cleanNumeric + "@" + _numericRange.Start);
                        }
                    }
                }
                else
                {
                    _numericRange = null;
                    if (_triggerIcon != null && _triggerIcon.Visible)
                    {
                        _triggerIcon.Hide();
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.LogError("WordApp_WindowSelectionChange", ex);
            }
        }

        private void OpenPopupAtCursor()
        {
            try
            {
                if (_popup == null) return;
                if (_triggerIcon != null) _triggerIcon.Hide();
                System.Drawing.Point p = System.Windows.Forms.Cursor.Position;
                _popup.SetAmountAndShow(_lastNumericText ?? "", p.X, p.Y);
            }
            catch (Exception ex) { Logger.LogError("Word.OpenPopupAtCursor", ex); }
        }

        private void TriggerIcon_Clicked(object sender, EventArgs e)
        {
            try
            {
                if (_popup != null && _triggerIcon != null)
                {
                    int popupX = _triggerIcon.Location.X + 42;
                    int popupY = _triggerIcon.Location.Y;
                    _triggerIcon.Hide(); // الزر يختفي بمجرد فتح النافذة
                    _popup.SetAmountAndShow(_lastNumericText, popupX, popupY);
                }
            }
            catch (Exception ex)
            {
                Logger.LogError("TriggerIcon_Clicked", ex);
            }
        }

        private void Popup_InsertAfterRequested(string resultText)
        {
            try
            {
                if (_numericRange == null) { FailAction("حدّد الرقم في Word أولاً ثم أعد فتح النافذة"); return; }
                Word.Range insert = _numericRange.Duplicate;
                insert.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                insert.InsertAfter(" (" + resultText + ")");
            }
            catch (Exception ex)
            {
                Logger.LogError("Popup_InsertAfterRequested", ex);
                FailAction("تعذّر الإدراج في Word: " + ex.Message);
            }
        }

        private void Popup_ReplaceRequested(string resultText)
        {
            try
            {
                if (_numericRange == null) { FailAction("حدّد الرقم في Word أولاً ثم أعد فتح النافذة"); return; }
                _numericRange.Text = resultText;
            }
            catch (Exception ex)
            {
                Logger.LogError("Popup_ReplaceRequested", ex);
                FailAction("تعذّر الاستبدال في Word: " + ex.Message);
            }
        }

        private void FailAction(string message)
        {
            if (_popup != null) { _popup.ActionSucceeded = false; _popup.ActionError = message; }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                Logger.Log("WordAddin.OnDisconnection");
                if (_wordApp != null)
                {
                    _wordApp.WindowSelectionChange -= WordApp_WindowSelectionChange;
                    _wordApp = null;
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
                Logger.LogError("WordAddin.OnDisconnection", ex);
            }
        }

        // --- Ribbon: تبويب «التفقيط» ضمن قوائم Word ---
        public string GetCustomUI(string ribbonID) { return RibbonUi.Xml; }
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
