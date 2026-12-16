using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace TafqeetOffice
{
    [Guid("D8AA8170-A82B-44F3-8F44-3E2B7F30F021")]
    [ProgId("TafqeetPro.PowerPointAddin")]
    [ComVisible(true)]
    public class PowerPointAddin : IDTExtensibility2, Microsoft.Office.Core.IRibbonExtensibility
    {
        private PowerPoint.Application _app;
        private PowerPoint.TextRange _range;
        private FloatingTriggerIcon _icon;
        private FloatingTafqeetPopup _popup;
        private TrayIcon _tray;
        private string _amount;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                _app = (PowerPoint.Application)Application;
                _icon = new FloatingTriggerIcon();
                _popup = new FloatingTafqeetPopup();
                _icon.IconClicked += (s, e) => { _icon.Hide(); _popup.SetAmountAndShow(_amount, _icon.Left + 42, _icon.Top); };
                _popup.PopupHidden += (s, e) =>
                {
                    if (AddinSettings.FloatingEnabled && _icon != null) _icon.ShowLast();
                };
                _tray = new TrayIcon(OpenPopupAtCursor,
                    () => AddinSettings.FloatingEnabled,
                    v => { AddinSettings.FloatingEnabled = v; if (!v && _icon != null) _icon.Hide(); });
                _popup.InsertAfterRequested += text =>
                {
                    try
                    {
                        if (_range == null) { _popup.ActionSucceeded = false; _popup.ActionError = "حدّد الرقم في PowerPoint أولاً"; return; }
                        _range.InsertAfter(" (" + text + ")");
                    }
                    catch (Exception ex) { _popup.ActionSucceeded = false; _popup.ActionError = "تعذّر الإدراج: " + ex.Message; }
                };
                _popup.ReplaceRequested += text =>
                {
                    try
                    {
                        if (_range == null) { _popup.ActionSucceeded = false; _popup.ActionError = "حدّد الرقم في PowerPoint أولاً"; return; }
                        _range.Text = text;
                    }
                    catch (Exception ex) { _popup.ActionSucceeded = false; _popup.ActionError = "تعذّر الاستبدال: " + ex.Message; }
                };
                _app.WindowSelectionChange += OnSelectionChange;
                Logger.Log("PowerPoint add-in initialized");
            }
            catch (Exception ex) { Logger.LogError("PowerPoint.OnConnection", ex); }
        }

        private void OnSelectionChange(PowerPoint.Selection selection)
        {
            try
            {
                _range = null;
                if (selection != null && selection.Type == PowerPoint.PpSelectionType.ppSelectionText)
                    _range = selection.TextRange;
                string clean;
                if (_range != null && AddinSettings.FloatingEnabled && NumberDetector.IsValidNumeric(_range.Text, out clean))
                {
                    _amount = clean;
                    Point p = Cursor.Position;
                    _icon.ShowAt(p.X + 12, p.Y + 12, clean + "@" + _range.Start);
                }
                else if (_icon != null) _icon.Hide();
            }
            catch (Exception ex) { Logger.LogError("PowerPoint.OnSelectionChange", ex); }
        }

        private void OpenPopupAtCursor()
        {
            try
            {
                if (_popup == null) return;
                if (_icon != null) _icon.Hide();
                Point p = Cursor.Position;
                _popup.SetAmountAndShow(_amount ?? "", p.X, p.Y);
            }
            catch (Exception ex) { Logger.LogError("PowerPoint.OpenPopupAtCursor", ex); }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            if (_app != null) _app.WindowSelectionChange -= OnSelectionChange;
            if (_icon != null) _icon.Dispose();
            if (_popup != null) _popup.Dispose();
            if (_tray != null) _tray.Dispose();
            _app = null;
        }
        // --- Ribbon: تبويب «التفقيط» ضمن قوائم PowerPoint ---
        public string GetCustomUI(string ribbonID) { return RibbonUi.Xml; }
        public void OnRibbonLoad(Microsoft.Office.Core.IRibbonUI ribbonUI) { }
        public void OnTafqeetButton(Microsoft.Office.Core.IRibbonControl control) { OpenPopupAtCursor(); }
        public bool GetFloatingPressed(Microsoft.Office.Core.IRibbonControl control) { return AddinSettings.FloatingEnabled; }
        public void OnToggleFloating(Microsoft.Office.Core.IRibbonControl control, bool pressed)
        {
            AddinSettings.FloatingEnabled = pressed;
            if (!pressed && _icon != null) _icon.Hide();
        }

        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
    }
}
