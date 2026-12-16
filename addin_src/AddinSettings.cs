using System;

namespace TafqeetOffice
{
    // إعدادات مشتركة بين الزر العائم والنافذة وأيقونة درج النظام (محفوظة في السجل)
    public static class AddinSettings
    {
        private const string RegKey = @"Software\TafqeetPro\FloatingPopup";
        private static bool _floatingEnabled = true;
        private static bool _loaded;

        public static event Action<bool> FloatingEnabledChanged;

        public static bool FloatingEnabled
        {
            get
            {
                if (!_loaded)
                {
                    _loaded = true;
                    try
                    {
                        Microsoft.Win32.RegistryKey k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(RegKey);
                        if (k != null)
                        {
                            object v = k.GetValue("FloatingEnabled", 1);
                            _floatingEnabled = Convert.ToInt32(v) != 0;
                            k.Close();
                        }
                    }
                    catch { }
                }
                return _floatingEnabled;
            }
            set
            {
                _floatingEnabled = value;
                _loaded = true;
                try
                {
                    Microsoft.Win32.RegistryKey k = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(RegKey);
                    if (k != null) { k.SetValue("FloatingEnabled", value ? 1 : 0); k.Close(); }
                }
                catch { }
                Action<bool> h = FloatingEnabledChanged;
                if (h != null) h(value);
            }
        }
    }
}
