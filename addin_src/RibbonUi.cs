using System;

namespace TafqeetOffice
{
    // شريط Office (Ribbon): تبويب TafqeetPro ضمن القوائم — التسميات إنجليزية فقط.
    // Excel: بلا زر تبديل الزر العائم (أُلغي الزر العائم من Excel نهائياً، الدخول من الشريط).
    public static class RibbonUi
    {
        private const string TabOpen =
            @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad'>"
            + @"<ribbon><tabs>"
            + @"<tab id='TafqeetTab' label='TafqeetPro' insertBeforeMso='TabHome'>"
            + @"<group id='TafqeetGroup' label='Tafqeet'>"
            + @"<button id='btnTafqeet' label='Tafqeet Selected Number' size='large' imageMso='Calculator' onAction='OnTafqeetButton'/>";

        private const string TabClose =
            @"</group>"
            + @"</tab>"
            + @"</tabs></ribbon>"
            + @"</customUI>";

        // Word / PowerPoint: مع مبدّل الزر العائم
        public static readonly string Xml = TabOpen
            + @"<toggleButton id='tglFloating' label='Floating Button' getPressed='GetFloatingPressed' onAction='OnToggleFloating'/>"
            + TabClose;

        // Excel: بدون أي ذكر للزر العائم
        public static readonly string XmlExcel = TabOpen + TabClose;
    }
}
