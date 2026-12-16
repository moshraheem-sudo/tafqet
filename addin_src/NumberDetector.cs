using System;
using System.Text.RegularExpressions;

namespace TafqeetOffice
{
    public static class NumberDetector
    {
        // Matches Arabic, Persian, and Western digits with thousands separators and decimal points
        // Examples: 1500, 1,500.50, ١٥٠٠, ١٬٥٠٠٫٥٠, ۲۵۰۰
        private static readonly Regex _digitRegex = new Regex(
            @"^[+\-]?[0-9٠-٩۰-۹,\.،٫٬\s]{1,35}$",
            RegexOptions.Compiled
        );

        public static bool IsValidNumeric(string text, out string cleanedText)
        {
            cleanedText = "";
            if (string.IsNullOrEmpty(text)) return false;

            string trimmed = text.Trim();
            if (trimmed.Length == 0 || trimmed.Length > 35) return false;

            // Check if string is predominantly numeric
            if (!_digitRegex.IsMatch(trimmed)) return false;

            // Must contain at least one digit
            bool hasDigit = false;
            foreach (char c in trimmed)
            {
                if (char.IsDigit(c) || (c >= '٠' && c <= '٩') || (c >= '۰' && c <= '۹'))
                {
                    hasDigit = true;
                    break;
                }
            }

            if (!hasDigit) return false;

            cleanedText = trimmed;
            return true;
        }
    }
}
