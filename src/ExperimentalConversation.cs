using System;
using System.Security;
using Microsoft.Win32;

namespace OutlookMailTicker
{
    // Test-only process override. The old user-wide environment flag is deliberately ignored.
    // The persistent opt-in is written only by the explicit extension enable operation.
    internal static class ExperimentalConversation
    {
        internal const string Variable = "OFFICE_MAIL_TICKER_TEST_CONVERSATION";
        internal const string SettingsPath = @"Software\NikaS\OutlookMailTicker\OutlookAddin";
        internal const string AddinPath = @"Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin";
        internal const string OwnerValue = "NikaSOutlookMailTickerOwner";
        internal const string OwnerId = "{18BB805B-78F9-46FB-81B9-B52BF73BDA16}";
        internal const string EnabledValue = "LauncherExperimentEnabled";

        internal static bool IsEnabled
        {
            get
            {
                try
                {
                    string value = Environment.GetEnvironmentVariable(Variable);
                    if (value != null)
                        return Allows(value);
                    using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                        return RegisteredOptIn(user);
                }
                catch (SecurityException) { return false; }
                catch (UnauthorizedAccessException) { return false; }
                catch (System.IO.IOException) { return false; }
            }
        }

        internal static bool RegisteredOptIn(RegistryKey user)
        {
            using (var unified = user.OpenSubKey(@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook"))
            {
                if (unified != null)
                {
                    using (var legacy = user.OpenSubKey(AddinPath))
                        return string.Equals(unified.GetValue("OfficeToolsAddinOwner") as string,
                            "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}", StringComparison.Ordinal) &&
                            Equals(unified.GetValue("LoadBehavior"), 3) &&
                            Equals(unified.GetValue("TreeExperimentEnabled"), 1) &&
                            (legacy == null || !Equals(legacy.GetValue("LoadBehavior"), 3));
                }
            }
            using (var settings = user.OpenSubKey(SettingsPath))
            using (var addin = user.OpenSubKey(AddinPath))
                return Owned(settings) && Owned(addin) &&
                    Equals(settings.GetValue(EnabledValue), 1) && Equals(addin.GetValue("LoadBehavior"), 3);
        }

        private static bool Owned(RegistryKey key)
        {
            return key != null && string.Equals(key.GetValue(OwnerValue) as string, OwnerId, StringComparison.Ordinal);
        }

        internal static bool Allows(string value)
        {
            return string.Equals(value, "1", StringComparison.Ordinal);
        }
    }
}
