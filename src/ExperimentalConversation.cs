using System;
using System.Security;
using System.IO;
using System.Text;
using System.Collections.Generic;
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
                    string documents=Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                    if(String.IsNullOrEmpty(documents))return false;
                    using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                        return RegisteredOptIn(user,Path.Combine(documents,"Office Tools","Config","Add-in"));
                }
                catch (SecurityException) { return false; }
                catch (UnauthorizedAccessException) { return false; }
                catch (System.IO.IOException) { return false; }
                catch (DecoderFallbackException) { return false; }
                catch (ArgumentException) { return false; }
            }
        }

        internal static bool RegisteredOptIn(RegistryKey user,string directory=null)
        {
            using (var unified = user.OpenSubKey(@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook"))
            {
                if (unified != null)
                {
                    using (var legacy = user.OpenSubKey(AddinPath))
                        return string.Equals(unified.GetValue("OfficeToolsAddinOwner") as string,
                            "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}", StringComparison.Ordinal) &&
                            Equals(unified.GetValue("LoadBehavior"), 3) &&
                            (Equals(unified.GetValue("PackageVersion"),"1.1.0-beta001")?
                                legacy==null && UnifiedPreference(directory,Equals(unified.GetValue("TreeExperimentEnabled"),1)):
                                Equals(unified.GetValue("TreeExperimentEnabled"),1) && (legacy==null||!Equals(legacy.GetValue("LoadBehavior"),3)));
                }
            }
            using (var settings = user.OpenSubKey(SettingsPath))
            using (var addin = user.OpenSubKey(AddinPath))
                return Owned(settings) && Owned(addin) &&
                    Equals(settings.GetValue(EnabledValue), 1) && Equals(addin.GetValue("LoadBehavior"), 3);
        }

        // Same strict v1 payload as Office Tools Add-in, v2 filename marks migrated preferences.
        internal static bool UnifiedPreference(string directory,bool migrationDefault)
        {
            if(String.IsNullOrEmpty(directory))return false;
            string current=ReadSettings(Path.Combine(directory,"settings.v2.txt"));
            if(current!=null)return ParseTree(current);
            string legacy=ReadSettings(Path.Combine(directory,"settings.v1.txt"));
            return migrationDefault&&(legacy==null||ParseTree(legacy));
        }
        private static string ReadSettings(string path)
        {
            try{
                using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete)){
                    if(stream.Length>4096)throw new InvalidDataException("Settings too large");
                    using(var reader=new StreamReader(stream,new UTF8Encoding(false,true)))return reader.ReadToEnd();
                }
            }catch(FileNotFoundException){return null;}catch(DirectoryNotFoundException){return null;}
        }
        private static bool ParseTree(string raw)
        {
            var values=new Dictionary<string,string>(StringComparer.Ordinal);
            foreach(string line in raw.Replace("\r\n","\n").TrimEnd('\n').Split('\n')){
                int i=line.IndexOf('=');
                if(i<=0||values.ContainsKey(line.Substring(0,i)))return false;
                values.Add(line.Substring(0,i),line.Substring(i+1));
            }
            string value;
            if(values.Count!=8||!values.TryGetValue("version",out value)||value!="1"||
                !values.TryGetValue("theme",out value)||(value!="system"&&value!="light"&&value!="dark"))return false;
            foreach(string key in new[]{"outlook1c","outlookFiles","word1c","wordFiles","tree","agenda"})
                if(!values.TryGetValue(key,out value)||(value!="0"&&value!="1"))return false;
            return values["tree"]=="1";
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
