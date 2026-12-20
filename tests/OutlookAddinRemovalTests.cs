using System;
using System.IO;
using System.Security.Cryptography;
using Microsoft.Win32;
using OutlookMailTicker;

internal static class OutlookAddinRemovalTests
{
    private const string OwnerValue = "NikaSOutlookMailTickerOwner";
    private const string ClassId = "{18BB805B-78F9-46FB-81B9-B52BF73BDA16}";
    private const string PaneClassId = "{7A3AB40E-9844-4D0A-AB88-EEC48ECB3685}";
    private const string ClassesPath = @"Software\Classes\";
    private const string AddinsPath = @"Software\Microsoft\Office\Outlook\Addins\";
    private const string AddinName = "NikaS.OutlookMailTicker.Addin";
    private const string AddinPath = AddinsPath + AddinName;
    private const string SettingsPath = @"Software\NikaS\OutlookMailTicker\OutlookAddin";
    private const string LayoutPath = @"Software\NikaS\OutlookMailTicker\ConversationPane";
    private const string DllName = "OfficeMailTicker.Addin.dll";
    private const string LegacyDllName = AddinName + ".dll";

    internal static void Run()
    {
        RemoveRegistryEntries();
        RemoveOnlyVerifiedDeployedFiles();
    }

    private static void RemoveRegistryEntries()
    {
        string scratch = @"Software\NikaS.OutlookMailTicker.Tests." + Guid.NewGuid().ToString("N");
        try
        {
            using (var user64 = Registry.CurrentUser.CreateSubKey(scratch + @"\64"))
            using (var user32 = Registry.CurrentUser.CreateSubKey(scratch + @"\32"))
            {
                string connectClass = ClassesPath + @"CLSID\" + ClassId;
                string paneClass = ClassesPath + @"CLSID\" + PaneClassId;
                string[] shared =
                {
                    AddinPath, ClassesPath + AddinName, ClassesPath + "NikaS.OutlookMailTicker.TreePane", SettingsPath
                };
                foreach (string path in shared)
                    Create(user64, path, ClassId);
                Create(user64, connectClass, ClassId);
                Create(user32, connectClass, ClassId);
                Create(user64, paneClass, ClassId);
                Create(user32, paneClass, ClassId);
                Create(user64, AddinsPath + "NikaS.OfficeLinks", "OtherOwner");
                Create(user64, LayoutPath);

                Create(user64, AddinPath, "OtherOwner");
                Require(!OutlookAddinInstaller.RemoveRegistrations(user64, user32) &&
                    Exists(user64, AddinPath) && Exists(user32, connectClass),
                    "A foreign discovery key must stop removal before changing the COM registrations.");

                Create(user64, AddinPath, ClassId);
                Create(user32, paneClass, "OtherOwner");
                Require(!OutlookAddinInstaller.RemoveRegistrations(user64, user32),
                    "A foreign registration in the 32-bit view must be reported.");
                foreach (string path in shared)
                    Require(!Exists(user64, path), "Owned registration was left behind: " + path);
                Require(!Exists(user64, connectClass) && !Exists(user32, connectClass) && !Exists(user64, paneClass),
                    "Owned CLSIDs must disappear from both views.");
                Require(Exists(user32, paneClass) && Exists(user64, LayoutPath) &&
                    Exists(user64, AddinsPath + "NikaS.OfficeLinks"),
                    "Uninstall must preserve unowned keys, pane preferences and the separate 1C add-in.");

                user32.DeleteSubKeyTree(paneClass);
                Require(OutlookAddinInstaller.RemoveRegistrations(user64, user32),
                    "Repeating uninstall with no registration must succeed.");
            }
        }
        finally { Registry.CurrentUser.DeleteSubKeyTree(scratch, false); }
    }

    private static void RemoveOnlyVerifiedDeployedFiles()
    {
        string scratch = Path.Combine(Path.GetTempPath(), "ticker-uninstall-" + Guid.NewGuid().ToString("N"));
        string root = Path.Combine(scratch, "OutlookAddin");
        try
        {
            string clean = Build(root, new byte[] { 1, 2, 3 });
            string mixed = Build(root, new byte[] { 4, 5, 6 });
            string legacy = Build(root, new byte[] { 10, 11, 12 });
            File.Move(Path.Combine(legacy, DllName), Path.Combine(legacy, LegacyDllName));
            string personal = Path.Combine(mixed, "notes.txt");
            File.WriteAllText(personal, "Keep this file");

            string changed = Build(root, new byte[] { 7, 8, 9 });
            string changedDll = Path.Combine(changed, DllName);
            File.WriteAllText(changedDll, "Unexpected bytes");
            bool reported = false;
            try { OutlookAddinInstaller.RemoveDeployedFiles(root); }
            catch (IOException) { reported = true; }
            Require(reported && File.Exists(changedDll), "A DLL with a mismatched hash must be preserved and reported.");
            Require(!Directory.Exists(clean) && !Directory.Exists(legacy) && !File.Exists(Path.Combine(mixed, DllName)) && File.Exists(personal),
                "Only verified product files and empty build directories should be removed.");

            File.Delete(changedDll);
            File.Delete(personal);
            OutlookAddinInstaller.RemoveDeployedFiles(root);
            OutlookAddinInstaller.RemoveDeployedFiles(root);
            Require(!Directory.Exists(root), "Repeated removal must clean up empty folders and accept a missing root.");
        }
        finally
        {
            if (Directory.Exists(scratch))
                Directory.Delete(scratch, true);
        }
    }

    private static string Build(string root, byte[] contents)
    {
        using (var sha = SHA256.Create())
        {
            string directory = Path.Combine(root, BitConverter.ToString(sha.ComputeHash(contents)).Replace("-", ""));
            Directory.CreateDirectory(directory);
            File.WriteAllBytes(Path.Combine(directory, DllName), contents);
            return directory;
        }
    }

    private static void Create(RegistryKey root, string path, string owner = null)
    {
        using (RegistryKey key = root.CreateSubKey(path))
            if (owner != null)
                key.SetValue(OwnerValue, owner);
    }

    private static bool Exists(RegistryKey root, string path)
    {
        using (RegistryKey key = root.OpenSubKey(path))
            return key != null;
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
