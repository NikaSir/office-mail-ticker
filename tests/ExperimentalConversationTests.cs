using System;
using System.Drawing;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using OutlookMailTicker;
using Microsoft.Win32;

internal static class ExperimentalConversationTests
{
    internal static void Run()
    {
        Require(!ExperimentalConversation.Allows(null) && !ExperimentalConversation.Allows("") &&
            !ExperimentalConversation.Allows("0") && !ExperimentalConversation.Allows("true") &&
            ExperimentalConversation.Allows("1"), "Only explicit 1 enables the experiment.");
        RegistryPolicy();
        StandardRegistration();
        string dir=System.IO.Path.Combine(System.IO.Path.GetTempPath(),"OfficeToolsTree-"+Guid.NewGuid().ToString("N"));
        System.IO.Directory.CreateDirectory(dir);
        try{
            string enabled="version=1\noutlook1c=1\noutlookFiles=1\nword1c=1\nwordFiles=1\ntree=1\nagenda=1\ntheme=system\n";
            Require(ExperimentalConversation.UnifiedPreference(dir,true)&&!ExperimentalConversation.UnifiedPreference(dir,false),"Fresh / previous choice");
            System.IO.File.WriteAllText(System.IO.Path.Combine(dir,"settings.v1.txt"),enabled.Replace("tree=1","tree=0"));
            Require(!ExperimentalConversation.UnifiedPreference(dir,true),"Prior settings retained");
            System.IO.File.WriteAllText(System.IO.Path.Combine(dir,"settings.v2.txt"),enabled);
            Require(ExperimentalConversation.UnifiedPreference(dir,false),"New settings override old registry flag");
            System.IO.File.WriteAllText(System.IO.Path.Combine(dir,"settings.v2.txt"),enabled.Replace("tree=1","tree=0"));
            Require(!ExperimentalConversation.UnifiedPreference(dir,true),"Disable from settings");
            System.IO.File.WriteAllText(System.IO.Path.Combine(dir,"settings.v2.txt"),"tree=1");
            Require(!ExperimentalConversation.UnifiedPreference(dir,true),"Damaged preference rejected");
        }finally{System.IO.Directory.Delete(dir,true);}
        Require(OutlookAddinInstaller.Manage(new[] { "--conversation-extension", "unknown" }, "nonexistent.exe") == 26,
            "Unknown control verb must fail before touching package or registry.");
        Require(OutlookAddinInstaller.Manage(new[] { "--conversation-extension", "status" }, "nonexistent.exe") == 24,
            "No control operation on an unverified package.");
        string previous = Environment.GetEnvironmentVariable(ExperimentalConversation.Variable);
        try
        {
            foreach (bool enabled in new[] { false, true })
            {
                Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, enabled ? "1" : "0");
                Require(ExperimentalConversation.IsEnabled == enabled, "Process opt-in must be explicit.");
                using (var unread = new UnreadWindow(false, TickerTheme.NikaS, null))
                using (var font = new Font("Segoe UI", 11f))
                using (var settings = new TickerSettingsDialog(new TickerOptions(), 20, false, null, font))
                {
                    unread.Show();
                    var button = Descendants(unread).OfType<Button>().Single(b => b.Text == "Показать в дереве переписки");
                    Require(button.Visible == enabled, "Unread conversation action must be hidden unless opted in.");
                    settings.Show();
                    var tabs = settings.Controls.OfType<TabControl>().Single();
                    tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(p => p.Text == "Outlook");
                    Application.DoEvents();
                    Require(!Descendants(settings).OfType<Button>().Any(b => b.Text.Contains("«Дерево переписки»")),
                        "Ticker must not own tree registration controls in either mode.");
                    Require(Descendants(settings).OfType<Label>().Any(b => b.Text.Contains("Office Launcher")),
                        "Ticker must direct the user to Launcher.");
                    tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(p => p.Text == "Письма");
                    Application.DoEvents();
                    var order = Descendants(settings).OfType<ListBox>().Single(b => b.AccessibleName == "Порядок полей в дереве переписки");
                    Require(order.Visible == enabled, "Conversation field ordering must be hidden in normal mode.");
                }
            }
            Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, "0");
            Require(OutlookAddinInstaller.Manage(new[] { "--conversation-extension", "enable" }, "nonexistent.exe") == 24,
                "Invalid package must reject even an explicit enable command before registration.");
        }
        finally { Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, previous); }
    }

    private static void StandardRegistration()
    {
        string scratch=@"Software\OfficeTools\StandardTreeTests\"+Guid.NewGuid().ToString("N");
        string dir=System.IO.Path.Combine(System.IO.Path.GetTempPath(),"OfficeToolsStandardTree-"+Guid.NewGuid().ToString("N"));
        System.IO.Directory.CreateDirectory(dir);
        string enabled="version=1\noutlook1c=1\noutlookFiles=1\nword1c=1\nwordFiles=1\ntree=1\nagenda=1\ntheme=system\n";
        string current=System.IO.Path.Combine(dir,"settings.v2.txt");
        string legacyFile=System.IO.Path.Combine(dir,"settings.v1.txt");
        try{
            using(var root=Registry.CurrentUser.CreateSubKey(scratch))
            using(var ribbon=root.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook")){
                ribbon.SetValue("OfficeToolsAddinOwner","{6C1AE129-55C6-46DA-95D2-41DC4AED5360}");
                ribbon.SetValue("LoadBehavior",3);
                ribbon.SetValue("TreeExperimentEnabled",0);
                System.IO.File.WriteAllText(current,enabled);
                foreach(string version in new[]{"1.1.0-beta001","1.1.0-beta002"}){
                    ribbon.SetValue("PackageVersion",version);
                    Require(ExperimentalConversation.RegisteredOptIn(root,dir),"Enabled current settings must override legacy flag for "+version);
                }
                ribbon.SetValue("PackageVersion","1.1.0-beta003");
                Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Unknown standard version without capability cannot use legacy fallback");
                ribbon.SetValue("TreePreferenceSchema",2);
                Require(ExperimentalConversation.RegisteredOptIn(root,dir),"Standard registered worker must start with explicit enabled preference");
                ribbon.SetValue("PackageVersion","1.1.0-beta004");
                Require(ExperimentalConversation.RegisteredOptIn(root,dir),"Future package with known schema must not regress");
                System.IO.File.WriteAllText(current,enabled.Replace("tree=1","tree=0"));
                Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Explicit standard opt-out retained");
                System.IO.File.Delete(current);
                System.IO.File.WriteAllText(legacyFile,enabled.Replace("tree=1","tree=0"));
                Require(ExperimentalConversation.RegisteredOptIn(root,dir),"Legacy experimental off must not disable standard tree");
                System.IO.File.WriteAllText(legacyFile,"tree=0");
                Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Malformed legacy preferences fail closed");
                System.IO.File.Delete(legacyFile);
                Require(ExperimentalConversation.RegisteredOptIn(root,dir),"Fresh standard preferences default on");
                ribbon.SetValue("TreePreferenceSchema",99);
                Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Unknown schema fails closed");
                ribbon.SetValue("TreePreferenceSchema",2);
                using(var legacy=root.CreateSubKey(ExperimentalConversation.AddinPath)){
                    legacy.SetValue("LoadBehavior",0);
                    Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Even disabled legacy registration blocks unified standard worker");
                }
                root.DeleteSubKeyTree(ExperimentalConversation.AddinPath);
                ribbon.SetValue("LoadBehavior",0);
                Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Disabled registration fails closed");
                ribbon.SetValue("LoadBehavior",3);
                ribbon.SetValue("OfficeToolsAddinOwner","foreign");
                Require(!ExperimentalConversation.RegisteredOptIn(root,dir),"Foreign registration fails closed");
            }
        }finally{Registry.CurrentUser.DeleteSubKeyTree(scratch,false);System.IO.Directory.Delete(dir,true);}
    }

    private static void RegistryPolicy()
    {
        string scratch = @"Software\NikaS.OutlookMailTicker.ExperimentTests." + Guid.NewGuid().ToString("N");
        try
        {
            using (var user64 = Registry.CurrentUser.CreateSubKey(scratch + @"\64"))
            using (var user32 = Registry.CurrentUser.CreateSubKey(scratch + @"\32"))
            {
                Require(OutlookAddinInstaller.OwnershipState(user64,user32) == 20 &&
                    !ExperimentalConversation.RegisteredOptIn(user64), "Absent registration is off.");
                using (var settings = user64.CreateSubKey(ExperimentalConversation.SettingsPath))
                using (var addin = user64.CreateSubKey(ExperimentalConversation.AddinPath))
                {
                    Require(OutlookAddinInstaller.OwnershipState(user64,user32) == 23, "Foreign keys must block changes.");
                    settings.SetValue(ExperimentalConversation.OwnerValue, ExperimentalConversation.OwnerId);
                    addin.SetValue(ExperimentalConversation.OwnerValue, ExperimentalConversation.OwnerId);
                    addin.SetValue("LoadBehavior", 3);
                    Require(!ExperimentalConversation.RegisteredOptIn(user64), "Legacy install is not consent.");
                    settings.SetValue(ExperimentalConversation.EnabledValue, 1);
                    Require(ExperimentalConversation.RegisteredOptIn(user64), "Owned explicit opt-in enables the experiment.");
                    addin.SetValue("LoadBehavior", 0);
                    Require(!ExperimentalConversation.RegisteredOptIn(user64), "Disabled registration is off.");
                }
                using (var unified = user64.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook"))
                {
                    Require(!ExperimentalConversation.RegisteredOptIn(user64), "Foreign unified registration is not consent.");
                    unified.SetValue("OfficeToolsAddinOwner", "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}");
                    unified.SetValue("LoadBehavior", 3);
                    Require(!ExperimentalConversation.RegisteredOptIn(user64), "Unified registration alone is not consent.");
                    unified.SetValue("TreeExperimentEnabled", 1);
                    Require(ExperimentalConversation.RegisteredOptIn(user64), "Owned unified explicit tree opt-in enables the worker.");
                    unified.SetValue("LoadBehavior", 0);
                    Require(!ExperimentalConversation.RegisteredOptIn(user64), "Disabled unified registration is off.");
                }
                Require(OutlookAddinInstaller.OwnershipState(user64,user32) == 23, "Standalone add-in installation still conflicts with unified registration.");
            }
        }
        finally { Registry.CurrentUser.DeleteSubKeyTree(scratch,false); }
    }

    private static IEnumerable<Control> Descendants(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (Control nested in Descendants(child))
                yield return nested;
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
