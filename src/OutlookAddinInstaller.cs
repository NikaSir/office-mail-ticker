using System;
using System.Collections.Generic;
using System.IO;
using System.Diagnostics;
using System.Reflection;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Threading;
using Microsoft.Win32;

namespace OutlookMailTicker
{
    internal static class OutlookAddinInstaller
    {
        private const string ProgId = "NikaS.OutlookMailTicker.Addin";
        private const string ClassId = "{18BB805B-78F9-46FB-81B9-B52BF73BDA16}";
        private const string ClassName = ProgId + ".Connect";
        private const string PaneProgId = "NikaS.OutlookMailTicker.TreePane";
        private const string PaneClassId = "{7A3AB40E-9844-4D0A-AB88-EEC48ECB3685}";
        private const string PaneClassName = ProgId + ".OutlookPaneControl";
        private const string ControlCategory = @"Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}";
        private const string AssemblyIdentity = "OfficeMailTicker.Addin";
        private const string DllName = AssemblyIdentity + ".dll";
        private const string LegacyDllName = ProgId + ".dll";
        private const string OwnerValue = "NikaSOutlookMailTickerOwner";
        private const string ClassPath = @"Software\Classes\CLSID\" + ClassId;
        private const string PaneClassPath = @"Software\Classes\CLSID\" + PaneClassId;
        private const string ProgIdPath = @"Software\Classes\" + ProgId;
        private const string PaneProgIdPath = @"Software\Classes\" + PaneProgId;
        private const string AddinPath = @"Software\Microsoft\Office\Outlook\Addins\" + ProgId;
        private const string SettingsPath = @"Software\NikaS\OutlookMailTicker\OutlookAddin";
        private static readonly Version MinimumPaneAddinVersion = new Version(1, 0, 11, 0);
        private const string CandidateVersion = TickerApplicationInfo.Version;
        private const string UnifiedRibbon = @"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook";
        private const string UnifiedClass = @"Software\Classes\CLSID\{6C1AE129-55C6-46DA-95D2-41DC4AED5360}";
        private const string UnifiedProgId = @"Software\Classes\OfficeTools.Addin.Outlook";
        private const string UnifiedJournal = @"Software\OfficeTools\Addin\Transaction\Outlook";

        // Stable v1 control protocol. Status is read-only and never opens Outlook.
        // 0 mutation completed; 20 absent; 21 exact and enabled; 22 other owned/disabled;
        // 23 foreign/unified conflict; 24 invalid package or operation error; 25 busy; 26 invalid syntax.
        internal static int Manage(string[] args, string executablePath)
        {
            if (args == null || args.Length != 2 ||
                !string.Equals(args[0], "--conversation-extension", StringComparison.OrdinalIgnoreCase) ||
                (args[1] != "status" && args[1] != "enable" && args[1] != "remove"))
                return 26;
            try
            {
                using (var package = OutlookPackageTrust.OpenVerifiedTicker(executablePath))
                using (var source = package.OpenVerifiedAddin(Path.Combine(Path.GetDirectoryName(package.ExePath), DllName)))
                {
                    if (FileVersionInfo.GetVersionInfo(package.ExePath).ProductVersion != CandidateVersion ||
                        AssemblyName.GetAssemblyName(source.Name).Name != AssemblyIdentity ||
                        AssemblyName.GetAssemblyName(source.Name).Version != MinimumPaneAddinVersion)
                        return 24;
                    int result = 24;
                    WithRegistrationLock(() =>
                    {
                        using (var user64 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                        using (var user32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
                        {
                            int state = InspectRegistrations(user64, user32, package, source);
                            if (args[1] == "status" || state == 23) { result = state; return; }
                            if (ApplicationsRunning()) { result = 25; return; }
                            if (args[1] == "enable")
                                InstallCore(package.ExePath);
                            else
                                UninstallCore();
                            result = 0;
                        }
                    });
                    return result;
                }
            }
            catch (Exception) { return 24; }
        }

        // All process checks are deliberately conservative: no Office or Ticker process
        // in another session is terminated to make the operation possible.
        internal static bool ApplicationsRunning()
        {
            foreach (string name in new[] { "OUTLOOK", "OfficeMailTicker", "NikaS.OutlookMailTicker" })
            {
                var processes = Process.GetProcessesByName(name);
                try
                {
                    using (var current = Process.GetCurrentProcess())
                        foreach (var process in processes)
                            if (process.Id != current.Id) return true;
                }
                finally { foreach (var process in processes) process.Dispose(); }
            }
            return false;
        }

        private static void RequireClosed()
        {
            if (ApplicationsRunning())
                throw new InvalidOperationException("Сохраните работу и закройте Outlook и Mail Ticker.");
        }

        private static bool Exists(RegistryKey root, string path)
        {
            using (var key = root.OpenSubKey(path)) return key != null;
        }

        private static bool Conflict(RegistryKey root)
        {
            return Exists(root, UnifiedRibbon) || Exists(root, UnifiedClass) ||
                Exists(root, UnifiedProgId) || Exists(root, UnifiedJournal);
        }

        internal static int OwnershipState(RegistryKey user64, RegistryKey user32)
        {
            if (Conflict(user64) || Conflict(user32)) return 23;
            var roots = new[] { user64, user32, user64, user64, user64, user32, user64, user64 };
            var paths = new[] { PaneClassPath, PaneClassPath, PaneProgIdPath, SettingsPath,
                ClassPath, ClassPath, ProgIdPath, AddinPath };
            int present = 0;
            for (int i = 0; i < paths.Length; i++)
                using (var key = roots[i].OpenSubKey(paths[i]))
                    if (key != null)
                    {
                        if (!IsOwnedKey(key)) return 23;
                        present++;
                    }
            return present == 0 ? 20 : 22;
        }

        private static int InspectRegistrations(RegistryKey user64, RegistryKey user32,
            OutlookPackageTrust.VerifiedTicker package, FileStream source)
        {
            // Never shadow machine-wide or unified COM registrations.
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    if (Conflict(machine) || Exists(machine, AddinPath) || Exists(machine, ClassPath) ||
                        Exists(machine, PaneClassPath) || Exists(machine, ProgIdPath) || Exists(machine, PaneProgIdPath))
                        return 23;
            int state = OwnershipState(user64, user32);
            if (state != 22 || !ExperimentalConversation.RegisteredOptIn(user64)) return state;
            try
            {
                string hash;
                using (var sha = SHA256.Create())
                { source.Position = 0; hash = BitConverter.ToString(sha.ComputeHash(source)).Replace("-", ""); source.Position = 0; }
                string deployed = SettingsFile.GetPath(Path.Combine("OutlookAddin", hash, DllName));
                using (package.OpenVerifiedAddin(deployed))
                {
                    using (var settings = user64.OpenSubKey(SettingsPath))
                        if (!string.Equals(settings.GetValue("TickerPath") as string, package.ExePath, StringComparison.OrdinalIgnoreCase))
                            return 22;
                    string codeBase = new Uri(deployed).AbsoluteUri;
                    string assembly = AssemblyName.GetAssemblyName(source.Name).FullName;
                    foreach (var root in new[] { user64, user32 })
                    {
                        if (!ExactClass(root, ClassPath, ClassName, codeBase, assembly) ||
                            !ExactClass(root, PaneClassPath, PaneClassName, codeBase, assembly)) return 22;
                    }
                    using (var prog = user64.OpenSubKey(ProgIdPath + @"\CLSID"))
                    using (var pane = user64.OpenSubKey(PaneProgIdPath + @"\CLSID"))
                        if (prog == null || pane == null || !Equals(prog.GetValue(""), ClassId) ||
                            !Equals(pane.GetValue(""), PaneClassId)) return 22;
                }
                return 21;
            }
            catch (Exception) { return 22; }
        }

        private static bool ExactClass(RegistryKey root, string path, string name, string codeBase, string assembly)
        {
            using (var key = root.OpenSubKey(path + @"\InprocServer32"))
                return key != null && Equals(key.GetValue("Class"), name) &&
                    Equals(key.GetValue("CodeBase"), codeBase) && Equals(key.GetValue("Assembly"), assembly) &&
                    string.Equals(key.GetValue("") as string, "mscoree.dll", StringComparison.OrdinalIgnoreCase);
        }

        private static void InstallCore(string executablePath)
        {
            using (var package = OutlookPackageTrust.OpenVerifiedTicker(executablePath))
            using (var source = package.OpenVerifiedAddin(Path.Combine(Path.GetDirectoryName(package.ExePath), DllName)))
            using (var user64 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var user32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
            {
                RequireClosed();
                // Class IDs are redirected. ProgIDs, Outlook discovery and our settings are shared.
                var previous = new[]
                {
                    RegistryRegistration.Capture(user64, PaneClassPath),
                    RegistryRegistration.Capture(user32, PaneClassPath),
                    RegistryRegistration.Capture(user64, PaneProgIdPath),
                    RegistryRegistration.Capture(user64, SettingsPath),
                    RegistryRegistration.Capture(user64, ClassPath),
                    RegistryRegistration.Capture(user32, ClassPath),
                    RegistryRegistration.Capture(user64, ProgIdPath),
                    RegistryRegistration.Capture(user64, AddinPath)
                };
                string assemblyName;
                string deployed = Deploy(source, out assemblyName);
                using (package.OpenVerifiedAddin(deployed))
                {
                    RequireClosed();
                    Register(user64, user32, previous, package.ExePath, assemblyName, new Uri(deployed).AbsoluteUri);
                }
            }
        }

        private static void Register(RegistryKey user64, RegistryKey user32, RegistryRegistration[] previous,
            string ticker, string assemblyName, string codeBase)
        {
            int changing = 0;
            try
            {
                changing++;
                RegisterClass(user64, PaneClassPath, PaneClassName, PaneProgId, assemblyName, codeBase, true);
                changing++;
                RegisterClass(user32, PaneClassPath, PaneClassName, PaneProgId, assemblyName, codeBase, true);
                changing++;
                RegisterProgId(user64, PaneProgIdPath, PaneClassName, PaneClassId);
                changing++;
                using (var key = CreateOwnedKey(user64, SettingsPath))
                {
                    key.SetValue("TickerPath", ticker);
                    key.SetValue(ExperimentalConversation.EnabledValue, 1, RegistryValueKind.DWord);
                }

                // A previous Outlook registration may already be enabled. Switch it after the pane is available.
                changing++;
                RegisterClass(user64, ClassPath, ClassName, ProgId, assemblyName, codeBase, false);
                changing++;
                RegisterClass(user32, ClassPath, ClassName, ProgId, assemblyName, codeBase, false);
                changing++;
                RegisterProgId(user64, ProgIdPath, ClassName, ClassId);
                changing++;
                using (var key = CreateOwnedKey(user64, AddinPath))
                {
                    key.SetValue("FriendlyName", "Office Tools — Дерево переписки");
                    key.SetValue("Description", "Показывает дерево переписки выбранного письма в классическом Outlook.");
                    key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                }
                RequireClosed();
            }
            catch (Exception error)
            {
                var failures = new List<Exception>();
                while (changing > 0)
                {
                    try { previous[--changing].Restore(); }
                    catch (Exception rollbackError) { failures.Add(rollbackError); }
                }
                if (failures.Count == 0)
                    throw;
                failures.Insert(0, error);
                throw new InvalidOperationException("Не удалось установить надстройку и восстановить прежнюю регистрацию.",
                    new AggregateException(failures));
            }
        }

        private static void UninstallCore()
        {
            RequireClosed();
            using (var user64 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var user32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
            {
                if (OwnershipState(user64, user32) == 23)
                    throw new InvalidOperationException("Чужая регистрация оставлена на месте.");
                var previous = new[] {
                    RegistryRegistration.Capture(user64, AddinPath),
                    RegistryRegistration.Capture(user64, ProgIdPath),
                    RegistryRegistration.Capture(user64, ClassPath),
                    RegistryRegistration.Capture(user32, ClassPath),
                    RegistryRegistration.Capture(user64, PaneProgIdPath),
                    RegistryRegistration.Capture(user64, PaneClassPath),
                    RegistryRegistration.Capture(user32, PaneClassPath),
                    RegistryRegistration.Capture(user64, SettingsPath)
                };
                RequireClosed();
                try
                {
                    if (!RemoveRegistrations(user64, user32))
                        throw new InvalidOperationException("Чужая регистрация оставлена на месте.");
                    RequireClosed();
                }
                catch
                {
                    for (int i = previous.Length - 1; i >= 0; i--) previous[i].Restore();
                    throw;
                }
            }
            RequireClosed();
            RemoveDeployedFiles(SettingsFile.GetPath("OutlookAddin"));
        }

        private static void WithRegistrationLock(Action change)
        {
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
            using (var gate = new Mutex(false, @"Global\NikaS.OutlookMailTicker.Addin." + identity.User.Value))
            {
                bool acquired;
                try { acquired = gate.WaitOne(0); }
                catch (AbandonedMutexException) { acquired = true; }
                if (!acquired)
                    throw new InvalidOperationException("Установка или удаление дерева переписки уже выполняется.");
                try { change(); }
                finally { gate.ReleaseMutex(); }
            }
        }

        internal static bool RemoveRegistrations(RegistryKey user64, RegistryKey user32)
        {
            // Stop Outlook discovering the add-in before deleting its COM classes.
            if (!RemoveOwnedKey(user64, AddinPath))
                return false;
            bool removed = RemoveOwnedKey(user64, ProgIdPath);
            removed &= RemoveOwnedKey(user64, ClassPath);
            removed &= RemoveOwnedKey(user32, ClassPath);
            removed &= RemoveOwnedKey(user64, PaneProgIdPath);
            removed &= RemoveOwnedKey(user64, PaneClassPath);
            removed &= RemoveOwnedKey(user32, PaneClassPath);
            removed &= RemoveOwnedKey(user64, SettingsPath);
            return removed;
        }

        private static bool RemoveOwnedKey(RegistryKey root, string path)
        {
            using (var key = root.OpenSubKey(path))
            {
                if (key == null)
                    return true;
                if (!IsOwnedKey(key))
                    return false;
            }

            root.DeleteSubKeyTree(path, false);
            return true;
        }

        private static bool IsOwnedKey(RegistryKey key)
        {
            return string.Equals(key.GetValue(OwnerValue) as string, ClassId, StringComparison.Ordinal);
        }

        internal static void RemoveDeployedFiles(string root)
        {
            if (root == null)
                throw new IOException("Папка локальных данных пользователя недоступна.");
            const FileAttributes unsafeAttributes = FileAttributes.ReparsePoint | FileAttributes.Offline;
            if (new DriveInfo(Path.GetPathRoot(root)).DriveType != DriveType.Fixed)
                throw new IOException("Регистрация снята. Путь к файлам надстройки требует проверки: " + root);
            var ancestors = new Stack<string>();
            for (var directory = new DirectoryInfo(root); directory != null; directory = directory.Parent)
                ancestors.Push(directory.FullName);
            foreach (string ancestor in ancestors)
            {
                FileAttributes? attributes = ReadAttributes(ancestor);
                if (!attributes.HasValue)
                    return;
                if ((attributes.Value & (FileAttributes.Directory | unsafeAttributes)) != FileAttributes.Directory)
                    throw new IOException("Регистрация снята. Путь к файлам надстройки требует проверки: " + root);
            }

            bool skipped = false;
            using (var sha = SHA256.Create())
            {
                foreach (string build in Directory.GetDirectories(root))
                {
                    string hash = Path.GetFileName(build);
                    if (hash.Length != 64 || !IsHexadecimal(hash))
                        continue;
                    FileAttributes? directory = ReadAttributes(build);
                    if (!directory.HasValue)
                        continue;
                    if ((directory.Value & (FileAttributes.Directory | unsafeAttributes)) != FileAttributes.Directory)
                    {
                        skipped = true;
                        continue;
                    }

                    // Both names are owned package files from releases before and after the rename.
                    // Verify each file against the enclosing hash; never remove an unverified file.
                    foreach (string filename in new[] { DllName, LegacyDllName })
                    {
                        string dll = Path.Combine(build, filename);
                        FileAttributes? file = ReadAttributes(dll);
                        if (!file.HasValue)
                            continue;
                        if ((file.Value & (FileAttributes.Directory | unsafeAttributes)) != 0 ||
                            !MatchesHash(dll, hash, sha))
                        {
                            skipped = true;
                            continue;
                        }
                        File.Delete(dll);
                    }

                    if (Directory.GetFileSystemEntries(build).Length == 0)
                        Directory.Delete(build);
                }
            }

            if (Directory.GetFileSystemEntries(root).Length == 0)
                Directory.Delete(root);
            if (skipped)
                throw new IOException("Регистрация снята. Непроверенные файлы оставлены в папке: " + root);
        }

        private static FileAttributes? ReadAttributes(string path)
        {
            try { return File.GetAttributes(path); }
            catch (FileNotFoundException) { return null; }
            catch (DirectoryNotFoundException) { return null; }
        }

        private static bool IsHexadecimal(string value)
        {
            foreach (char character in value)
                if (!Uri.IsHexDigit(character))
                    return false;
            return true;
        }

        private static bool MatchesHash(string path, string expected, HashAlgorithm sha)
        {
            using (var input = File.OpenRead(path))
            {
                string actual = BitConverter.ToString(sha.ComputeHash(input)).Replace("-", "");
                return string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase);
            }
        }

        private static string Deploy(FileStream input, out string assemblyName)
        {
            using (var sha = SHA256.Create())
            {
                AssemblyName assembly = AssemblyName.GetAssemblyName(input.Name);
                if (!string.Equals(assembly.Name, AssemblyIdentity, StringComparison.Ordinal) ||
                    assembly.Version < MinimumPaneAddinVersion)
                    throw new InvalidOperationException(
                        "Файл надстройки Outlook не соответствует комплекту Ленты. Распакуйте архив целиком.");
                assemblyName = assembly.FullName;
                string hash = BitConverter.ToString(sha.ComputeHash(input)).Replace("-", "");
                string directory = SettingsFile.GetPath(Path.Combine("OutlookAddin", hash));
                if (directory == null)
                    throw new IOException("Папка локальных данных пользователя недоступна.");
                OutlookPackageTrust.EnsureLocalDirectory(directory);
                string destination = Path.Combine(directory, DllName);
                FileAttributes? attributes = ReadAttributes(destination);
                if (attributes.HasValue)
                {
                    if ((attributes.Value & (FileAttributes.Directory | FileAttributes.ReparsePoint | FileAttributes.Offline)) != 0)
                        throw new OutlookPackageTrustException();
                    using (var existing = File.OpenRead(destination))
                        if (hash == BitConverter.ToString(sha.ComputeHash(existing)).Replace("-", ""))
                            return destination;
                }

                string staged = destination + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    input.Position = 0;
                    using (var output = File.Open(staged, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                        input.CopyTo(output);
                    if (File.Exists(destination))
                        File.Replace(staged, destination, null);
                    else
                        File.Move(staged, destination);
                    return destination;
                }
                finally
                {
                    if (File.Exists(staged))
                        File.Delete(staged);
                }
            }
        }

        private static void RegisterClass(RegistryKey root, string path, string className, string programId,
            string assembly, string codeBase, bool control)
        {
            using (var key = CreateOwnedKey(root, path))
            using (var progId = key.CreateSubKey("ProgID"))
            using (var server = key.CreateSubKey("InprocServer32"))
            {
                key.SetValue("", className);
                progId.SetValue("", programId);
                server.SetValue("", "mscoree.dll");
                server.SetValue("ThreadingModel", control ? "Apartment" : "Both");
                server.SetValue("Class", className);
                server.SetValue("Assembly", assembly);
                server.SetValue("RuntimeVersion", "v4.0.30319");
                server.SetValue("CodeBase", codeBase);
                if (control)
                {
                    using (key.CreateSubKey("Control")) { }
                    using (key.CreateSubKey(ControlCategory)) { }
                }
            }
        }

        private static void RegisterProgId(RegistryKey root, string path, string className, string classId)
        {
            using (var key = CreateOwnedKey(root, path))
            using (var clsid = key.CreateSubKey("CLSID"))
            {
                key.SetValue("", className);
                clsid.SetValue("", classId);
            }
        }

        private static RegistryKey CreateOwnedKey(RegistryKey root, string path)
        {
            var key = root.CreateSubKey(path);
            try
            {
                key.SetValue(OwnerValue, ClassId);
                return key;
            }
            catch
            {
                key.Dispose();
                throw;
            }
        }

        private sealed class RegistryRegistration
        {
            private readonly RegistryKey root;
            private readonly string path;
            private readonly RegistrySnapshot snapshot;

            private RegistryRegistration(RegistryKey root, string path, RegistrySnapshot snapshot)
            {
                this.root = root;
                this.path = path;
                this.snapshot = snapshot;
            }

            internal static RegistryRegistration Capture(RegistryKey root, string path)
            {
                using (var key = root.OpenSubKey(path))
                {
                    if (key == null)
                        return new RegistryRegistration(root, path, null);
                    if (!IsOwnedKey(key))
                        throw new InvalidOperationException("Обнаружена другая регистрация кнопки Outlook с тем же идентификатором.");
                    return new RegistryRegistration(root, path, new RegistrySnapshot(key));
                }
            }

            internal void Restore()
            {
                root.DeleteSubKeyTree(path, false);
                if (snapshot != null)
                    using (var key = root.CreateSubKey(path))
                        snapshot.WriteTo(key);
            }
        }

        private sealed class RegistrySnapshot
        {
            private readonly Dictionary<string, Tuple<object, RegistryValueKind>> values =
                new Dictionary<string, Tuple<object, RegistryValueKind>>();
            private readonly Dictionary<string, RegistrySnapshot> children = new Dictionary<string, RegistrySnapshot>();

            internal RegistrySnapshot(RegistryKey key)
            {
                foreach (string name in key.GetValueNames())
                    values.Add(name, Tuple.Create(key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames),
                        key.GetValueKind(name)));
                foreach (string name in key.GetSubKeyNames())
                    using (var child = key.OpenSubKey(name))
                        children.Add(name, new RegistrySnapshot(child));
            }

            internal void WriteTo(RegistryKey key)
            {
                foreach (var value in values)
                    key.SetValue(value.Key, value.Value.Item1, value.Value.Item2);
                foreach (var child in children)
                    using (var childKey = key.CreateSubKey(child.Key))
                        child.Value.WriteTo(childKey);
            }
        }
    }
}
