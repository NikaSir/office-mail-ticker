using System;
using System.Collections.Generic;
using System.IO;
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
        private static readonly Version MinimumPaneAddinVersion = new Version(1, 0, 10, 0);

        internal static void Install(string executablePath)
        {
            if (!ExperimentalConversation.IsEnabled)
                throw new InvalidOperationException("Дерево переписки доступно только в экспериментальном режиме.");
            WithRegistrationLock(() => InstallCore(executablePath));
        }

        private static void InstallCore(string executablePath)
        {
            using (var package = OutlookPackageTrust.OpenVerifiedTicker(executablePath))
            using (var source = package.OpenVerifiedAddin(Path.Combine(Path.GetDirectoryName(package.ExePath), DllName)))
            using (var user64 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var user32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
            {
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
                    Register(user64, user32, previous, package.ExePath, assemblyName, new Uri(deployed).AbsoluteUri);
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
                    key.SetValue("TickerPath", ticker);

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

        internal static void Uninstall()
        {
            WithRegistrationLock(() =>
            {
                var outlook = new OutlookLifecycle();
                if (outlook.IsRunning())
                    throw new InvalidOperationException("Сохраните черновики, закройте классический Outlook и повторите удаление.");

                using (var user64 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                using (var user32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
                {
                    if (!RemoveRegistrations(user64, user32))
                        throw new InvalidOperationException(
                            "Записи с чужим или отсутствующим маркером владельца и файлы надстройки оставлены на месте.");
                }

                if (outlook.IsRunning())
                    throw new InvalidOperationException(
                        "Регистрация снята. Закройте классический Outlook и повторите удаление, чтобы убрать файлы панели.");
                RemoveDeployedFiles(SettingsFile.GetPath("OutlookAddin"));
            });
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
