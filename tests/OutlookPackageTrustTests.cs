using System;
using System.IO;
using System.Reflection;

internal static class OutlookPackageTrustTests
{
    private const BindingFlags Internal = BindingFlags.NonPublic;
    private const string Exe = "OfficeMailTicker.exe";
    private const string Dll = "OfficeMailTicker.Addin.dll";
    private const string Config = Exe + ".config";
    private const string Manifest = "OfficeMailTicker.integrity";

    internal static void Run()
    {
        MethodInfo openFromTicker = OpenMethod(Exe);
        MethodInfo openFromAddin = OpenMethod(Dll);
        string scratch = Path.Combine(Path.GetTempPath(), "ticker-trust-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(scratch);
        try
        {
            foreach (string name in new[] { Exe, Dll, Config, Manifest })
                File.Copy(Path.GetFullPath(name), Path.Combine(scratch, name));

            string executable = Path.Combine(scratch, Exe);
            string addin = Path.Combine(scratch, Dll);
            using (IDisposable listener = OpenPackage(openFromAddin, executable))
            using (IDisposable installer = OpenPackage(openFromTicker, executable))
            using (FileStream verified = OpenAddin(installer, addin))
            {
                if (verified.Position != 0 || verified.Length == 0)
                    throw new Exception("Verification must preserve a readable stream at the start of the DLL.");
                RequireWriteDenied(executable);
                RequireWriteDenied(Path.Combine(scratch, Config));
                RequireWriteDenied(addin);
            }

            CheckAlteredFile(scratch, Exe, () => OpenPackage(openFromAddin, executable).Dispose());
            CheckAlteredFile(scratch, Config, () => OpenPackage(openFromAddin, executable).Dispose());
            CheckAlteredFile(scratch, Manifest, () => OpenPackage(openFromAddin, executable).Dispose());
            using (IDisposable installer = OpenPackage(openFromTicker, executable))
                CheckAlteredFile(scratch, Dll, () => OpenAddin(installer, addin).Dispose());

            File.Delete(Path.Combine(scratch, Manifest));
            RequireTrustFailure(() => OpenPackage(openFromAddin, executable).Dispose());
        }
        finally { Directory.Delete(scratch, true); }
    }

    private static MethodInfo OpenMethod(string file)
    {
        Type trust = Assembly.LoadFrom(Path.GetFullPath(file)).GetType("OutlookMailTicker.OutlookPackageTrust", true);
        return trust.GetMethod("OpenVerifiedTicker", BindingFlags.Static | Internal);
    }

    private static IDisposable OpenPackage(MethodInfo opener, string executable)
    {
        return (IDisposable)opener.Invoke(null, new object[] { executable });
    }

    private static FileStream OpenAddin(IDisposable package, string path)
    {
        MethodInfo open = package.GetType().GetMethod("OpenVerifiedAddin", BindingFlags.Instance | Internal);
        return (FileStream)open.Invoke(package, new object[] { path });
    }

    private static void CheckAlteredFile(string directory, string name, Action verify)
    {
        string path = Path.Combine(directory, name);
        byte[] original = File.ReadAllBytes(path);
        byte[] altered = (byte[])original.Clone();
        altered[altered.Length - 1] ^= 1;
        try
        {
            File.WriteAllBytes(path, altered);
            RequireTrustFailure(verify);
        }
        finally { File.WriteAllBytes(path, original); }
    }

    private static void RequireTrustFailure(Action verify)
    {
        try { verify(); }
        catch (TargetInvocationException error)
        {
            if (error.InnerException.GetType().Name == "OutlookPackageTrustException")
                return;
            throw;
        }
        throw new Exception("Verification must reject files that do not match the signed manifest.");
    }

    private static void RequireWriteDenied(string file)
    {
        try
        {
            using (File.Open(file, FileMode.Open, FileAccess.Write, FileShare.ReadWrite)) { }
        }
        catch (IOException) { return; }
        throw new Exception("A verified file must be held against writes: " + file);
    }
}
