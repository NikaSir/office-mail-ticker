using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace OutlookMailTicker
{
    internal sealed class OutlookPackageTrustException : InvalidOperationException
    {
        internal OutlookPackageTrustException(Exception cause = null) : base(
            "Не удалось подтвердить подлинность комплекта Ленты Outlook. Распакуйте подлинный ZIP целиком и переустановите дерево переписки.",
            cause) { }
    }

    internal static class OutlookPackageTrust
    {
        private const string TickerName = "OfficeMailTicker.exe";
        private const string ManifestName = "OfficeMailTicker.integrity";
        private const string PublicKeyResource = "OutlookMailTicker.PackagePublicKey";
        private const int HashSize = 32;
        private const int SignatureSize = 384;
        private static readonly byte[] Marker = Encoding.ASCII.GetBytes("OMTSEC01");

        internal static VerifiedTicker OpenVerifiedTicker(string path)
        {
            FileStream executable = null;
            FileStream configuration = null;
            try
            {
                string fullPath = GetLocalPath(path);
                if (!string.Equals(Path.GetFileName(fullPath), TickerName, StringComparison.OrdinalIgnoreCase))
                    throw new OutlookPackageTrustException();
                string directory = Path.GetDirectoryName(fullPath);
                PackageHashes hashes = ReadManifest(Path.Combine(directory, ManifestName));
                executable = OpenWithHash(fullPath, hashes.Executable);
                configuration = OpenWithHash(fullPath + ".config", hashes.Configuration);
                return new VerifiedTicker(executable, configuration, hashes.Addin);
            }
            catch (Exception error)
            {
                if (configuration != null)
                    configuration.Dispose();
                if (executable != null)
                    executable.Dispose();
                if (!IsVerificationError(error))
                    throw;
                throw new OutlookPackageTrustException(error);
            }
        }

        private static PackageHashes ReadManifest(string path)
        {
            int payloadLength = Marker.Length + 3 * HashSize;
            byte[] payload;
            byte[] signature;
            using (var stream = OpenLocalFile(path))
            using (var reader = new BinaryReader(stream))
            {
                if (stream.Length != payloadLength + SignatureSize)
                    throw new OutlookPackageTrustException();
                payload = reader.ReadBytes(payloadLength);
                signature = reader.ReadBytes(SignatureSize);
            }
            if (!payload.Take(Marker.Length).SequenceEqual(Marker))
                throw new OutlookPackageTrustException();

            using (Stream key = typeof(OutlookPackageTrust).Assembly.GetManifestResourceStream(PublicKeyResource))
            {
                if (key == null)
                    throw new OutlookPackageTrustException();
                using (var reader = new StreamReader(key, Encoding.ASCII))
                using (var rsa = new RSACng())
                {
                    var parameters = new RSAParameters
                    {
                        Modulus = Convert.FromBase64String(reader.ReadLine()),
                        Exponent = Convert.FromBase64String(reader.ReadLine())
                    };
                    rsa.ImportParameters(parameters);
                    if (rsa.KeySize != SignatureSize * 8 ||
                        !rsa.VerifyData(payload, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))
                        throw new OutlookPackageTrustException();
                }
            }
            return new PackageHashes(
                payload.Skip(Marker.Length).Take(HashSize).ToArray(),
                payload.Skip(Marker.Length + HashSize).Take(HashSize).ToArray(),
                payload.Skip(Marker.Length + 2 * HashSize).Take(HashSize).ToArray());
        }

        private static FileStream OpenWithHash(string path, byte[] expected)
        {
            FileStream stream = OpenLocalFile(path);
            try
            {
                using (var sha = SHA256.Create())
                    if (!sha.ComputeHash(stream).SequenceEqual(expected))
                        throw new OutlookPackageTrustException();
                stream.Position = 0;
                return stream;
            }
            catch
            {
                stream.Dispose();
                throw;
            }
        }

        private static FileStream OpenLocalFile(string path)
        {
            string fullPath = GetLocalPath(path);
            ValidateLocalComponents(fullPath, false);
            var file = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read);
            try
            {
                var target = new StringBuilder(32768);
                uint length = GetFinalPathNameByHandle(file.SafeFileHandle, target, (uint)target.Capacity, 0);
                const string prefix = @"\\?\";
                if (length == 0 || length >= target.Capacity ||
                    !string.Equals(target.ToString(), prefix + fullPath, StringComparison.OrdinalIgnoreCase))
                    throw new OutlookPackageTrustException();
                return file;
            }
            catch
            {
                file.Dispose();
                throw;
            }
        }

        internal static void EnsureLocalDirectory(string path)
        {
            string fullPath = GetLocalPath(path);
            ValidateLocalComponents(fullPath, true);
            Directory.CreateDirectory(fullPath);
            ValidateLocalComponents(fullPath, false);
        }

        private static string GetLocalPath(string path)
        {
            if (string.IsNullOrEmpty(path) || path.Length < 4 || path[1] != ':' || path[2] != '\\' ||
                path.IndexOf(':', 2) >= 0)
                throw new OutlookPackageTrustException();
            string fullPath = Path.GetFullPath(path);
            if (new DriveInfo(Path.GetPathRoot(fullPath)).DriveType != DriveType.Fixed)
                throw new OutlookPackageTrustException();
            return fullPath;
        }

        private static void ValidateLocalComponents(string fullPath, bool allowMissing)
        {
            int separator = fullPath.IndexOf('\\', 3);
            while (separator >= 0)
            {
                CheckAttributes(fullPath.Substring(0, separator), allowMissing);
                separator = fullPath.IndexOf('\\', separator + 1);
            }
            CheckAttributes(fullPath, allowMissing);
        }

        private static void CheckAttributes(string path, bool allowMissing)
        {
            try
            {
                if ((File.GetAttributes(path) & (FileAttributes.ReparsePoint | FileAttributes.Offline)) != 0)
                    throw new OutlookPackageTrustException();
            }
            catch (FileNotFoundException) { if (!allowMissing) throw; }
            catch (DirectoryNotFoundException) { if (!allowMissing) throw; }
        }

        private static bool IsVerificationError(Exception error)
        {
            return error is IOException || error is UnauthorizedAccessException || error is CryptographicException ||
                error is ArgumentException || error is FormatException || error is SecurityException ||
                error is NotSupportedException;
        }

        private sealed class PackageHashes
        {
            internal readonly byte[] Executable;
            internal readonly byte[] Addin;
            internal readonly byte[] Configuration;

            internal PackageHashes(byte[] executable, byte[] addin, byte[] configuration)
            {
                Executable = executable;
                Addin = addin;
                Configuration = configuration;
            }
        }

        internal sealed class VerifiedTicker : IDisposable
        {
            private readonly FileStream executable;
            private readonly FileStream configuration;
            private readonly byte[] addinHash;

            internal VerifiedTicker(FileStream executable, FileStream configuration, byte[] addinHash)
            {
                this.executable = executable;
                this.configuration = configuration;
                this.addinHash = addinHash;
            }

            internal string ExePath { get { return executable.Name; } }

            internal FileStream OpenVerifiedAddin(string path)
            {
                try { return OpenWithHash(path, addinHash); }
                catch (Exception error)
                {
                    if (!IsVerificationError(error))
                        throw;
                    throw new OutlookPackageTrustException(error);
                }
            }

            public void Dispose()
            {
                configuration.Dispose();
                executable.Dispose();
            }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path,
            uint capacity, uint flags);
    }
}
