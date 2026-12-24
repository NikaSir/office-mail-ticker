using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Microsoft.CSharp.RuntimeBinder;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;

namespace OutlookMailTicker
{
    internal enum OutlookCloseResult { NotRunning, Closed, PendingUser, TimedOut }
    internal enum OutlookOpenResult { Activated, LaunchRequested, ReuseRequested }

    internal sealed class OutlookLifecycle
    {
        private const string AppPathKey = @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE";
        private const string DosDevicePrefix = @"\\?\";
        private const string OutlookFileName = "OUTLOOK.EXE";
        private const string FrameClass = "rctrl_renwnd32";
        private const int InboxFolder = 6;
        private const int MinimizedWindow = 1;
        private const int NormalWindow = 2;
        private const uint WmClose = 0x0010;
        private const uint GwOwner = 4;
        private const int CloseTimeoutMs = 4500;
        private const uint DriveFixed = 3;
        private const uint InvalidFileAttributes = 0xffffffff;
        private const uint TrustNoUI = 2;
        private const uint TrustFile = 1;
        private const uint TrustVerify = 1;
        private const uint TrustClose = 2;
        private const uint TrustCacheOnlyUrlRetrieval = 0x1000;
        private const uint TrustDisableMd2Md4 = 0x2000;
        private const uint CheckMicrosoftApplicationRoot = 0x20000;
        private const uint IgnoreMicrosoftFlightRoot = 0x40000;
        private static readonly Guid AuthenticodeAction = new Guid("00AAC56B-CD44-11D0-8CC2-00C04FC295EE");
        private static readonly char[] InvalidPathPart = { ':', '/', '"', '<', '>', '|', '?', '*' };
        private static readonly HashSet<string> ReservedDosNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "AUX", "CON", "CONIN$", "CONOUT$", "NUL", "PRN",
            "COM0", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "COM¹", "COM²", "COM³",
            "LPT0", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9", "LPT¹", "LPT²", "LPT³"
        };
        private readonly int sessionId;

        internal OutlookLifecycle()
        {
            using (Process current = Process.GetCurrentProcess())
                sessionId = current.SessionId;
        }

        internal bool IsRunning()
        {
            using (Process process = FindOutlook())
                return process != null;
        }

        internal void Launch(Func<bool> stillRequested = null)
        {
            StartRegisteredOutlook(false, stillRequested);
        }

        private bool StartRegisteredOutlook(bool reuseWindow, Func<bool> stillRequested)
        {
            CheckLaunchRequest(stillRequested);
            if (!reuseWindow && IsRunning())
                return true;

            bool foundRegistration = false;
            Win32Exception launchFailure = null;
            foreach (RegisteredPath candidate in RegisteredPaths())
            {
                foundRegistration = true;
                CheckLaunchRequest(stillRequested);
                string path;
                using (FileStream executable = OpenLocalExecutable(candidate, out path))
                {
                    if (executable == null || !IsMicrosoftOutlook(path, executable))
                        continue;

                    // Outlook may have started while its registered executable was being verified.
                    bool running = IsRunning();
                    if (!reuseWindow && running)
                        return true;
                    CheckLaunchRequest(stillRequested);
                    try
                    {
                        using (Process.Start(CreateStartInfo(path, reuseWindow)))
                            return running;
                    }
                    catch (Win32Exception error)
                    {
                        launchFailure = error;
                    }
                }
            }
            CheckLaunchRequest(stillRequested);
            if (launchFailure != null)
                throw new InvalidOperationException("Не удалось запустить проверенный классический Outlook.", launchFailure);
            throw new InvalidOperationException(foundRegistration
                ? "Не удалось подтвердить путь и подпись Microsoft у классического Outlook."
                : "В Windows не зарегистрирован классический Outlook.");
        }

        internal static ProcessStartInfo CreateStartInfo(string path, bool reuseWindow)
        {
            return new ProcessStartInfo
            {
                FileName = path,
                WorkingDirectory = Path.GetDirectoryName(path),
                Arguments = reuseWindow ? "/recycle" : "",
                UseShellExecute = false
            };
        }

        private static void CheckLaunchRequest(Func<bool> stillRequested)
        {
            if (stillRequested != null && !stillRequested())
                throw new OperationCanceledException();
        }

        internal OutlookOpenResult Open(Func<bool> stillRequested = null)
        {
            return ActivateOrReuse(() => IsRunning() && TryActivateRunningExplorer(stillRequested),
                () => StartRegisteredOutlook(true, stillRequested), stillRequested);
        }

        internal static OutlookOpenResult ActivateOrReuse(Func<bool> activate, Func<bool> reuse,
            Func<bool> stillRequested)
        {
            CheckLaunchRequest(stillRequested);
            try
            {
                if (activate())
                    return OutlookOpenResult.Activated;
            }
            catch (COMException)
            {
                // Outlook can refuse Explorer automation even though it can handle its own startup command.
            }
            catch (RuntimeBinderException)
            {
                // Some Outlook builds do not expose all Explorer members through late binding.
            }

            CheckLaunchRequest(stillRequested);
            return reuse() ? OutlookOpenResult.ReuseRequested : OutlookOpenResult.LaunchRequested;
        }

        private static bool TryActivateRunningExplorer(Func<bool> stillRequested)
        {
            object application = OutlookReader.GetRunningApplication();
            if (application == null)
                return false;

            try
            {
                CheckLaunchRequest(stillRequested);
                // Let the Outlook COM server use foreground activation from the menu click.
                AllowForeground(application);
                ActivateExplorer(application, stillRequested);
                return true;
            }
            finally
            {
                OutlookReader.Release(application);
            }
        }

        // User-initiated activation only. Windows remains responsible for foreground policy.
        internal static void AllowForeground(object application)
        {
            if(application!=null&&Marshal.IsComObject(application))CoAllowSetForegroundWindow(application,IntPtr.Zero);
        }

        internal static void ActivateExplorer(object application, Func<bool> stillRequested)
        {
            CheckLaunchRequest(stillRequested);
            object explorer = null;
            object explorers = null;
            object session = null;
            object inbox = null;
            try
            {
                explorer = ((dynamic)application).ActiveExplorer();
                if (explorer == null)
                {
                    explorers = ((dynamic)application).Explorers;
                    if (((dynamic)explorers).Count > 0)
                        explorer = ((dynamic)explorers).Item(1);
                }

                if (explorer == null)
                {
                    session = ((dynamic)application).GetNamespace("MAPI");
                    inbox = ((dynamic)session).GetDefaultFolder(InboxFolder);
                    explorer = ((dynamic)inbox).GetExplorer();
                    CheckLaunchRequest(stillRequested);
                    ((dynamic)explorer).Display();
                }

                CheckLaunchRequest(stillRequested);
                if (((dynamic)explorer).WindowState == MinimizedWindow)
                    ((dynamic)explorer).WindowState = NormalWindow;
                CheckLaunchRequest(stillRequested);
                ((dynamic)explorer).Activate();
            }
            finally
            {
                OutlookReader.Release(explorer);
                OutlookReader.Release(inbox);
                OutlookReader.Release(session);
                OutlookReader.Release(explorers);
            }
        }

        internal OutlookCloseResult Close()
        {
            using (Process process = FindOutlook())
            {
                if (process == null)
                    return OutlookCloseResult.NotRunning;

                try
                {
                    return CloseWindows(process);
                }
                catch (InvalidOperationException)
                {
                    return IsRunning() ? OutlookCloseResult.PendingUser : OutlookCloseResult.Closed;
                }
                catch (Win32Exception)
                {
                    return IsRunning() ? OutlookCloseResult.PendingUser : OutlookCloseResult.Closed;
                }
            }
        }

        private OutlookCloseResult CloseWindows(Process process)
        {
            uint processId = (uint)process.Id;
            var timer = Stopwatch.StartNew();
            bool requestSent = false;
            bool verifiedPath = false;
            IntPtr awaiting = IntPtr.Zero;
            while (!process.HasExited && timer.ElapsedMilliseconds < CloseTimeoutMs)
            {
                if (awaiting == IntPtr.Zero || !IsProcessWindow(awaiting, processId))
                {
                    bool blocked;
                    awaiting = FindFrame(processId, out blocked);
                    if (blocked)
                        return OutlookCloseResult.PendingUser;

                    if (awaiting != IntPtr.Zero && IsProcessWindow(awaiting, processId))
                    {
                        if (!verifiedPath)
                        {
                            if (!IsRegisteredOutlook(process))
                                return OutlookCloseResult.PendingUser;
                            verifiedPath = true;
                            if (timer.ElapsedMilliseconds >= CloseTimeoutMs)
                                return OutlookCloseResult.TimedOut;
                        }
                        if (!IsProcessWindow(awaiting, processId))
                        {
                            awaiting = IntPtr.Zero;
                            continue;
                        }
                        if (!IsWindowEnabled(awaiting))
                            return OutlookCloseResult.PendingUser;
                        // Outlook handles WM_CLOSE through its normal window and draft prompts.
                        if (!PostMessage(awaiting, WmClose, IntPtr.Zero, IntPtr.Zero))
                        {
                            if (process.HasExited)
                                return OutlookCloseResult.Closed;
                            if (IsProcessWindow(awaiting, processId))
                                return OutlookCloseResult.PendingUser;
                            awaiting = IntPtr.Zero;
                        }
                        else
                        {
                            requestSent = true;
                        }
                    }
                }

                int remaining = CloseTimeoutMs - (int)timer.ElapsedMilliseconds;
                if (remaining > 0 && process.WaitForExit(Math.Min(remaining, 125)))
                    return OutlookCloseResult.Closed;
            }

            if (process.HasExited)
                return OutlookCloseResult.Closed;
            return !requestSent || IsProcessWindow(awaiting, processId)
                ? OutlookCloseResult.PendingUser : OutlookCloseResult.TimedOut;
        }

        private Process FindOutlook()
        {
            Process found = null;
            Process[] processes = Process.GetProcessesByName("OUTLOOK");
            try
            {
                foreach (Process process in processes)
                {
                    try
                    {
                        if (process.SessionId == sessionId && IsActive(process))
                        {
                            found = process;
                            break;
                        }
                    }
                    catch (InvalidOperationException)
                    {
                        // This process exited during enumeration.
                    }
                }
            }
            finally
            {
                foreach (Process process in processes)
                    if (process != found)
                        process.Dispose();
            }
            return found;
        }

        private static bool IsActive(Process process)
        {
            try
            {
                return !process.HasExited;
            }
            catch (Win32Exception error)
            {
                const int AccessDenied = 5;
                if (error.NativeErrorCode != AccessDenied)
                    throw;
                // An elevated Outlook in this session is already running.
                return true;
            }
        }

        private static bool IsRegisteredOutlook(Process process)
        {
            string processPath = NormalizeResolvedPath(process.MainModule.FileName);
            string resolved;
            using (FileStream executable = OpenLocalExecutable(new RegisteredPath(processPath, true), out resolved))
            {
                if (executable == null)
                    return false;
                foreach (RegisteredPath candidate in RegisteredPaths())
                    if (MatchesRegisteredPath(candidate, resolved))
                        return IsMicrosoftOutlook(resolved, executable);
                return false;
            }
        }

        private static bool MatchesRegisteredPath(RegisteredPath candidate, string resolvedProcessPath)
        {
            string candidatePath = NormalizeExecutablePath(candidate.Path);
            if (string.Equals(candidatePath, resolvedProcessPath, StringComparison.OrdinalIgnoreCase))
                return candidate.MachineWide || IsStandardOfficePath(candidatePath);

            // Resolve aliases such as an 8.3 registered path before comparing the process image.
            string resolvedCandidate;
            using (FileStream equivalent = OpenLocalExecutable(candidate, out resolvedCandidate))
                return equivalent != null &&
                    string.Equals(resolvedCandidate, resolvedProcessPath, StringComparison.OrdinalIgnoreCase);
        }

        private static IEnumerable<RegisteredPath> RegisteredPaths()
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    string path = ReadAppPath(hive, view);
                    if (!string.IsNullOrWhiteSpace(path) && seen.Add(path))
                        yield return new RegisteredPath(path, hive == RegistryHive.LocalMachine);
                }
            }
        }

        private static string ReadAppPath(RegistryHive hive, RegistryView view)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(AppPathKey))
                    return key == null ? null : key.GetValue(null) as string;
            }
            catch (Exception error)
            {
                if (!IsPathAccessFailure(error))
                    throw;
                return null;
            }
        }

        private static FileStream OpenLocalExecutable(RegisteredPath candidate, out string path)
        {
            path = null;
            FileStream executable = null;
            try
            {
                string location = NormalizeExecutablePath(candidate.Path);
                if (location == null || !IsFixedLocalFile(location))
                    return null;

                // Keep the executable open without sharing writes or deletes through Process.Start.
                executable = new FileStream(location, FileMode.Open, FileAccess.Read, FileShare.Read);
                string finalPath = ResolveFilePath(executable.SafeFileHandle);
                if (finalPath == null || (!candidate.MachineWide && !IsStandardOfficePath(finalPath)) ||
                    GetDriveType(finalPath.Substring(0, 3)) != DriveFixed)
                    return null;

                path = finalPath;
                return executable;
            }
            catch (Exception error)
            {
                if (!IsPathAccessFailure(error))
                    throw;
                return null;
            }
            finally
            {
                if (path == null && executable != null)
                    executable.Dispose();
            }
        }

        private static string NormalizeExecutablePath(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return null;
            string path = raw.Trim();
            if (path.Length >= 2 && path[0] == '"' && path[path.Length - 1] == '"')
                path = path.Substring(1, path.Length - 2);

            // Only DOS drive paths are eligible. Reject UNC, devices, relative paths and alternate streams.
            if (path.Length <= 3 || !IsDriveLetter(path[0]) || path[1] != ':' || path[2] != '\\')
                return null;
            foreach (string part in path.Substring(3).Split('\\'))
            {
                if (part.Length == 0 || part.EndsWith(".", StringComparison.Ordinal) ||
                    part.EndsWith(" ", StringComparison.Ordinal) || part.IndexOfAny(InvalidPathPart) != -1)
                    return null;
                foreach (char character in part)
                    if (character < ' ')
                        return null;
                int extension = part.IndexOf('.');
                string baseName = extension < 0 ? part : part.Substring(0, extension).TrimEnd(' ');
                if (ReservedDosNames.Contains(baseName))
                    return null;
            }
            int fileName = path.LastIndexOf('\\') + 1;
            return path.Substring(fileName).Equals(OutlookFileName, StringComparison.OrdinalIgnoreCase)
                ? path : null;
        }

        private static bool IsDriveLetter(char value)
        {
            return (value >= 'A' && value <= 'Z') || (value >= 'a' && value <= 'z');
        }

        private static bool IsStandardOfficePath(string path)
        {
            foreach (Environment.SpecialFolder root in new[]
                { Environment.SpecialFolder.ProgramFiles, Environment.SpecialFolder.ProgramFilesX86 })
            {
                string folder = Environment.GetFolderPath(root);
                if (!string.IsNullOrEmpty(folder) &&
                    (path.StartsWith(Path.Combine(folder, @"Microsoft Office\"), StringComparison.OrdinalIgnoreCase) ||
                     path.StartsWith(Path.Combine(folder, @"Microsoft Office 15\"), StringComparison.OrdinalIgnoreCase)))
                    return true;
            }
            return false;
        }

        private static bool IsFixedLocalFile(string path)
        {
            if (GetDriveType(path.Substring(0, 3)) != DriveFixed)
                return false;

            // Check directory components first so network-targeting reparse points are never followed.
            int end = path.IndexOf('\\', 3);
            while (end >= 0)
            {
                uint attributes = GetFileAttributes(path.Substring(0, end));
                if (!HasLocalAttributes(attributes) || (attributes & (uint)FileAttributes.Directory) == 0)
                    return false;
                end = path.IndexOf('\\', end + 1);
            }
            uint fileAttributes = GetFileAttributes(path);
            return HasLocalAttributes(fileAttributes) && (fileAttributes & (uint)FileAttributes.Directory) == 0;
        }

        private static bool HasLocalAttributes(uint attributes)
        {
            return attributes != InvalidFileAttributes &&
                (attributes & (uint)(FileAttributes.ReparsePoint | FileAttributes.Offline)) == 0;
        }

        private static string ResolveFilePath(SafeFileHandle file)
        {
            var buffer = new StringBuilder(260);
            uint length = GetFinalPathNameByHandle(file, buffer, (uint)buffer.Capacity, 0);
            if (length >= buffer.Capacity && length <= 32768)
            {
                buffer.Capacity = (int)length;
                length = GetFinalPathNameByHandle(file, buffer, (uint)buffer.Capacity, 0);
            }
            if (length == 0 || length >= buffer.Capacity)
                return null;
            return NormalizeResolvedPath(buffer.ToString());
        }

        private static string NormalizeResolvedPath(string path)
        {
            if (path != null && path.StartsWith(DosDevicePrefix, StringComparison.Ordinal))
                path = path.Substring(DosDevicePrefix.Length);
            return NormalizeExecutablePath(path);
        }

        private static bool IsPathAccessFailure(Exception error)
        {
            return error is IOException || error is UnauthorizedAccessException || error is SecurityException ||
                error is ArgumentException || error is NotSupportedException;
        }

        private static bool IsMicrosoftOutlook(string path, FileStream executable)
        {
            try
            {
                return HasMicrosoftSignature(path, executable.SafeFileHandle) &&
                    string.Equals(FileVersionInfo.GetVersionInfo(path).OriginalFilename,
                        OutlookFileName, StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception error)
            {
                if (!IsPathAccessFailure(error) && !(error is Win32Exception) && !(error is CryptographicException))
                    throw;
                return false;
            }
        }

        private static bool HasMicrosoftSignature(string path, SafeFileHandle handle)
        {
            IntPtr pathBuffer = Marshal.StringToHGlobalUni(path);
            try
            {
                var file = new TrustFileInfo
                {
                    Size = (uint)Marshal.SizeOf(typeof(TrustFileInfo)),
                    Path = pathBuffer,
                    File = handle.DangerousGetHandle()
                };
                IntPtr fileBuffer = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(TrustFileInfo)));
                try
                {
                    Marshal.StructureToPtr(file, fileBuffer, false);
                    var trust = new TrustData
                    {
                        Size = (uint)Marshal.SizeOf(typeof(TrustData)),
                        UIChoice = TrustNoUI,
                        Choice = TrustFile,
                        File = fileBuffer,
                        StateAction = TrustVerify,
                        ProviderFlags = TrustCacheOnlyUrlRetrieval | TrustDisableMd2Md4
                    };
                    Guid action = AuthenticodeAction;
                    try
                    {
                        return WinVerifyTrust(new IntPtr(-1), ref action, ref trust) == 0 &&
                            IsMicrosoftSigner(trust.StateData);
                    }
                    finally
                    {
                        trust.StateAction = TrustClose;
                        WinVerifyTrust(new IntPtr(-1), ref action, ref trust);
                        GC.KeepAlive(handle);
                    }
                }
                finally
                {
                    Marshal.FreeHGlobal(fileBuffer);
                }
            }
            finally
            {
                Marshal.FreeHGlobal(pathBuffer);
            }
        }

        private static bool IsMicrosoftSigner(IntPtr state)
        {
            if (state == IntPtr.Zero)
                return false;
            IntPtr provider = WTHelperProvDataFromStateData(state);
            if (provider == IntPtr.Zero)
                return false;
            IntPtr signer = WTHelperGetProvSignerFromChain(provider, 0, false, 0);
            if (signer == IntPtr.Zero)
                return false;
            var signerInfo = (TrustSigner)Marshal.PtrToStructure(signer, typeof(TrustSigner));
            if (signerInfo.Error != 0 || signerInfo.Chain == IntPtr.Zero ||
                (!HasMicrosoftRoot(signerInfo.Chain, CheckMicrosoftApplicationRoot | IgnoreMicrosoftFlightRoot) &&
                 !HasMicrosoftRoot(signerInfo.Chain, IgnoreMicrosoftFlightRoot)))
                return false;
            IntPtr certificate = WTHelperGetProvCertFromChain(signer, 0);
            if (certificate == IntPtr.Zero)
                return false;
            var certificateInfo = (TrustCertificate)Marshal.PtrToStructure(certificate, typeof(TrustCertificate));
            if (certificateInfo.Context == IntPtr.Zero)
                return false;
            using (var publisher = new X509Certificate2(certificateInfo.Context))
                return string.Equals(publisher.GetNameInfo(X509NameType.SimpleName, false),
                    "Microsoft Corporation", StringComparison.OrdinalIgnoreCase);
        }

        private static bool HasMicrosoftRoot(IntPtr chain, uint flags)
        {
            var parameters = new ChainPolicyParameters
            {
                Size = (uint)Marshal.SizeOf(typeof(ChainPolicyParameters)),
                Flags = flags
            };
            var status = new ChainPolicyStatus { Size = (uint)Marshal.SizeOf(typeof(ChainPolicyStatus)) };
            // CERT_CHAIN_POLICY_MICROSOFT_ROOT matches a Windows-known Microsoft public key.
            return CertVerifyCertificateChainPolicy(new IntPtr(7), chain, ref parameters, ref status) &&
                status.Error == 0;
        }

        private struct RegisteredPath
        {
            internal readonly string Path;
            internal readonly bool MachineWide;

            internal RegisteredPath(string path, bool machineWide)
            {
                Path = path;
                MachineWide = machineWide;
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TrustFileInfo
        {
            internal uint Size;
            internal IntPtr Path;
            internal IntPtr File;
            internal IntPtr KnownSubject;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TrustData
        {
            internal uint Size;
            internal IntPtr PolicyCallbackData;
            internal IntPtr SipClientData;
            internal uint UIChoice;
            internal uint RevocationChecks;
            internal uint Choice;
            internal IntPtr File;
            internal uint StateAction;
            internal IntPtr StateData;
            internal IntPtr URLReference;
            internal uint ProviderFlags;
            internal uint UIContext;
            internal IntPtr SignatureSettings;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TrustSigner
        {
            internal uint Size;
            internal System.Runtime.InteropServices.ComTypes.FILETIME VerifyAsOf;
            internal uint CertificateCount;
            internal IntPtr Certificates;
            internal uint SignerType;
            internal IntPtr Signer;
            internal uint Error;
            internal uint CountersignerCount;
            internal IntPtr Countersigners;
            internal IntPtr Chain;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TrustCertificate
        {
            internal uint Size;
            internal IntPtr Context;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ChainPolicyParameters
        {
            internal uint Size;
            internal uint Flags;
            internal IntPtr Extra;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ChainPolicyStatus
        {
            internal uint Size;
            internal uint Error;
            internal int ChainIndex;
            internal int ElementIndex;
            internal IntPtr Extra;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern uint GetDriveType(string root);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern uint GetFileAttributes(string path);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path, uint length, uint flags);

        [DllImport("ole32.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern int CoAllowSetForegroundWindow([MarshalAs(UnmanagedType.IUnknown)] object server, IntPtr reserved);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern int WinVerifyTrust(IntPtr window, ref Guid action, ref TrustData data);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr WTHelperProvDataFromStateData(IntPtr state);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr WTHelperGetProvSignerFromChain(IntPtr provider, uint signer,
            [MarshalAs(UnmanagedType.Bool)] bool countersigner, uint counterIndex);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr WTHelperGetProvCertFromChain(IntPtr signer, uint certificate);

        [DllImport("crypt32.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CertVerifyCertificateChainPolicy(IntPtr policy, IntPtr chain,
            ref ChainPolicyParameters parameters, ref ChainPolicyStatus status);

        private static IntPtr FindFrame(uint processId, out bool blocked)
        {
            IntPtr visible = IntPtr.Zero;
            IntPtr hidden = IntPtr.Zero;
            bool disabled = false;
            var className = new StringBuilder(128);
            EnumWindows(delegate(IntPtr window, IntPtr ignored)
            {
                if (!IsProcessWindow(window, processId) || GetWindow(window, GwOwner) != IntPtr.Zero)
                    return true;
                className.Clear();
                if (GetClassName(window, className, className.Capacity) == 0 ||
                    !FrameClass.Equals(className.ToString(), StringComparison.OrdinalIgnoreCase))
                    return true;
                if (!IsWindowEnabled(window))
                    disabled = true;
                else if (IsWindowVisible(window))
                {
                    if (visible == IntPtr.Zero)
                        visible = window;
                }
                else if (hidden == IntPtr.Zero)
                    hidden = window;
                return true;
            }, IntPtr.Zero);
            blocked = disabled;
            return visible != IntPtr.Zero ? visible : hidden;
        }

        private static bool IsProcessWindow(IntPtr window, uint processId)
        {
            uint owner;
            return window != IntPtr.Zero && GetWindowThreadProcessId(window, out owner) != 0 && owner == processId;
        }

        [UnmanagedFunctionPointer(CallingConvention.Winapi)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private delegate bool EnumWindowsProc(IntPtr window, IntPtr value);

        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr value);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern IntPtr GetWindow(IntPtr window, uint relation);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder className, int length);

        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowEnabled(IntPtr window);

        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowVisible(IntPtr window);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
    }
}
