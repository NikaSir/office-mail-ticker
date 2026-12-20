using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal static class OneCOfficeSetup
    {
        // Outlook-only installer based on NikaSir/nikas-1c-office v1.4.1 with the shared ribbon group.
        private const string InstallerName = "OfficeLink_Outlook_Setup.exe";
        private const string InstallerHash = "33893e4344527044ba1253463cd4a2998920d8beab73b6c40d116f524950c965";
        private const string Caption = "Кнопка 1С для Outlook";
        private static int installing;

        internal static bool IsInstalling { get { return Volatile.Read(ref installing) != 0; } }

        internal static async void Install(IWin32Window owner)
        {
            if (Interlocked.Exchange(ref installing, 1) != 0)
            {
                MessageBox.Show(owner, "Установка кнопки 1С уже запущена.", Caption,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                string path = Path.Combine(Application.StartupPath, "vendor", "one-c-office", InstallerName);
                if (!File.Exists(path))
                    throw new FileNotFoundException("Установщик 1С отсутствует. Распакуйте ZIP Ленты целиком и повторите установку.");

                if (new OutlookLifecycle().IsRunning() && MessageBox.Show(owner,
                    "Сохраните черновики, закройте классический Outlook и нажмите «ОК», чтобы установить кнопку 1С.",
                    Caption, MessageBoxButtons.OKCancel, MessageBoxIcon.Information) != DialogResult.OK)
                    return;

                InstallerResult result = await Task.Run(() => RunInstaller(path));
                ShowResult(owner, result.Message, result.Icon);
            }
            catch (Exception error)
            {
                if (!(error is IOException) && !(error is Win32Exception) &&
                    !(error is UnauthorizedAccessException) && !(error is SecurityException) &&
                    !(error is CryptographicException) && !(error is InvalidOperationException))
                    throw;
                ShowResult(owner, error.Message, MessageBoxIcon.Error);
            }
            finally
            {
                Interlocked.Exchange(ref installing, 0);
            }
        }

        private static InstallerResult RunInstaller(string path)
        {
            // Hold a read lock from the checksum check through process launch.
            using (var installer = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var sha256 = SHA256.Create())
            {
                string actualHash = BitConverter.ToString(sha256.ComputeHash(installer)).Replace("-", "");
                if (!string.Equals(actualHash, InstallerHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Контрольная сумма установщика 1С отличается от ожидаемой. Распакуйте ZIP Ленты заново.");

                var start = new ProcessStartInfo(path, "install")
                {
                    WorkingDirectory = Path.GetDirectoryName(path),
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8
                };
                using (Process process = Process.Start(start))
                {
                    if (process == null)
                        throw new InvalidOperationException("Не удалось запустить установщик кнопки 1С.");

                    Task<string> output = process.StandardOutput.ReadToEndAsync();
                    Task<string> errors = process.StandardError.ReadToEndAsync();
                    process.WaitForExit();
                    string message = string.Concat(output.GetAwaiter().GetResult(), errors.GetAwaiter().GetResult()).Trim();
                    if (message.Length == 0)
                        message = process.ExitCode == 0 ? "Кнопка 1С установлена. Откройте классический Outlook." :
                            "Установщик кнопки 1С завершился с кодом " + process.ExitCode + ".";
                    MessageBoxIcon icon = process.ExitCode == 0 ? MessageBoxIcon.Information :
                        process.ExitCode == 3 ? MessageBoxIcon.Warning : MessageBoxIcon.Error;
                    return new InstallerResult(message, icon);
                }
            }
        }

        private static void ShowResult(IWin32Window owner, string message, MessageBoxIcon icon)
        {
            var control = owner as Control;
            if (control != null && control.IsDisposed)
                owner = null;
            MessageBox.Show(owner, message, Caption, MessageBoxButtons.OK, icon);
        }

        private sealed class InstallerResult
        {
            internal readonly string Message;
            internal readonly MessageBoxIcon Icon;

            internal InstallerResult(string message, MessageBoxIcon icon)
            {
                Message = message;
                Icon = icon;
            }
        }
    }
}
