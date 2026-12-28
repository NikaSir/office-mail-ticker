using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OutlookMailTicker;

namespace NikaS.OutlookMailTicker.Addin
{
    internal sealed class PaneReadResult
    {
        internal readonly PaneConversation Conversation;
        internal readonly bool CanRetry;

        internal PaneReadResult(PaneConversation conversation, bool canRetry = false)
        {
            Conversation = conversation;
            CanRetry = canRetry;
        }
    }

    internal sealed class PaneWorkerClient : IDisposable
    {
        private const int RequestTimeout = 15000;
        private readonly string executable;
        private readonly SemaphoreSlim pending = new SemaphoreSlim(1);
        private readonly object gate = new object();
        private RunningWorker worker;
        private volatile bool disposed;

        internal PaneWorkerClient(string executable)
        {
            this.executable = executable;
        }

        internal async Task<PaneReadResult> ReadAsync(string entryId, string storeId)
        {
            if (!OutlookPaneProtocol.IsValidId(entryId) || !OutlookPaneProtocol.IsValidId(storeId))
                throw new ArgumentException("The selected Outlook item must have valid identifiers.");
            await pending.WaitAsync().ConfigureAwait(false);
            try
            {
                using (var cancellation = new CancellationTokenSource())
                {
                    CancellationToken token = cancellation.Token;
                    Task<PaneConversation> read = Task.Run(() => Exchange(entryId, storeId, token), token);
                    if (await Task.WhenAny(read, Task.Delay(RequestTimeout, token)).ConfigureAwait(false) == read)
                    {
                        cancellation.Cancel();
                        return new PaneReadResult(await read.ConfigureAwait(false));
                    }

                    cancellation.Cancel();
                    StopWorker();
                    IgnoreFailure(read);
                    return new PaneReadResult(PaneConversation.Message("Outlook не успел загрузить переписку."), true);
                }
            }
            catch (OutlookPackageTrustException error)
            {
                StopWorker();
                return new PaneReadResult(PaneConversation.Message(error.Message));
            }
            catch (Exception error)
            {
                if (!(error is IOException) && !(error is InvalidDataException) && !(error is Win32Exception) &&
                    !(error is InvalidOperationException) && !(error is UnauthorizedAccessException) &&
                    !(error is ArgumentException))
                    throw;
                StopWorker();
                return new PaneReadResult(PaneConversation.Message("Не удалось загрузить переписку через Ленту Outlook."),
                    error is IOException);
            }
            finally
            {
                pending.Release();
            }
        }

        private static void IgnoreFailure(Task task)
        {
            task.ContinueWith(fault => GC.KeepAlive(fault.Exception), TaskContinuationOptions.OnlyOnFaulted);
        }

        private PaneConversation Exchange(string entryId, string storeId, CancellationToken token)
        {
            Process active = GetOrStartWorker(token);
            if (active == null)
                return PaneConversation.Message("Панель переписки закрыта.");
            token.ThrowIfCancellationRequested();
            OutlookPaneProtocol.WriteRequest(active.StandardInput.BaseStream, entryId, storeId, OutlookPaneProtocol.ReceiptVersion);
            PaneConversation result = OutlookPaneProtocol.ReadConversation(active.StandardOutput.BaseStream, OutlookPaneProtocol.ReceiptVersion);
            if (result == null)
                throw new EndOfStreamException();
            return result;
        }

        private Process GetOrStartWorker(CancellationToken token)
        {
            lock (gate)
            {
                if (disposed)
                    return null;
                token.ThrowIfCancellationRequested();
                if (worker != null)
                    return worker.Process;
            }

            // File verification and process startup must leave the stop lock available to the timeout.
            RunningWorker started = StartWorker(token);
            lock (gate)
            {
                if (!disposed && !token.IsCancellationRequested)
                {
                    worker = started;
                    return started.Process;
                }
            }
            started.Dispose();
            token.ThrowIfCancellationRequested();
            return null;
        }

        private RunningWorker StartWorker(CancellationToken token)
        {
            var package = OutlookPackageTrust.OpenVerifiedTicker(executable);
            try
            {
                string arguments;
                using (Process outlook = Process.GetCurrentProcess())
                    arguments = OutlookPaneProtocol.WorkerSwitch + " " + outlook.Id.ToString(CultureInfo.InvariantCulture);
                var start = new ProcessStartInfo(package.ExePath, arguments)
                {
                    WorkingDirectory = Path.GetDirectoryName(package.ExePath),
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardInput = true,
                    RedirectStandardOutput = true
                };
                token.ThrowIfCancellationRequested();
                Process child = Process.Start(start);
                if (child == null)
                    throw new InvalidOperationException("The Outlook pane worker could not start.");
                return new RunningWorker(child, package);
            }
            catch
            {
                package.Dispose();
                throw;
            }
        }

        private void StopWorker()
        {
            RunningWorker active;
            lock (gate)
            {
                active = worker;
                worker = null;
            }

            if (active != null)
                active.Dispose();
        }

        private sealed class RunningWorker : IDisposable
        {
            internal readonly Process Process;
            private readonly OutlookPackageTrust.VerifiedTicker package;

            internal RunningWorker(Process process, OutlookPackageTrust.VerifiedTicker package)
            {
                Process = process;
                this.package = package;
            }

            public void Dispose()
            {
                using (package)
                using (Process)
                {
                    try
                    {
                        if (!Process.HasExited)
                            Process.Kill();
                    }
                    catch (InvalidOperationException) { }
                    catch (Win32Exception) { }
                }
            }
        }

        public void Dispose()
        {
            // Reject queued work immediately without waiting for process startup on Outlook's UI thread.
            disposed = true;
            Task.Run((Action)StopWorker);
        }
    }
}
