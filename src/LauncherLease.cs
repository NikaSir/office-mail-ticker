using System;
using System.Diagnostics;
using System.Globalization;
using System.Threading;

namespace OutlookMailTicker
{
    // Private per-launch capability plus live owner identity. It is not a security
    // boundary against arbitrary code running as the same Windows user.
    internal sealed class LauncherLease : IDisposable
    {
        internal const string Prefix = @"Local\OfficeTools.Lifecycle.v2.";
        internal const int RequiredExitCode = 44;
        private Process owner;
        private EventWaitHandle ready, stop;
        private LauncherLease() { }
        internal static LauncherLease Read()
        {
            string token = Take("OFFICE_TOOLS_LIFECYCLE_TOKEN");
            string pidText = Take("OFFICE_TOOLS_LAUNCHER_PID");
            string startText = Take("OFFICE_TOOLS_LAUNCHER_START");
            Guid id; int pid; long start;
            if (!Guid.TryParseExact(token, "N", out id) ||
                !Int32.TryParse(pidText, NumberStyles.None, CultureInfo.InvariantCulture, out pid) || pid <= 0 ||
                !Int64.TryParse(startText, NumberStyles.None, CultureInfo.InvariantCulture, out start) || start <= 0) return null;
            var lease = new LauncherLease();
            try
            {
                lease.owner = Process.GetProcessById(pid);
                using (var child = Process.GetCurrentProcess())
                    if (pid == child.Id || lease.owner.SessionId != child.SessionId ||
                        lease.owner.StartTime.ToUniversalTime().Ticks != start || lease.owner.HasExited)
                        throw new InvalidOperationException("Launcher identity mismatch.");
                // Hold a handle to the exact process, so PID reuse cannot renew a lease.
                var handle = lease.owner.Handle;
                string prefix = Prefix + id.ToString("N");
                lease.ready = EventWaitHandle.OpenExisting(prefix + ".Ready");
                lease.stop = EventWaitHandle.OpenExisting(prefix + ".Stop");
                if (lease.StopRequested) throw new InvalidOperationException("Launcher closed.");
                return lease;
            }
            catch (Exception) { lease.Dispose(); return null; }
        }
        private static string Take(string name)
        {
            string value = Environment.GetEnvironmentVariable(name);
            Environment.SetEnvironmentVariable(name, null);
            return value;
        }
        internal bool StopRequested
        {
            get { try { return stop.WaitOne(0) || owner.HasExited; } catch (Exception) { return true; } }
        }
        internal void SignalReady() { ready.Set(); }
        public void Dispose()
        {
            if (ready != null) ready.Dispose();
            if (stop != null) stop.Dispose();
            if (owner != null) owner.Dispose();
        }
    }
}
