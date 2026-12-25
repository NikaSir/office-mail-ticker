using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.InteropServices;

namespace OutlookMailTicker
{
    internal static class MailNotificationSound
    {
        internal const string DefaultAlias = "MailBeep";
        internal const string CustomWave = "CustomWave";

        private const uint Asynchronous = 0x0001;
        private const uint NoDefault = 0x0002;
        private const uint Alias = 0x00010000;
        private const uint FileName = 0x00020000;
        private const uint SystemAudio = 0x00200000;
        private const uint PlaybackFlags = Asynchronous | NoDefault | SystemAudio;

        private static readonly Func<string, uint, bool> PlayWindowsSound =
            (soundName, flags) => PlaySound(soundName, IntPtr.Zero, flags);

        internal sealed class Choice
        {
            internal readonly string Value;
            internal readonly string Label;

            internal Choice(string value, string label)
            {
                Value = value;
                Label = label;
            }

            public override string ToString() { return Label; }
        }

        internal static readonly ReadOnlyCollection<Choice> Choices = Array.AsReadOnly(new[]
        {
            new Choice(DefaultAlias, "Новое письмо Windows"),
            new Choice("Notification.Default", "Уведомление Windows"),
            new Choice("Notification.IM", "Мгновенное сообщение Windows"),
            new Choice("Notification.Reminder", "Напоминание Windows"),
            new Choice("SystemAsterisk", "Сведения Windows"),
            new Choice("NewMail.wav", "Новое письмо • Office Tools"),
            new Choice("UrgentMail.wav", "Важное письмо • Office Tools"),
            new Choice("MeetingReminder.wav", "Напоминание • Office Tools"),
            new Choice("MeetingNow.wav", "Начало встречи • Office Tools"),
            new Choice("Silent", "Без звука"),
            new Choice(CustomWave, "Свой WAV-файл")
        });

        internal static string NormalizeChoice(string value)
        {
            foreach (Choice choice in Choices)
                if (string.Equals(value, choice.Value, StringComparison.OrdinalIgnoreCase))
                    return choice.Value;
            return DefaultAlias;
        }

        internal static bool IsLocalWavePath(string path)
        {
            if (string.IsNullOrEmpty(path) || path.Length < 7 || path[1] != ':' ||
                (path[2] != '\\' && path[2] != '/') || path.IndexOf(':', 2) >= 0 ||
                !path.EndsWith(".wav", StringComparison.OrdinalIgnoreCase))
                return false;

            char drive = char.ToUpperInvariant(path[0]);
            if (drive < 'A' || drive > 'Z')
                return false;

            for (int index = 3; index < path.Length; index++)
            {
                char character = path[index];
                if (char.IsControl(character) || "*?<>|\"".IndexOf(character) >= 0)
                    return false;
            }
            return true;
        }

        internal static bool Play(string choice, string wavePath)
        {
            return PlaySelectedSound(NormalizeChoice(choice), wavePath, PlayWindowsSound);
        }

        internal static void PlayForNewMail(bool newMail, bool hasMessages, TickerOptions options,
            Func<string, uint, bool> playSound = null, bool urgent = false)
        {
            if (!newMail || !hasMessages || !options.PlayNewMailSound)
                return;

            bool separate = urgent && !string.IsNullOrEmpty(options.UrgentChoice);
            string choice = NormalizeChoice(separate ? options.UrgentChoice : options.NewMailSoundChoice);
            var play = playSound ?? PlayWindowsSound;
            if (!PlaySelectedSound(choice, separate ? options.UrgentPath : options.NewMailSoundPath, play) && (choice == CustomWave || choice.EndsWith(".wav", StringComparison.Ordinal)))
                play(DefaultAlias, PlaybackFlags | Alias);
        }

        private static bool PlaySelectedSound(string choice, string wavePath, Func<string, uint, bool> playSound)
        {
            if (choice == "Silent") return true;
            if (choice.EndsWith(".wav", StringComparison.Ordinal))
                wavePath = OfficeSoundPreview.Preset(choice);
            else if (choice != CustomWave)
                return playSound(choice, PlaybackFlags | Alias);

            return IsLocalWavePath(wavePath) && File.Exists(wavePath) &&
                playSound(wavePath, PlaybackFlags | FileName);
        }

        [DllImport("winmm.dll", EntryPoint = "PlaySoundW", CharSet = CharSet.Unicode, ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PlaySound(string soundName, IntPtr module, uint flags);
    }
}

namespace OutlookMailTicker
{
    using System.Text;
    using Microsoft.Win32;
    using Forms = System.Windows.Forms;
    // Preview uses a private MCI waveaudio device, not PlaySound's process-wide
    // notification channel. Closing the preview cannot cancel a real notification.
    internal sealed class OfficeSoundPreview : IDisposable
    {
        private readonly string alias = "otpreview" + Guid.NewGuid().ToString("N");
        private readonly Forms.Timer timer = new Forms.Timer { Interval = 100 };
        private bool opened;
        internal event Action Changed;
        internal bool Active { get { return opened; } }
        internal OfficeSoundPreview() { timer.Tick += delegate { Poll(); }; }
        internal static string Preset(string name)
        {
            if (name != "NewMail.wav" && name != "UrgentMail.wav" && name != "MeetingReminder.wav" && name != "MeetingNow.wav") return null;
            var docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            return string.IsNullOrEmpty(docs) ? null : Path.Combine(docs, "Office Tools", "Sound", name);
        }
        internal static string WindowsWave(string name)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(@"AppEvents\Schemes\Apps\.Default\" + name + @"\.Current"))
                {
                    var path = key == null ? null : key.GetValue(null) as string;
                    return string.IsNullOrEmpty(path) ? null : Environment.ExpandEnvironmentVariables(path);
                }
            }
            catch { return null; }
        }
        internal bool Play(string path)
        {
            Stop();
            if (string.IsNullOrEmpty(path) || path.IndexOf('"') >= 0 || path.IndexOf('\r') >= 0 || path.IndexOf('\n') >= 0 ||
                !Path.IsPathRooted(path) || !string.Equals(Path.GetExtension(path), ".wav", StringComparison.OrdinalIgnoreCase) || !File.Exists(path)) return false;
            if (Command("open \"" + path + "\" type waveaudio alias " + alias) != 0) return false;
            opened = true;
            if (Command("play " + alias + " from 0") != 0) { Stop(); return false; }
            timer.Start(); if (Changed != null) Changed(); return true;
        }
        private void Poll()
        {
            var result = new StringBuilder(32);
            if (Mci("status " + alias + " mode", result, result.Capacity, IntPtr.Zero) != 0 ||
                !String.Equals(result.ToString(), "playing", StringComparison.OrdinalIgnoreCase)) Stop();
        }
        internal void Stop()
        {
            timer.Stop();
            if (!opened) return;
            Command("stop " + alias); Command("close " + alias); opened = false; if (Changed != null) Changed();
        }
        private static uint Command(string value) { return Mci(value, null, 0, IntPtr.Zero); }
        [DllImport("winmm.dll", EntryPoint="mciSendStringW", CharSet=CharSet.Unicode, ExactSpelling=true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern uint Mci(string command, StringBuilder response, int length, IntPtr callback);
        public void Dispose() { Stop(); timer.Dispose(); }
    }
}
