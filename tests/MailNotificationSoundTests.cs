using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OutlookMailTicker;

internal static class MailNotificationSoundTests
{
    internal static void Run()
    {
        CheckCustomWaveFallback();
        CheckPlaybackForNewMail();
    }

    private static void CheckCustomWaveFallback()
    {
        string directory = Path.Combine(Path.GetTempPath(), "ticker-mail-sound-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            string wavePath = Path.Combine(directory, "Почта.wav");
            var options = new TickerOptions
            {
                NewMailSoundChoice = MailNotificationSound.CustomWave,
                NewMailSoundPath = wavePath
            };
            var played = new List<string>();
            bool customPlaybackSucceeds = true;
            Func<string, uint, bool> play = (sound, flags) =>
            {
                played.Add(sound);
                return sound != wavePath || customPlaybackSucceeds;
            };

            MailNotificationSound.PlayForNewMail(true, true, options, play);
            Require(played.SequenceEqual(new[] { MailNotificationSound.DefaultAlias }),
                "A missing WAV should play the Windows mail sound exactly once.");
            Require(options.NewMailSoundChoice == MailNotificationSound.CustomWave && options.NewMailSoundPath == wavePath,
                "The fallback should keep the selected sound and WAV path.");

            played.Clear();
            options.UrgentChoice = "SystemAsterisk";
            MailNotificationSound.PlayForNewMail(true, true, options, play, true);
            Require(played.SequenceEqual(new[] { "SystemAsterisk" }), "Exactly one high-priority notification");
            played.Clear();
            // The fake player only needs a file at the selected path.
            File.WriteAllBytes(wavePath, new byte[0]);
            MailNotificationSound.PlayForNewMail(true, true, options, play);
            Require(played.SequenceEqual(new[] { wavePath }),
                "A restored WAV should be used by itself on the next notification.");

            played.Clear();
            customPlaybackSucceeds = false;
            MailNotificationSound.PlayForNewMail(true, true, options, play);
            Require(played.SequenceEqual(new[] { wavePath, MailNotificationSound.DefaultAlias }),
                "A WAV rejected by the player should request the Windows mail sound exactly once.");

            played.Clear();
            File.Delete(wavePath);
            options.PlayNewMailSound = false;
            MailNotificationSound.PlayForNewMail(true, true, options, play);
            Require(played.Count == 0, "Disabling notifications should suppress the fallback too.");
        }
        finally
        {
            Directory.Delete(directory, true);
        }
    }

    private static void CheckPlaybackForNewMail()
    {
        DateTime scanStartedAt = new DateTime(2026, 12, 10, 12, 0, 0);
        var old = new MailPreview { StoreId = "store", EntryId = "old", Received = scanStartedAt.AddMinutes(-1) };
        var first = new MailPreview { StoreId = "store", EntryId = "first", Received = scanStartedAt.AddSeconds(1) };
        var second = new MailPreview { StoreId = "store", EntryId = "second", Received = scanStartedAt.AddSeconds(2) };
        var options = new TickerOptions { NewMailSoundChoice = "Notification.Default" };
        var played = new List<string>();
        Func<string, uint, bool> play = (sound, flags) =>
        {
            played.Add(sound);
            return true;
        };
        Action<MailPreview[], MailPreview[]> notify = (previous, current) => MailNotificationSound.PlayForNewMail(
            OutlookReader.HasNewUnread(previous, current, scanStartedAt), current.Length > 0, options, play);

        var previousSnapshot = new[] { old };
        var currentSnapshot = new[] { old, first, second };
        notify(null, currentSnapshot);
        Require(played.Count == 0, "The initial snapshot should be silent.");

        notify(previousSnapshot, currentSnapshot);
        Require(played.SequenceEqual(new[] { options.NewMailSoundChoice }),
            "Several new messages in one refresh should request the selected Windows sound once.");

        notify(currentSnapshot, currentSnapshot);
        Require(played.Count == 1, "Refreshing the same unread messages should not repeat the sound.");

        options.PlayNewMailSound = false;
        notify(previousSnapshot, currentSnapshot);
        Require(played.Count == 1, "Disabling notifications should suppress the selected Windows sound.");
    }

    private static void Require(bool expected, string message)
    {
        if (!expected)
            throw new InvalidOperationException(message);
    }
}
