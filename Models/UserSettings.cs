using System;
using System.IO;
using System.Text.Json;

namespace AudioMarkerReview.Models
{
    public sealed class UserSettings
    {
        private const double MinSeekSeconds = 0.01;
        private const double MaxSeekSeconds = 600;
        private const double MinZoomPixelsPerSecond = 8;
        private const double MaxZoomPixelsPerSecond = 500;
        private const int DefaultPlaybackSpeedIndex = 6;
        private const int PlaybackSpeedCount = 10;
        private static readonly double[] LegacyPlaybackSpeeds = { 0.5, 0.75, 1.0, 1.25, 1.5, 2.0 };
        private static readonly double[] PlaybackSpeeds = { 0.1, 0.2, 0.3, 0.4, 0.5, 0.75, 1.0, 1.25, 1.5, 2.0 };
        private static readonly string SettingsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "AudioMarkerReview",
            "settings.json");

        public double SeekSeconds { get; set; } = 5;
        public double ShiftSeekSeconds { get; set; } = 10;
        public double ZoomPixelsPerSecond { get; set; } = 60;
        public double Volume { get; set; } = 1;
        public int PlaybackSpeedIndex { get; set; } = DefaultPlaybackSpeedIndex;
        public double? PlaybackSpeed { get; set; }
        public string? LastAudioPath { get; set; }
        public long PlaybackPositionTicks { get; set; }

        public static UserSettings Load()
        {
            if (!File.Exists(SettingsPath))
                return new UserSettings { PlaybackSpeed = 1.0 };

            UserSettings settings = JsonSerializer.Deserialize<UserSettings>(File.ReadAllText(SettingsPath))
                ?? throw new InvalidDataException("The settings file is empty or invalid.");
            if (!settings.PlaybackSpeed.HasValue)
            {
                if (settings.PlaybackSpeedIndex == DefaultPlaybackSpeedIndex)
                    settings.PlaybackSpeed = 1.0;
                else if (settings.PlaybackSpeedIndex >= 0 &&
                         settings.PlaybackSpeedIndex < LegacyPlaybackSpeeds.Length)
                    settings.PlaybackSpeed = LegacyPlaybackSpeeds[settings.PlaybackSpeedIndex];
                else
                    throw new InvalidDataException("The saved playback speed is invalid.");
            }

            settings.PlaybackSpeedIndex = GetPlaybackSpeedIndex(settings.PlaybackSpeed.Value);
            settings.Validate();
            return settings;
        }

        public void Save()
        {
            Validate();
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
            File.WriteAllText(SettingsPath, JsonSerializer.Serialize(this, new JsonSerializerOptions
            {
                WriteIndented = true
            }));
        }

        public static bool IsValidSeekAmount(double seconds) =>
            double.IsFinite(seconds) && seconds >= MinSeekSeconds && seconds <= MaxSeekSeconds;

        public static bool IsValidZoom(double pixelsPerSecond) =>
            double.IsFinite(pixelsPerSecond) &&
            pixelsPerSecond >= MinZoomPixelsPerSecond &&
            pixelsPerSecond <= MaxZoomPixelsPerSecond;

        public static int GetPlaybackSpeedIndex(double speed)
        {
            for (int i = 0; i < PlaybackSpeeds.Length; i++)
                if (Math.Abs(PlaybackSpeeds[i] - speed) < 0.000001)
                    return i;
            return -1;
        }

        private void Validate()
        {
            if (!IsValidSeekAmount(SeekSeconds) || !IsValidSeekAmount(ShiftSeekSeconds) ||
                !IsValidZoom(ZoomPixelsPerSecond) || !double.IsFinite(Volume) ||
                Volume < 0 || Volume > 1 || PlaybackSpeedIndex < 0 ||
                PlaybackSpeedIndex >= PlaybackSpeedCount || !PlaybackSpeed.HasValue ||
                GetPlaybackSpeedIndex(PlaybackSpeed.Value) < 0 || PlaybackPositionTicks < 0)
                throw new InvalidDataException("One or more saved settings are invalid.");
        }
    }
}
