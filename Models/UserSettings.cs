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
        private const int PlaybackSpeedCount = 6;
        private static readonly string SettingsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "AudioMarkerReview",
            "settings.json");

        public double SeekSeconds { get; set; } = 5;
        public double ShiftSeekSeconds { get; set; } = 10;
        public double ZoomPixelsPerSecond { get; set; } = 60;
        public double Volume { get; set; } = 1;
        public int PlaybackSpeedIndex { get; set; } = 2;
        public string? LastAudioPath { get; set; }
        public long PlaybackPositionTicks { get; set; }

        public static UserSettings Load()
        {
            if (!File.Exists(SettingsPath)) return new UserSettings();

            UserSettings settings = JsonSerializer.Deserialize<UserSettings>(File.ReadAllText(SettingsPath))
                ?? throw new InvalidDataException("The settings file is empty or invalid.");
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

        private void Validate()
        {
            if (!IsValidSeekAmount(SeekSeconds) || !IsValidSeekAmount(ShiftSeekSeconds) ||
                !IsValidZoom(ZoomPixelsPerSecond) || !double.IsFinite(Volume) ||
                Volume < 0 || Volume > 1 || PlaybackSpeedIndex < 0 ||
                PlaybackSpeedIndex >= PlaybackSpeedCount || PlaybackPositionTicks < 0)
                throw new InvalidDataException("One or more saved settings are invalid.");
        }
    }
}
