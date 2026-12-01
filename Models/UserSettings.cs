using System;
using System.IO;
using System.Text.Json;

namespace AudioMarkerReview.Models
{
    public sealed class UserSettings
    {
        private const double MinSeekSeconds = 0.01;
        private const double MaxSeekSeconds = 600;
        private static readonly string SettingsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "AudioMarkerReview",
            "settings.json");

        public double SeekSeconds { get; set; } = 5;
        public double ShiftSeekSeconds { get; set; } = 10;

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

        private void Validate()
        {
            if (!IsValidSeekAmount(SeekSeconds) || !IsValidSeekAmount(ShiftSeekSeconds))
                throw new InvalidDataException("Seek amounts must be between 0.01 and 600 seconds.");
        }
    }
}
