using System.Globalization;
using System.Windows;
using AudioMarkerReview.Models;

namespace AudioMarkerReview
{
    public partial class SettingsWindow : Window
    {
        private readonly UserSettings _currentSettings;

        public UserSettings? Settings { get; private set; }

        public SettingsWindow(UserSettings settings)
        {
            InitializeComponent();
            _currentSettings = settings;
            SeekTextBox.Text = settings.SeekSeconds.ToString("0.##", CultureInfo.InvariantCulture);
            ShiftSeekTextBox.Text = settings.ShiftSeekSeconds.ToString("0.##", CultureInfo.InvariantCulture);
        }

        private void OkButton_Click(object sender, RoutedEventArgs e)
        {
            if (!TryReadAmount(SeekTextBox.Text, out double seekSeconds) ||
                !TryReadAmount(ShiftSeekTextBox.Text, out double shiftSeekSeconds))
            {
                MessageBox.Show(this, "Enter a number between 0.01 and 600 seconds for both values.",
                    "Invalid seek amount", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            Settings = new UserSettings
            {
                SeekSeconds = seekSeconds,
                ShiftSeekSeconds = shiftSeekSeconds,
                ZoomPixelsPerSecond = _currentSettings.ZoomPixelsPerSecond,
                Volume = _currentSettings.Volume,
                PlaybackSpeedIndex = _currentSettings.PlaybackSpeedIndex,
                PlaybackSpeed = _currentSettings.PlaybackSpeed,
                LastAudioPath = _currentSettings.LastAudioPath,
                PlaybackPositionTicks = _currentSettings.PlaybackPositionTicks
            };
            DialogResult = true;
        }

        private static bool TryReadAmount(string text, out double seconds) =>
            double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out seconds) &&
            UserSettings.IsValidSeekAmount(seconds);
    }
}
