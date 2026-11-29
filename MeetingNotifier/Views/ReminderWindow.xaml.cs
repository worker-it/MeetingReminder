namespace MeetingNotifier.Views;

public partial class ReminderWindow : System.Windows.Window
{
    public ReminderWindow() => InitializeComponent();

    private void SnoozeButton_Click(object sender, System.Windows.RoutedEventArgs e)
    {
        SnoozeButton.ContextMenu.PlacementTarget = SnoozeButton;
        SnoozeButton.ContextMenu.IsOpen = true;
    }
}
