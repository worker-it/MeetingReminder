using System.Windows.Threading;
using MeetingNotifier.ViewModels;

namespace MeetingNotifier.Views;

public partial class ReminderWindow : System.Windows.Window
{
    private readonly DispatcherTimer timer = new() { Interval = TimeSpan.FromSeconds(1) };

    public ReminderWindow()
    {
        InitializeComponent();
        timer.Tick += (_, _) => (DataContext as ReminderViewModel)?.Refresh();
        Loaded += (_, _) => timer.Start();
        Closed += (_, _) => timer.Stop();
    }

    private void SnoozeButton_Click(object sender, System.Windows.RoutedEventArgs e)
    {
        if (DataContext is not ReminderViewModel viewModel) return;
        viewModel.Refresh();
        if (!viewModel.CanSnooze) return;
        SnoozeButton.ContextMenu.PlacementTarget = SnoozeButton;
        SnoozeButton.ContextMenu.IsOpen = true;
    }
}
