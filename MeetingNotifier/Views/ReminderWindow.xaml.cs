using System.Windows.Threading;
using MeetingNotifier.ViewModels;

namespace MeetingNotifier.Views;

public partial class ReminderWindow : System.Windows.Window
{
    private readonly DispatcherTimer timer = new() { Interval = TimeSpan.FromSeconds(1) };

    public ReminderWindow()
    {
        InitializeComponent();
        MaxHeight = Math.Max(200, System.Windows.SystemParameters.WorkArea.Height - 32);
        timer.Tick += (_, _) =>
        {
            if (DataContext is IEnumerable<ReminderViewModel> reminders)
                foreach (var reminder in reminders) reminder.Refresh();
        };
        Loaded += (_, _) => timer.Start();
        Closed += (_, _) => timer.Stop();
    }

    private void SnoozeButton_Click(object sender, System.Windows.RoutedEventArgs e)
    {
        if (sender is not System.Windows.Controls.Button button || button.DataContext is not ReminderViewModel viewModel) return;
        viewModel.Refresh();
        if (!viewModel.CanSnooze) return;
        button.ContextMenu.PlacementTarget = button;
        button.ContextMenu.IsOpen = true;
    }
}
