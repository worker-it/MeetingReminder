using System.Diagnostics;
using System.Media;
using System.Collections.ObjectModel;
using MeetingNotifier.Models;
using MeetingNotifier.ViewModels;
using MeetingNotifier.Views;
using Microsoft.Extensions.Logging;

namespace MeetingNotifier.Services;

public sealed class NotificationService
{
    private readonly Dictionary<string, ReminderViewModel> displayed = new();
    private readonly ObservableCollection<ReminderViewModel> items = new();
    private ReminderWindow? window;
    private readonly ReminderService reminders;
    private readonly ConfigurationService configuration;
    private readonly ThemeService theme;
    private readonly ILogger<NotificationService> logger;

    public NotificationService(ReminderService reminders, ConfigurationService configuration, ThemeService theme, ILogger<NotificationService> logger)
    {
        this.reminders = reminders;
        this.configuration = configuration;
        this.theme = theme;
        this.logger = logger;
    }

    public void Show(CalendarEvent meeting)
    {
        if (configuration.Configuration.PlaySound) SystemSounds.Exclamation.Play();
        var key = meeting.Key;
        if (displayed.TryGetValue(key, out var existing))
        {
            existing.UpdateMeeting(meeting);
            existing.Refresh();
        }
        else
        {
            var viewModel = new ReminderViewModel(meeting, reminders, logger);
            displayed.Add(key, viewModel);
            int index = 0;
            while (index < items.Count && items[index].Start <= meeting.Start) index++;
            items.Insert(index, viewModel);
            viewModel.CloseRequested += (_, _) => Remove(key);
        }

        if (window is null)
        {
            window = new ReminderWindow { DataContext = items };
            theme.RegisterWindow(window);
            window.Closed += (_, _) =>
            {
                window = null;
                displayed.Clear();
                items.Clear();
            };
        }
        if (window.WindowState == System.Windows.WindowState.Minimized) window.WindowState = System.Windows.WindowState.Normal;
        window.Show();
        window.Activate();
    }

    public void CloseAll()
    {
        window?.Close();
    }

    public void Reconcile(IEnumerable<CalendarEvent> meetings)
    {
        var active = meetings.ToDictionary(meeting => meeting.Key);
        foreach (var pair in displayed.ToList())
        {
            if (active.TryGetValue(pair.Key, out var meeting))
                pair.Value.UpdateMeeting(meeting);
            else
                Remove(pair.Key);
        }
    }

    private void Remove(string key)
    {
        if (!displayed.Remove(key, out var viewModel)) return;
        items.Remove(viewModel);
        if (items.Count == 0) window?.Close();
    }

    public static void Join(string? url)
    {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps ||
            !(uri.Host.Equals("teams.microsoft.com", StringComparison.OrdinalIgnoreCase) ||
              uri.Host.EndsWith(".teams.microsoft.com", StringComparison.OrdinalIgnoreCase) ||
              uri.Host.Equals("teams.live.com", StringComparison.OrdinalIgnoreCase) ||
              uri.Host.EndsWith(".teams.live.com", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("The meeting link is not a trusted Teams HTTPS address.");
        Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
    }
}
