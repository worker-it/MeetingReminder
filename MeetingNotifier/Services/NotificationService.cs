using System.Diagnostics;
using System.Media;
using MeetingNotifier.Models;
using MeetingNotifier.ViewModels;
using MeetingNotifier.Views;
using Microsoft.Extensions.Logging;

namespace MeetingNotifier.Services;

public sealed class NotificationService
{
    private readonly Dictionary<string, ReminderWindow> windows = new();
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
        if (windows.TryGetValue(meeting.Key, out var existing))
        {
            ((ReminderViewModel)existing.DataContext).Refresh();
            if (existing.WindowState == System.Windows.WindowState.Minimized) existing.WindowState = System.Windows.WindowState.Normal;
            existing.Show();
            existing.Activate();
            return;
        }
        var viewModel = new ReminderViewModel(meeting, reminders, logger);
        var window = new ReminderWindow { DataContext = viewModel };
        theme.RegisterWindow(window);
        windows[meeting.Key] = window;
        viewModel.CloseRequested += (_, _) => window.Close();
        window.Closed += (_, _) => windows.Remove(meeting.Key);
        window.Show();
        window.Activate();
    }

    public void CloseAll()
    {
        foreach (var window in windows.Values.ToList()) window.Close();
    }

    public void Reconcile(IEnumerable<string> activeKeys)
    {
        var active = activeKeys.ToHashSet();
        foreach (var pair in windows.ToList())
            if (!active.Contains(pair.Key)) pair.Value.Close();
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
