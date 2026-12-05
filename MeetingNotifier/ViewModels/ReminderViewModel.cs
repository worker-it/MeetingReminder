using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using MeetingNotifier.Models;
using MeetingNotifier.Services;
using MeetingNotifier.Localization;
using Microsoft.Extensions.Logging;

namespace MeetingNotifier.ViewModels;

public partial class ReminderViewModel : ObservableObject
{
    private readonly CalendarEvent meeting;
    private readonly ReminderService reminders;
    private readonly ILogger logger;
    private readonly TimeProvider timeProvider;
    public event EventHandler? CloseRequested;
    public string Subject => meeting.Subject;
    public bool HasTeamsLink => !string.IsNullOrWhiteSpace(meeting.TeamsMeetingUrl);
    public bool CanSnooze => CanSnoozeDuration(1);
    [ObservableProperty] private string timing = "";
    [ObservableProperty] private string error = "";

    public ReminderViewModel(CalendarEvent meeting, ReminderService reminders, ILogger logger, TimeProvider? timeProvider = null)
    {
        this.meeting = meeting;
        this.reminders = reminders;
        this.logger = logger;
        this.timeProvider = timeProvider ?? TimeProvider.System;
        Refresh();
    }

    public void Refresh()
    {
        var minutes = (int)Math.Ceiling((meeting.Start - timeProvider.GetLocalNow().LocalDateTime).TotalMinutes);
        Timing = minutes > 0 ? Text.Format("StartsIn", minutes) : Text.Format("StartedAt", meeting.Start);
        OnPropertyChanged(nameof(CanSnooze));
        SnoozeCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand]
    private void Join()
    {
        try { NotificationService.Join(meeting.TeamsMeetingUrl); }
        catch (Exception ex) { logger.LogError(ex, "Unable to open Teams link."); Error = Text.Get("TeamsError"); }
    }

    private bool CanSnoozeDuration(int minutes) =>
        minutes > 0 && meeting.Start - timeProvider.GetLocalNow().LocalDateTime >= TimeSpan.FromMinutes(minutes);

    [RelayCommand(CanExecute = nameof(CanSnoozeDuration))]
    private void Snooze(int minutes)
    {
        var now = timeProvider.GetLocalNow().LocalDateTime;
        if (minutes <= 0 || meeting.Start - now < TimeSpan.FromMinutes(minutes))
        {
            Refresh();
            Error = Text.Get("SnoozeUnavailable");
            return;
        }
        reminders.Snooze(meeting, now, minutes);
        CloseRequested?.Invoke(this, EventArgs.Empty);
    }

    [RelayCommand]
    private void Dismiss()
    {
        try
        {
            reminders.Dismiss(meeting);
            CloseRequested?.Invoke(this, EventArgs.Empty);
        }
        catch (Exception ex)
        {
            logger.LogError(ex, "Unable to save dismissal.");
            Error = Text.Get("DismissError");
        }
    }
}
