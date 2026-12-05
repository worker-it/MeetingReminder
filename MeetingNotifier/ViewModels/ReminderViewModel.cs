using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using MeetingNotifier.Models;
using MeetingNotifier.Services;
using MeetingNotifier.Localization;
using Microsoft.Extensions.Logging;

namespace MeetingNotifier.ViewModels;

public partial class ReminderViewModel : ObservableObject
{
    private CalendarEvent meeting;
    private readonly ReminderService reminders;
    private readonly ILogger logger;
    private readonly TimeProvider timeProvider;
    private DateTime? displayedNextReminder;
    public event EventHandler? CloseRequested;
    public DateTime Start => meeting.Start;
    public string Subject => meeting.Subject;
    public bool HasTeamsLink => !string.IsNullOrWhiteSpace(meeting.TeamsMeetingUrl);
    public bool CanSnooze => CanSnoozeDuration(1);
    [ObservableProperty] private string timing = "";
    [ObservableProperty] private string nextReminderTiming = "";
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
        var now = timeProvider.GetLocalNow().LocalDateTime;
        var remaining = meeting.Start - now;
        Timing = remaining > TimeSpan.Zero ? Text.Format("StartsIn", FormatCountdown(remaining)) : Text.Format("StartedAt", meeting.Start);
        displayedNextReminder = reminders.NextReminder(meeting, now);
        NextReminderTiming = displayedNextReminder is { } next
            ? Text.Format("NextReminderIn", FormatCountdown(next - now))
            : Text.Get("NoNextReminder");
        OnPropertyChanged(nameof(CanSnooze));
        SnoozeCommand.NotifyCanExecuteChanged();
        SnoozeUntilNextReminderCommand.NotifyCanExecuteChanged();
    }

    public void UpdateMeeting(CalendarEvent updated)
    {
        if (updated.Key != meeting.Key)
            throw new ArgumentException("The updated event must identify the same meeting.", nameof(updated));
        if (ReferenceEquals(updated, meeting)) return;
        meeting = updated;
        OnPropertyChanged(nameof(Subject));
        OnPropertyChanged(nameof(HasTeamsLink));
        Refresh();
    }

    private static string FormatCountdown(TimeSpan remaining)
    {
        var seconds = (long)Math.Ceiling(remaining.TotalSeconds);
        return seconds >= 3600
            ? $"{seconds / 3600}:{seconds % 3600 / 60:00}:{seconds % 60:00}"
            : $"{seconds / 60}:{seconds % 60:00}";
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

    private bool CanSnoozeUntilNextReminder() =>
        displayedNextReminder is { } next &&
        next <= meeting.Start && next > timeProvider.GetLocalNow().LocalDateTime;

    [RelayCommand(CanExecute = nameof(CanSnoozeUntilNextReminder))]
    private void SnoozeUntilNextReminder()
    {
        var now = timeProvider.GetLocalNow().LocalDateTime;
        var next = reminders.NextReminder(meeting, now);
        if (next is null || next != displayedNextReminder || next > meeting.Start)
        {
            Refresh();
            Error = Text.Get("NextReminderUnavailable");
            return;
        }
        reminders.SnoozeUntil(meeting, now, next.Value);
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
