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
    public event EventHandler? CloseRequested;
    public string Subject => meeting.Subject;
    public bool HasTeamsLink => !string.IsNullOrWhiteSpace(meeting.TeamsMeetingUrl);
    [ObservableProperty] private string timing = "";
    [ObservableProperty] private string error = "";

    public ReminderViewModel(CalendarEvent meeting, ReminderService reminders, ILogger logger)
    {
        this.meeting = meeting;
        this.reminders = reminders;
        this.logger = logger;
        Refresh();
    }

    public void Refresh()
    {
        var minutes = (int)Math.Ceiling((meeting.Start - DateTime.Now).TotalMinutes);
        Timing = minutes > 0 ? Text.Format("StartsIn", minutes) : Text.Format("StartedAt", meeting.Start);
    }

    [RelayCommand]
    private void Join()
    {
        try { NotificationService.Join(meeting.TeamsMeetingUrl); }
        catch (Exception ex) { logger.LogError(ex, "Unable to open Teams link."); Error = Text.Get("TeamsError"); }
    }

    [RelayCommand]
    private void Snooze(int minutes)
    {
        reminders.Snooze(meeting, DateTime.Now, minutes);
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
