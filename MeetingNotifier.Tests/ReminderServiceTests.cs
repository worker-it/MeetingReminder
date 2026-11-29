using MeetingNotifier.Models;
using MeetingNotifier.Services;
using Microsoft.Extensions.Logging.Abstractions;

namespace MeetingNotifier.Tests;

public sealed class ReminderServiceTests : IDisposable
{
    private readonly string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
    private readonly DateTime start = new(2026, 11, 25, 10, 0, 0, DateTimeKind.Local);

    private ReminderService Create()
    {
        Directory.CreateDirectory(directory);
        return new ReminderService(new ReminderConfiguration(),
            Path.Combine(directory, "state.json"), NullLogger<ReminderService>.Instance);
    }

    private CalendarEvent Event() => new() { Id = "123", Subject = "Planning", Start = start, End = start.AddHours(1) };

    [Fact]
    public void TriggersOnlyAtConfiguredThresholdsWithoutDuplicates()
    {
        var service = Create();
        var meeting = Event();
        Assert.Empty(service.Due([meeting], start.AddMinutes(-16)));
        Assert.Single(service.Due([meeting, meeting], start.AddMinutes(-15)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(-14).AddSeconds(-1)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(-14)));
        Assert.Single(service.Due([meeting], start.AddMinutes(-10)));
        Assert.Single(service.Due([meeting], start.AddMinutes(-5)));
        Assert.Single(service.Due([meeting], start.AddMinutes(-1)));
        Assert.Single(service.Due([meeting], start));
        Assert.Empty(service.Due([meeting], start.AddMinutes(4)));
        Assert.Single(service.Due([meeting], start.AddMinutes(5)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(6)));
    }

    [Fact]
    public void MissedThresholdsAreGrouped()
    {
        var service = Create();
        var meeting = Event();
        Assert.Single(service.Due([meeting], start.AddMinutes(-6)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(-6)));
        Assert.Single(service.Due([meeting], start.AddMinutes(-1)));
    }

    [Fact]
    public void ChangedSettingsApplyToExistingRemindersWithoutRestart()
    {
        Directory.CreateDirectory(directory);
        var configuration = new ReminderConfiguration { ReminderMinutes = [15] };
        var service = new ReminderService(configuration, Path.Combine(directory, "state.json"), NullLogger<ReminderService>.Instance);
        var meeting = Event();
        Assert.Single(service.Due([meeting], start.AddMinutes(-15)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(-13)));
        configuration.ReminderMinutes = [15, 10, 0, -5];
        Assert.Single(service.Due([meeting], start.AddMinutes(-10)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(-7)));
        Assert.Single(service.Due([meeting], start));
        Assert.Single(service.Due([meeting], start.AddMinutes(5)));
    }

    [Fact]
    public void SnoozeSuppressesThresholdsAndResumesAtDeadline()
    {
        var service = Create();
        var meeting = Event();
        Assert.Single(service.Due([meeting], start.AddMinutes(-6)));
        service.Snooze(meeting, start.AddMinutes(-6), 5);
        Assert.Empty(service.Due([meeting], start.AddMinutes(-5)));
        Assert.Single(service.Due([meeting], start.AddMinutes(-1)));
        Assert.Empty(service.Due([meeting], start.AddSeconds(-30)));
        Assert.Single(service.Due([meeting], start));
        Assert.Empty(service.Due([meeting], start.AddMinutes(1)));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(5)]
    [InlineData(10)]
    [InlineData(15)]
    public void SnoozeTakesPriorityOverAllThresholdsUntilItsDeadline(int minutes)
    {
        var service = Create();
        var meeting = Event();
        var now = start.AddMinutes(-15);
        Assert.Single(service.Due([meeting], now));
        service.Snooze(meeting, now, minutes);
        for (int elapsed = 1; elapsed < minutes; elapsed++)
            Assert.Empty(service.Due([meeting], now.AddMinutes(elapsed)));
        Assert.Empty(service.Due([meeting], now.AddMinutes(minutes).AddTicks(-1)));
        Assert.Single(service.Due([meeting], now.AddMinutes(minutes)));
        Assert.Empty(service.Due([meeting], now.AddMinutes(minutes).AddSeconds(1)));
        Assert.Single(service.Due([meeting], start.AddMinutes(5)));
    }

    [Fact]
    public void SnoozeDoesNotTriggerAfterMeetingEnds()
    {
        var service = Create();
        var meeting = Event();
        meeting.End = start.AddMinutes(3);
        Assert.Single(service.Due([meeting], start));
        service.Snooze(meeting, start, 5);
        Assert.Empty(service.Due([meeting], start.AddMinutes(5)));
    }

    [Fact]
    public void DismissalSurvivesRestartButDoesNotDismissMovedMeeting()
    {
        var service = Create();
        var meeting = Event();
        service.Dismiss(meeting);
        var restarted = Create();
        Assert.Empty(restarted.Due([meeting], start.AddMinutes(-1)));
        Assert.Empty(restarted.Due([meeting], start.AddMinutes(5)));
        meeting.Start = start.AddMinutes(2);
        Assert.Single(restarted.Due([meeting], start.AddMinutes(-1)));
    }

    [Fact]
    public void DoesNotRemindAfterMeetingEnds()
    {
        var meeting = Event();
        meeting.End = start.AddMinutes(5);
        Assert.Empty(Create().Due([meeting], meeting.End));
    }

    public void Dispose()
    {
        if (Directory.Exists(directory)) Directory.Delete(directory, true);
    }
}
