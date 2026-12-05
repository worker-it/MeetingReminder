using MeetingNotifier.Models;
using MeetingNotifier.Services;
using MeetingNotifier.ViewModels;
using Microsoft.Extensions.Logging.Abstractions;
using System.Globalization;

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

    [Theory]
    [InlineData(15, 15, true)]
    [InlineData(15, 10, true)]
    [InlineData(5, 10, false)]
    [InlineData(1, 1, true)]
    [InlineData(0, 1, false)]
    [InlineData(-5, 1, false)]
    public void SnoozeChoicesCannotExceedMeetingStart(int remainingMinutes, int duration, bool expected)
    {
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-remainingMinutes)));
        var vm = new ReminderViewModel(Event(), Create(), NullLogger<ReminderViewModel>.Instance, clock);
        Assert.Equal(expected, vm.SnoozeCommand.CanExecute(duration));
        Assert.Equal(remainingMinutes >= 1, vm.CanSnooze);
    }

    [Fact]
    public void SnoozeRechecksDeadlineWhenAnOldChoiceIsExecuted()
    {
        var meeting = Event();
        var service = Create();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-5)));
        var vm = new ReminderViewModel(meeting, service, NullLogger<ReminderViewModel>.Instance, clock);
        bool closed = false;
        vm.CloseRequested += (_, _) => closed = true;
        Assert.True(vm.SnoozeCommand.CanExecute(5));
        clock.Now = clock.Now.AddTicks(1);
        vm.SnoozeCommand.Execute(5);
        Assert.False(closed);
        Assert.False(vm.SnoozeCommand.CanExecute(5));
        Assert.NotEmpty(vm.Error);
        Assert.Single(service.Due([meeting], start.AddMinutes(-5).AddTicks(1)));
    }

    [Fact]
    public void SnoozeMayEndExactlyAtMeetingStart()
    {
        var meeting = Event();
        var service = Create();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-5)));
        var vm = new ReminderViewModel(meeting, service, NullLogger<ReminderViewModel>.Instance, clock);
        bool closed = false;
        vm.CloseRequested += (_, _) => closed = true;
        vm.SnoozeCommand.Execute(5);
        Assert.True(closed);
        Assert.Empty(service.Due([meeting], start.AddTicks(-1)));
        Assert.Single(service.Due([meeting], start));
    }

    [Fact]
    public void NextReminderFollowsConfiguredThresholdsAndMeetingEnd()
    {
        var meeting = Event();
        meeting.End = start.AddMinutes(3);
        var service = Create();
        Assert.Equal(start.AddMinutes(-10), service.NextReminder(meeting, start.AddMinutes(-14)));
        Assert.Equal(start, service.NextReminder(meeting, start.AddSeconds(-1)));
        Assert.Null(service.NextReminder(meeting, start));
        service.Dismiss(meeting);
        Assert.Null(service.NextReminder(meeting, start.AddMinutes(-14)));
    }

    [Fact]
    public void NextReminderTracksConfigurationChangesAndAlreadyTriggeredThresholds()
    {
        Directory.CreateDirectory(directory);
        var config = new ReminderConfiguration { ReminderMinutes = [0, 10, 5] };
        var service = new ReminderService(config, Path.Combine(directory, "state.json"), NullLogger<ReminderService>.Instance);
        var meeting = Event();
        Assert.Single(service.Due([meeting], start.AddMinutes(-10)));
        Assert.Equal(start.AddMinutes(-5), service.NextReminder(meeting, start.AddMinutes(-10)));
        config.ReminderMinutes = [0, 2, 10];
        Assert.Equal(start.AddMinutes(-2), service.NextReminder(meeting, start.AddMinutes(-10)));
        Assert.Equal(start.AddMinutes(-2), service.NextReminder(meeting, start.AddMinutes(-11)));
    }

    [Fact]
    public void SnoozeUntilNextReminderCannotGoPastMeetingStart()
    {
        Directory.CreateDirectory(directory);
        var config = new ReminderConfiguration { ReminderMinutes = [-5] };
        var service = new ReminderService(config, Path.Combine(directory, "state.json"), NullLogger<ReminderService>.Instance);
        var meeting = Event();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddSeconds(-30)));
        var vm = new ReminderViewModel(meeting, service, NullLogger<ReminderViewModel>.Instance, clock);
        Assert.Contains("5:30", vm.NextReminderTiming);
        Assert.False(vm.SnoozeUntilNextReminderCommand.CanExecute(null));
        vm.SnoozeUntilNextReminderCommand.Execute(null);
        Assert.NotEmpty(vm.Error);
        Assert.Single(service.Due([meeting], start.AddMinutes(5)));
    }

    [Fact]
    public void NextReminderShowsPostStartThresholdButSnoozeIsUnavailable()
    {
        var meeting = Event();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(1)));
        var vm = new ReminderViewModel(meeting, Create(), NullLogger<ReminderViewModel>.Instance, clock);
        Assert.Contains("4:00", vm.NextReminderTiming);
        Assert.False(vm.SnoozeUntilNextReminderCommand.CanExecute(null));
        clock.Now = new DateTimeOffset(start.AddMinutes(5));
        vm.Refresh();
        Assert.False(vm.SnoozeUntilNextReminderCommand.CanExecute(null));
        Assert.DoesNotContain(":", vm.NextReminderTiming);
    }

    [Fact]
    public void NextReminderCountdownAndSnoozeUseExactThreshold()
    {
        var meeting = Event();
        var service = Create();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-10).AddSeconds(-30)));
        var vm = new ReminderViewModel(meeting, service, NullLogger<ReminderViewModel>.Instance, clock);
        bool closed = false;
        vm.CloseRequested += (_, _) => closed = true;
        Assert.Contains("10:30", vm.Timing);
        Assert.Contains("0:30", vm.NextReminderTiming);
        Assert.True(vm.SnoozeUntilNextReminderCommand.CanExecute(null));
        vm.SnoozeUntilNextReminderCommand.Execute(null);
        Assert.True(closed);
        Assert.Empty(service.Due([meeting], start.AddMinutes(-10).AddTicks(-1)));
        Assert.Single(service.Due([meeting], start.AddMinutes(-10)));
        Assert.Empty(service.Due([meeting], start.AddMinutes(-10).AddSeconds(1)));
    }

    [Fact]
    public void OpenReminderUsesRefreshedMeetingDetailsAndEndTime()
    {
        var meeting = Event();
        var service = Create();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(1)));
        var vm = new ReminderViewModel(meeting, service, NullLogger<ReminderViewModel>.Instance, clock);
        Assert.Contains("4:00", vm.NextReminderTiming);
        Assert.False(vm.HasTeamsLink);
        var updated = new CalendarEvent
        {
            Id = meeting.Id,
            Start = meeting.Start,
            End = start.AddMinutes(3),
            Subject = "Updated",
            TeamsMeetingUrl = "https://teams.microsoft.com/"
        };
        var changed = new List<string?>();
        vm.PropertyChanged += (_, args) => changed.Add(args.PropertyName);
        vm.UpdateMeeting(updated);
        Assert.Equal("Updated", vm.Subject);
        Assert.True(vm.HasTeamsLink);
        Assert.Contains(nameof(vm.Subject), changed);
        Assert.Contains(nameof(vm.HasTeamsLink), changed);
        Assert.DoesNotContain(":", vm.NextReminderTiming);
    }

    [Fact]
    public void OpenRemindersUpdateIndependentlyAndSnoozeOnlyTheirOwnMeeting()
    {
        var first = Event();
        var second = new CalendarEvent { Id = "456", Subject = "Second", Start = start.AddMinutes(6), End = start.AddHours(1) };
        var service = Create();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-6)));
        Assert.Equal(2, service.Due([first, second], clock.Now.LocalDateTime).Count());
        var firstVm = new ReminderViewModel(first, service, NullLogger<ReminderViewModel>.Instance, clock);
        var secondVm = new ReminderViewModel(second, service, NullLogger<ReminderViewModel>.Instance, clock);
        Assert.True(firstVm.SnoozeCommand.CanExecute(5));
        Assert.True(secondVm.SnoozeCommand.CanExecute(10));

        clock.Now = clock.Now.AddMinutes(2);
        firstVm.Refresh();
        secondVm.Refresh();
        Assert.Contains("4:00", firstVm.Timing);
        Assert.Contains("10:00", secondVm.Timing);
        Assert.Contains("3:00", firstVm.NextReminderTiming);
        Assert.False(firstVm.SnoozeCommand.CanExecute(5));
        Assert.True(secondVm.SnoozeCommand.CanExecute(10));

        firstVm.SnoozeUntilNextReminderCommand.Execute(null);
        Assert.Empty(service.Due([first], start.AddMinutes(-1).AddTicks(-1)));
        Assert.Single(service.Due([first], start.AddMinutes(-1)));
        Assert.Single(service.Due([second], start.AddMinutes(-4)));
    }

    [Fact]
    public void SnoozeUntilNextReminderRejectsStaleDisplayedThreshold()
    {
        var meeting = Event();
        var service = Create();
        var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-10).AddSeconds(-1)));
        var vm = new ReminderViewModel(meeting, service, NullLogger<ReminderViewModel>.Instance, clock);
        bool closed = false;
        vm.CloseRequested += (_, _) => closed = true;
        clock.Now = new DateTimeOffset(start.AddMinutes(-10));
        vm.SnoozeUntilNextReminderCommand.Execute(null);
        Assert.False(closed);
        Assert.NotEmpty(vm.Error);
        Assert.Contains("5:00", vm.NextReminderTiming);
        Assert.Single(service.Due([meeting], start.AddMinutes(-10)));
    }

    [Theory]
    [InlineData("en", "Starts in 10:30", "Next reminder in 0:30", "No further reminders scheduled")]
    [InlineData("fr", "Commence dans 10:30", "Prochain rappel dans 0:30", "Aucun autre rappel prévu")]
    public void CountdownLabelsAreLocalized(string language, string meetingText, string nextText, string noneText)
    {
        var previous = CultureInfo.CurrentUICulture;
        try
        {
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(language);
            var clock = new TestTimeProvider(new DateTimeOffset(start.AddMinutes(-10).AddSeconds(-30)));
            var vm = new ReminderViewModel(Event(), Create(), NullLogger<ReminderViewModel>.Instance, clock);
            Assert.Equal(meetingText, vm.Timing);
            Assert.Equal(nextText, vm.NextReminderTiming);
            clock.Now = new DateTimeOffset(start.AddMinutes(5));
            vm.Refresh();
            Assert.Equal(noneText, vm.NextReminderTiming);
        }
        finally { CultureInfo.CurrentUICulture = previous; }
    }

    private sealed class TestTimeProvider(DateTimeOffset now) : TimeProvider
    {
        public DateTimeOffset Now { get; set; } = now;
        public override DateTimeOffset GetUtcNow() => Now.ToUniversalTime();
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
