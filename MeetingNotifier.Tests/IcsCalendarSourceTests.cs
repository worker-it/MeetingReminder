using System.Net;
using System.Net.Http;
using System.Text;
using MeetingNotifier.Models;
using MeetingNotifier.Services;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace MeetingNotifier.Tests;

public sealed class IcsCalendarSourceTests
{
    private static readonly DateTime Now = new DateTime(2026, 11, 25, 14, 0, 0, DateTimeKind.Utc).ToLocalTime();
    private const string Calendar = """
        BEGIN:VCALENDAR
        VERSION:2.0
        PRODID:-//MeetingNotifier tests//EN
        BEGIN:VEVENT
        UID:series
        DTSTART:20261124T150000Z
        DTEND:20261124T160000Z
        RRULE:FREQ=DAILY;COUNT=4
        SUMMARY:Daily
        DESCRIPTION:Join https://teams.microsoft.com/l/meetup-join/test
        END:VEVENT
        BEGIN:VEVENT
        UID:series
        RECURRENCE-ID:20261125T150000Z
        DTSTART:20261125T153000Z
        DTEND:20261125T160000Z
        SUMMARY:Moved
        END:VEVENT
        BEGIN:VEVENT
        UID:another
        DTSTART;TZID=America/New_York:20261125T103000
        DTEND;TZID=America/New_York:20261125T110000
        SUMMARY:Parallel
        END:VEVENT
        BEGIN:VEVENT
        UID:cancelled
        DTSTART:20261125T154500Z
        DTEND:20261125T160000Z
        STATUS:CANCELLED
        SUMMARY:Cancelled
        END:VEVENT
        END:VCALENDAR
        """;

    [Fact]
    public void ExpandsMovedRecurrencesAndKeepsSimultaneousEvents()
    {
        var events = IcsCalendarSource.Parse(Calendar, Now, Now.AddHours(2));
        Assert.Equal(2, events.Count);
        Assert.Contains(events, e => e.Subject == "Moved" && e.Start.ToUniversalTime() == new DateTime(2026, 11, 25, 15, 30, 0, DateTimeKind.Utc));
        Assert.Contains(events, e => e.Subject == "Parallel" && e.Start.ToUniversalTime() == new DateTime(2026, 11, 25, 15, 30, 0, DateTimeKind.Utc));
    }

    [Fact]
    public void ExpandsRecurringMeetingsAndExtractsTeamsLink()
    {
        var now = new DateTime(2026, 11, 26, 14, 0, 0, DateTimeKind.Utc).ToLocalTime();
        var meeting = Assert.Single(IcsCalendarSource.Parse(Calendar, now, now.AddHours(2)));
        Assert.Equal("Daily", meeting.Subject);
        Assert.Equal("https://teams.microsoft.com/l/meetup-join/test", meeting.TeamsMeetingUrl);
        Assert.Equal(new DateTime(2026, 11, 26, 15, 0, 0, DateTimeKind.Utc), meeting.Start.ToUniversalTime());
    }

    [Fact]
    public void InterpretsFloatingDatesInLocalTime()
    {
        const string input = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:floating\r\nDTSTART:20261125T150000\r\nDTEND:20261125T160000\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";
        var now = new DateTime(2026, 11, 25, 14, 0, 0, DateTimeKind.Local);
        var meeting = Assert.Single(IcsCalendarSource.Parse(input, now, now.AddHours(2)));
        Assert.Equal(now.AddHours(1), meeting.Start);
    }

    [Fact]
    public async Task ConfiguredSourcesAreReadTogetherAndFailuresAreIsolated()
    {
        var config = new ConfigurationService();
        config.Configuration.OutlookClassicEnabled = true;
        var graph = new FakeGraph();
        var ics = new FakeIcs { GoogleConfigured = true };
        var source = new CalendarService(graph, new MeetingOutlook(false), ics, config, NullLogger<CalendarService>.Instance);
        var result = await source.GetEventsAsync(Now);
        Assert.True(result.Graph.Succeeded);
        Assert.True(result.Outlook.Succeeded);
        Assert.True(result.Ics.Succeeded);
        Assert.True(result.Google.Succeeded);
        Assert.True(result.Google.Enabled);
        Assert.Equal(4, result.Events.Count);
        Assert.True(ics.Called);
        graph.Fail = true;
        result = await source.GetEventsAsync(Now);
        Assert.False(result.Graph.Succeeded);
        Assert.True(result.Outlook.Succeeded);
        Assert.True(result.Ics.Succeeded);
        Assert.Equal(3, result.Events.Count);
    }

    [Fact]
    public async Task DisabledOutlookIsNotRead()
    {
        var config = new ConfigurationService();
        var ics = new FakeIcs();
        var outlook = new CountingOutlook();
        var source = new CalendarService(new FakeGraph(), outlook, ics, config, NullLogger<CalendarService>.Instance);
        var result = await source.GetEventsAsync(Now);
        Assert.True(ics.Called);
        Assert.Equal(0, outlook.Calls);
        Assert.False(result.Outlook.Enabled);
        Assert.Equal("Not configured", result.Outlook.Status);
    }

    [Fact]
    public async Task GoogleCalendarIsMergedWithMicrosoftAndWorksWhenMicrosoftFails()
    {
        var config = new ConfigurationService();
        config.Configuration.OutlookClassicEnabled = true;
        var google = new GoogleIcs();
        var service = new CalendarService(new FakeGraph { IsConfigured = false }, new MeetingOutlook(false), google, config, NullLogger<CalendarService>.Instance);
        var result = await service.GetEventsAsync(Now);
        Assert.True(result.Outlook.Succeeded);
        Assert.True(result.Google.Succeeded);
        Assert.False(result.Ics.Succeeded);
        Assert.Equal(2, result.Events.Count);
        Assert.Contains(result.Events, x => x.Id == "google:ics:event");

        service = new CalendarService(new FakeGraph { IsConfigured = false }, new MeetingOutlook(true), google, config, NullLogger<CalendarService>.Instance);
        result = await service.GetEventsAsync(Now);
        Assert.False(result.Outlook.Succeeded);
        Assert.True(result.Google.Succeeded);
        Assert.Single(result.Events);
    }

    [Fact]
    public async Task ReportsGoogleFailureWithoutDroppingMicrosoftEvents()
    {
        var config = new ConfigurationService();
        config.Configuration.OutlookClassicEnabled = true;
        var service = new CalendarService(new FakeGraph { IsConfigured = false }, new MeetingOutlook(false), new GoogleIcs { Fail = true }, config,
            NullLogger<CalendarService>.Instance);
        var result = await service.GetEventsAsync(Now);
        Assert.True(result.Outlook.Succeeded);
        Assert.False(result.Google.Succeeded);
        Assert.Single(result.Events);
        Assert.Contains("unavailable", result.Google.Status);
    }

    [Fact]
    public async Task OutlookTimeoutDoesNotDropGoogleEvents()
    {
        var config = new ConfigurationService();
        config.Configuration.OutlookClassicEnabled = true;
        var service = new CalendarService(new FakeGraph { IsConfigured = false }, new TimedOutOutlook(), new GoogleIcs(), config,
            NullLogger<CalendarService>.Instance);
        var result = await service.GetEventsAsync(Now);
        Assert.False(result.Outlook.Succeeded);
        Assert.True(result.Google.Succeeded);
        Assert.Single(result.Events);
    }

    [Fact]
    public async Task GoogleFeedUsesSeparateEventIdentityAndSupportsMultipleLinks()
    {
        var config = new ConfigurationService();
        config.Configuration.GoogleIcsUrls = "https://example.test/one\nhttps://example.test/two";
        var handler = new FakeHandler(HttpStatusCode.OK, Calendar);
        using var client = new HttpClient(handler);
        var source = new IcsCalendarSource(config, client);
        var events = await source.GetGoogleEventsAsync(Now, Now.AddHours(2), default);
        Assert.Equal(2, handler.Count);
        Assert.Equal(2, events.Count);
        Assert.All(events, e => Assert.StartsWith("google:ics:", e.Id));
    }

    [Fact]
    public async Task RejectsUnsafeUrlAndNeverLeaksUrlInErrors()
    {
        var config = new ConfigurationService();
        config.Configuration.IcsUrl = "http://example.test/secret";
        using var client = new HttpClient(new FakeHandler(HttpStatusCode.OK, Calendar));
        var source = new IcsCalendarSource(config, client);
        var exception = await Assert.ThrowsAsync<InvalidDataException>(() => source.GetEventsAsync(Now, Now.AddHours(2), default));
        Assert.DoesNotContain("secret", exception.ToString());
        config.Configuration.IcsUrl = "https://example.test/private-secret";
        using var badClient = new HttpClient(new FakeHandler(HttpStatusCode.Unauthorized, ""));
        var failing = new IcsCalendarSource(config, badClient);
        var failure = await Assert.ThrowsAsync<InvalidDataException>(() => failing.GetEventsAsync(Now, Now.AddHours(2), default));
        Assert.DoesNotContain("private-secret", failure.ToString());
        Assert.Contains("Link 1: HTTP response 401", failure.Message);
    }

    [Fact]
    public async Task DownloadsAndParsesPublishedCalendar()
    {
        var config = new ConfigurationService();
        config.Configuration.IcsUrl = "https://example.test/private";
        using var client = new HttpClient(new FakeHandler(HttpStatusCode.OK, Calendar));
        var source = new IcsCalendarSource(config, client);
        Assert.Equal(2, (await source.GetEventsAsync(Now, Now.AddHours(2), default)).Count);
    }

    [Fact]
    public async Task ReadsMultipleFeedsAndDeduplicatesSharedEvents()
    {
        var config = new ConfigurationService();
        config.Configuration.IcsUrl = "https://example.test/one\nhttps://example.test/two\nhttps://example.test/one";
        var handler = new FakeHandler(HttpStatusCode.OK, Calendar);
        using var client = new HttpClient(handler);
        var source = new IcsCalendarSource(config, client);
        Assert.Equal(2, (await source.GetEventsAsync(Now, Now.AddHours(2), default)).Count);
        Assert.Equal(2, handler.Count);
    }

    [Fact]
    public async Task FailsRefreshRatherThanSilentlyDroppingUnavailableFeed()
    {
        var config = new ConfigurationService();
        config.Configuration.IcsUrl = "https://example.test/one\nhttps://example.test/two";
        using var client = new HttpClient(new PartialFailureHandler());
        var source = new IcsCalendarSource(config, client);
        var error = await Assert.ThrowsAsync<InvalidDataException>(() => source.GetEventsAsync(Now, Now.AddHours(2), default));
        Assert.Contains("Link 2: HTTP response 503", error.Message);
        Assert.Contains("Link 1: Read succeeded", error.Message);
    }

    [Fact]
    public async Task InvalidGooglePageIsReportedAndLoggedWithoutSecretUrl()
    {
        string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var config = new ConfigurationService(directory);
            config.Configuration.GoogleIcsUrls = "https://example.test/private-secret";
            using var client = new HttpClient(new FakeHandler(HttpStatusCode.OK, "<html>not an ICS calendar</html>"));
            using (var logs = LoggerFactory.Create(builder => builder.AddFile(Path.Combine(directory, "test-{Date}.log"))))
            {
                var service = new CalendarService(new FakeGraph { IsConfigured = false }, new FakeOutlook(false), new IcsCalendarSource(config, client), config,
                    logs.CreateLogger<CalendarService>());
                var result = await service.GetEventsAsync(Now);
                Assert.False(result.Google.Succeeded);
                Assert.Contains("format", Assert.Single(result.GoogleFeeds).Status);
            }
            string log = string.Join("", Directory.GetFiles(directory).Select(File.ReadAllText));
            Assert.Contains("Google Calendar", log);
            Assert.Contains("link 1", log);
            Assert.DoesNotContain("private-secret", log);
            Assert.DoesNotContain("<html>", log);
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task PartialFailureReportsEachFeedWithoutLosingSuccessfulEvents()
    {
        var config = new ConfigurationService();
        config.Configuration.IcsUrl = "https://example.test/one\nhttps://example.test/private-secret";
        using var client = new HttpClient(new PartialFailureHandler());
        var source = new CalendarService(new FakeGraph { IsConfigured = false }, new FakeOutlook(false),
            new IcsCalendarSource(config, client), config, NullLogger<CalendarService>.Instance);
        var result = await source.GetEventsAsync(Now);
        Assert.Equal(2, result.IcsFeeds.Count);
        Assert.True(result.IcsFeeds[0].Succeeded);
        Assert.False(result.IcsFeeds[1].Succeeded);
        Assert.Equal(2, result.Ics.Events.Count);
        Assert.Contains("503", result.IcsFeeds[1].Status);
        Assert.DoesNotContain("private-secret", result.IcsFeeds[1].Status);
    }

    [Fact]
    public async Task RejectsRedirectAndDoesNotSwallowCancellation()
    {
        var config = new ConfigurationService();
        config.Configuration.IcsUrl = "https://example.test/private";
        using var client = new HttpClient(new FakeHandler(HttpStatusCode.Redirect, ""));
        var source = new IcsCalendarSource(config, client);
        await Assert.ThrowsAsync<InvalidDataException>(() => source.GetEventsAsync(Now, Now.AddHours(2), default));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => source.GetEventsAsync(Now, Now.AddHours(2), cancellation.Token));
    }

    [Fact]
    public void SourceCanBeConstructedByDependencyInjection()
    {
        var services = new ServiceCollection()
            .AddSingleton<ConfigurationService>()
            .AddSingleton<IIcsCalendarSource, IcsCalendarSource>()
            .BuildServiceProvider();
        using (services) Assert.IsType<IcsCalendarSource>(services.GetRequiredService<IIcsCalendarSource>());
    }

    private sealed class FakeOutlook(bool fail) : IOutlookCalendarSource
    {
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            fail ? Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"))
                 : Task.FromResult<IReadOnlyList<CalendarEvent>>([]);
    }

    private sealed class CountingOutlook : IOutlookCalendarSource
    {
        public int Calls { get; private set; }
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            Calls++;
            return Task.FromResult<IReadOnlyList<CalendarEvent>>([]);
        }
    }

    private sealed class FakeGraph : IGraphCalendarSource
    {
        public bool IsConfigured { get; init; } = true;
        public bool Fail { get; set; }
        public Task SignInAsync() => Task.CompletedTask;
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, CancellationToken cancellationToken) =>
            Fail ? Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"))
                 : Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "graph:event", Start = now.AddMinutes(5), End = now.AddHours(1) }]);
    }

    private sealed class FakeIcs : IIcsCalendarSource
    {
        public bool Called { get; set; }
        public bool GoogleConfigured { get; init; }
        public bool HasMicrosoftCalendars => true;
        public bool HasGoogleCalendars => GoogleConfigured;
        public async Task<IReadOnlyList<CalendarFeedResult>> ReadFeedsAsync(bool google, DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            if (google && !GoogleConfigured) return [];
            var events = google ? await GetGoogleEventsAsync(now, until, cancellationToken) : await GetEventsAsync(now, until, cancellationToken);
            return [new CalendarFeedResult(google ? "https://example.test/google" : "https://example.test/ics", events, true, "Read succeeded.")];
        }
        public Task<IReadOnlyList<CalendarEvent>> GetGoogleEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "google:ics:event", Start = now.AddMinutes(5), End = until }]);
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            Called = true;
            return Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "ics:event", Start = now.AddMinutes(5), End = until }]);
        }
    }

    private sealed class MeetingOutlook(bool fail) : IOutlookCalendarSource
    {
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            fail ? Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"))
                 : Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "outlook:event", Start = now.AddMinutes(5), End = until }]);
    }

    private sealed class TimedOutOutlook : IOutlookCalendarSource
    {
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Task.FromException<IReadOnlyList<CalendarEvent>>(new TaskCanceledException("Timeout"));
    }

    private sealed class GoogleIcs : IIcsCalendarSource
    {
        public bool Fail { get; init; }
        public bool HasMicrosoftCalendars => true;
        public bool HasGoogleCalendars => true;
        public async Task<IReadOnlyList<CalendarFeedResult>> ReadFeedsAsync(bool google, DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            try
            {
                var events = google ? await GetGoogleEventsAsync(now, until, cancellationToken) : await GetEventsAsync(now, until, cancellationToken);
                return [new CalendarFeedResult("https://example.test/calendar", events, true, "Read succeeded.")];
            }
            catch (InvalidOperationException)
            {
                return [new CalendarFeedResult("https://example.test/calendar", [], false, "Unavailable.")];
            }
        }
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"));
        public Task<IReadOnlyList<CalendarEvent>> GetGoogleEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Fail ? Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"))
                 : Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "google:ics:event", Start = now.AddMinutes(5), End = until }]);
    }

    private sealed class FakeHandler(HttpStatusCode status, string body) : HttpMessageHandler
    {
        public int Count;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Interlocked.Increment(ref Count);
            return Task.FromResult(new HttpResponseMessage(status) { Content = new StringContent(body, Encoding.UTF8, "text/calendar") });
        }
    }

    private sealed class PartialFailureHandler : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            Task.FromResult(request.RequestUri!.AbsolutePath == "/one"
                ? new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(Calendar, Encoding.UTF8, "text/calendar") }
                : new HttpResponseMessage(HttpStatusCode.ServiceUnavailable));
    }
}
