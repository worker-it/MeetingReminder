using MeetingNotifier.Localization;
using MeetingNotifier.Models;
using Microsoft.Extensions.Logging;
using Microsoft.Graph.Models.ODataErrors;
using Microsoft.Identity.Client;

namespace MeetingNotifier.Services;

public sealed record CalendarSourceResult(IReadOnlyList<CalendarEvent> Events, bool Enabled, bool Succeeded, string Status, bool RequiresSignIn = false);

public sealed record CalendarReadResult(
    CalendarSourceResult Graph, CalendarSourceResult Outlook, CalendarSourceResult Ics, CalendarSourceResult Google,
    IReadOnlyList<CalendarFeedResult> IcsFeeds, IReadOnlyList<CalendarFeedResult> GoogleFeeds)
{
    public IEnumerable<CalendarSourceResult> Sources => [Graph, Outlook, Ics, Google];
    public IReadOnlyList<CalendarEvent> Events => Sources.SelectMany(source => source.Events).ToList();
}

public sealed class CalendarService(
    IGraphCalendarSource graph, IOutlookCalendarSource outlook, IIcsCalendarSource ics,
    ConfigurationService configuration, ILogger<CalendarService> logger)
{
    public Task SignInAsync() => graph.SignInAsync();

    public async Task<CalendarReadResult> GetEventsAsync(DateTime now, CancellationToken cancellationToken = default)
    {
        var graphTask = ReadSourceAsync("Microsoft Graph", graph.IsConfigured,
            () => graph.GetEventsAsync(now, cancellationToken), cancellationToken);
        var outlookTask = ReadSourceAsync("Classic Outlook", configuration.Configuration.OutlookClassicEnabled,
            () => outlook.GetEventsAsync(now, now.AddHours(2), cancellationToken), cancellationToken);
        var icsTask = ReadFeedsAsync("ICS", false, now, cancellationToken);
        var googleTask = ReadFeedsAsync("Google Calendar", true, now, cancellationToken);
        await Task.WhenAll(graphTask, outlookTask, icsTask, googleTask);
        var icsResult = await icsTask;
        var googleResult = await googleTask;
        return new CalendarReadResult(await graphTask, await outlookTask, icsResult.Summary, googleResult.Summary,
            icsResult.Feeds, googleResult.Feeds);
    }

    private async Task<(CalendarSourceResult Summary, IReadOnlyList<CalendarFeedResult> Feeds)> ReadFeedsAsync(
        string name, bool google, DateTime now, CancellationToken cancellationToken)
    {
        var feeds = await ics.ReadFeedsAsync(google, now, now.AddHours(2), cancellationToken);
        for (int i = 0; i < feeds.Count; i++)
        {
            if (feeds[i].Succeeded)
                logger.LogInformation("{Source}, link {Index}: read succeeded, {Count} event(s).", name, i + 1, feeds[i].Events.Count);
            else
                logger.LogWarning("{Source}, link {Index}: read failed. {Detail}", name, i + 1, feeds[i].Status);
        }
        bool succeeded = feeds.All(x => x.Succeeded);
        string status = feeds.Count == 0 ? Text.Get("NotConfigured") : succeeded ? Text.Get("ReadSucceeded") : Text.Get("LinksUnavailable");
        return (new CalendarSourceResult(feeds.SelectMany(x => x.Events).DistinctBy(x => x.Key).ToList(),
            feeds.Count != 0, succeeded, status), feeds);
    }

    private async Task<CalendarSourceResult> ReadSourceAsync(string name, bool enabled,
        Func<Task<IReadOnlyList<CalendarEvent>>> read, CancellationToken cancellationToken)
    {
        if (!enabled) return new CalendarSourceResult([], false, true, Text.Get("NotConfigured"));
        try
        {
            var events = await read();
            logger.LogInformation("{Source}: read succeeded, {Count} event(s).", name, events.Count);
            return new CalendarSourceResult(events, true, true, Text.Get("ReadSucceeded"));
        }
        catch (Exception ex) when (ex is not OperationCanceledException || !cancellationToken.IsCancellationRequested)
        {
            logger.LogWarning(ex, "{Source}: read failed.", name);
            string status = ex switch
            {
                MsalUiRequiredException => Text.Get("SignInRequired"),
                ODataError { Error.Code: "MailboxNotEnabledForRESTAPI" } => Text.Get("MailboxUnavailable"),
                System.Net.Http.HttpRequestException => Text.Get("NetworkError"),
                _ => Text.Get("Unavailable")
            };
            return new CalendarSourceResult([], true, false, status, ex is MsalUiRequiredException);
        }
    }
}
