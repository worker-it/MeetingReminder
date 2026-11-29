using MeetingNotifier.Localization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using Ical.Net;
using Ical.Net.CalendarComponents;
using Ical.Net.DataTypes;
using MeetingNotifier.Models;

namespace MeetingNotifier.Services;

public interface IIcsCalendarSource
{
    Task<IReadOnlyList<Models.CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken);
    bool HasMicrosoftCalendars { get; }
    bool HasGoogleCalendars { get; }
    Task<IReadOnlyList<Models.CalendarEvent>> GetGoogleEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken);
    Task<IReadOnlyList<CalendarFeedResult>> ReadFeedsAsync(bool google, DateTime now, DateTime until, CancellationToken cancellationToken);
}

public sealed record CalendarFeedResult(string Url, IReadOnlyList<Models.CalendarEvent> Events, bool Succeeded, string Status);

public sealed class IcsCalendarSource : IIcsCalendarSource
{
    private sealed class SafeIcsException(string message) : Exception(message);
    private const int MaximumBytes = 10 * 1024 * 1024;
    private static readonly HttpClient DefaultClient = new(new HttpClientHandler
    {
        AllowAutoRedirect = false,
        AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
    }) { Timeout = TimeSpan.FromSeconds(20) };
    private readonly ConfigurationService configuration;
    private readonly HttpClient client;

    public IcsCalendarSource(ConfigurationService configuration) : this(configuration, DefaultClient) { }

    public IcsCalendarSource(ConfigurationService configuration, HttpClient client)
    {
        this.configuration = configuration;
        this.client = client;
    }

    public async Task<IReadOnlyList<Models.CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken)
        => await GetEventsFromUrlsAsync(configuration.Configuration.IcsUrl, now, until, cancellationToken);

    public bool HasGoogleCalendars => !string.IsNullOrWhiteSpace(configuration.Configuration.GoogleIcsUrls);
    public bool HasMicrosoftCalendars => !string.IsNullOrWhiteSpace(configuration.Configuration.IcsUrl);

    public async Task<IReadOnlyList<CalendarFeedResult>> ReadFeedsAsync(bool google, DateTime now, DateTime until, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        string links = google ? configuration.Configuration.GoogleIcsUrls : configuration.Configuration.IcsUrl;
        var urls = links.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Distinct(StringComparer.Ordinal).ToArray();
        return await Task.WhenAll(urls.Select(async url =>
        {
            try
            {
                var events = await GetCalendarAsync(url, now, until, cancellationToken);
                if (google) foreach (var item in events) item.Id = "google:" + item.Id;
                return new CalendarFeedResult(url, events, true, Text.Get("ReadSucceededPeriod"));
            }
            catch (SafeIcsException ex) { return new CalendarFeedResult(url, [], false, ex.Message); }
            catch (InvalidOperationException) { return new CalendarFeedResult(url, [], false, Text.Get("InvalidHttps")); }
        }));
    }

    public async Task<IReadOnlyList<Models.CalendarEvent>> GetGoogleEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken)
    {
        var events = await GetEventsFromUrlsAsync(configuration.Configuration.GoogleIcsUrls, now, until, cancellationToken);
        foreach (var item in events) item.Id = "google:" + item.Id;
        return events;
    }

    private async Task<IReadOnlyList<Models.CalendarEvent>> GetEventsFromUrlsAsync(string links, DateTime now, DateTime until, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var urls = links.Split(['\r', '\n'],
            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Distinct(StringComparer.Ordinal).ToArray();
        if (urls.Length == 0)
            throw new InvalidOperationException("The ICS calendar URL is not configured.");
        var calendars = await Task.WhenAll(urls.Select(async (url, index) =>
        {
            try { return (Events: await GetCalendarAsync(url, now, until, cancellationToken), Error: (string?)null, Index: index + 1); }
            catch (SafeIcsException ex) { return (Events: (IReadOnlyList<Models.CalendarEvent>)[], Error: ex.Message, Index: index + 1); }
            catch (InvalidOperationException) { return (Events: (IReadOnlyList<Models.CalendarEvent>)[], Error: Text.Get("InvalidHttps"), Index: index + 1); }
        }));
        if (calendars.Any(x => x.Error is not null))
            throw new InvalidDataException(string.Join(" ", calendars.OrderBy(x => x.Error is null).Select(x =>
                Text.Format("LinkResult", x.Index, x.Error ?? Text.Get("ReadSucceededPeriod")))));
        return calendars.SelectMany(x => x.Events).DistinctBy(x => x.Key).ToList();
    }

    private async Task<IReadOnlyList<Models.CalendarEvent>> GetCalendarAsync(string url, DateTime now, DateTime until, CancellationToken cancellationToken)
    {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps ||
            !string.IsNullOrEmpty(uri.UserInfo))
            throw new InvalidOperationException("The ICS calendar URL must be an HTTPS address without embedded credentials.");

        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(TimeSpan.FromSeconds(20));
        try
        {
            using var response = await client.GetAsync(uri, HttpCompletionOption.ResponseHeadersRead, timeout.Token);
            if (!response.IsSuccessStatusCode)
                throw new SafeIcsException(Text.Format("HttpResponse", (int)response.StatusCode));
            if (response.Content.Headers.ContentLength > MaximumBytes)
                throw new SafeIcsException(Text.Get("FeedTooLarge"));
            await using var stream = await response.Content.ReadAsStreamAsync(timeout.Token);
            using var buffer = new MemoryStream();
            var chunk = new byte[8192];
            int count;
            while ((count = await stream.ReadAsync(chunk, timeout.Token)) > 0)
            {
                if (buffer.Length + count > MaximumBytes)
                    throw new SafeIcsException(Text.Get("FeedTooLarge"));
                buffer.Write(chunk, 0, count);
            }

            var text = Encoding.UTF8.GetString(buffer.ToArray());
            return await Task.Run(() => Parse(text, now, until), timeout.Token);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (SafeIcsException) { throw; }
        catch (OperationCanceledException) { throw new SafeIcsException(Text.Get("DownloadTimeout")); }
        catch (HttpRequestException) { throw new SafeIcsException(Text.Get("DownloadNetworkError")); }
        catch (Exception)
        {
            // Download and parser exceptions can contain the private feed URL or calendar contents.
            throw new SafeIcsException(Text.Get("InvalidFeed"));
        }
    }

    public static IReadOnlyList<Models.CalendarEvent> Parse(string text, DateTime now, DateTime until)
    {
        if (!text.Contains("BEGIN:VCALENDAR", StringComparison.OrdinalIgnoreCase) ||
            !text.Contains("END:VCALENDAR", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The response is not a complete ICS calendar.");
        var calendar = Calendar.Load(text)
            ?? throw new InvalidDataException("The ICS calendar is empty or invalid.");
        var start = new CalDateTime(now.ToUniversalTime().AddDays(-1));
        var end = new CalDateTime(until.ToUniversalTime().AddDays(1));
        var matches = new List<Models.CalendarEvent>();
        // Calendar.GetOccurrences deduplicates equal start times, so evaluate each UID separately.
        foreach (var group in calendar.Events.Where(x => !string.IsNullOrWhiteSpace(x.Uid)).GroupBy(x => x.Uid).ToList())
        {
            var series = new Calendar();
            foreach (var component in group.ToList()) series.Events.Add(component);
            foreach (var occurrence in series.GetOccurrences(start).TakeWhileBefore(end))
            {
                if (occurrence.Source is not Ical.Net.CalendarComponents.CalendarEvent item ||
                    string.Equals(item.Status, "CANCELLED", StringComparison.OrdinalIgnoreCase)) continue;
                DateTime eventStart = ToLocal(occurrence.Period.StartTime);
                if (eventStart < now || eventStart > until) continue;
                var linkText = string.Join(" ", item.Url, item.Location, item.Description);
                var link = Regex.Match(linkText, @"https://(?:[a-zA-Z0-9-]+\.)*(?:teams\.microsoft\.com|teams\.live\.com)/[^\s<>""']+",
                    RegexOptions.IgnoreCase, TimeSpan.FromSeconds(1));
                matches.Add(new Models.CalendarEvent
                {
                    Id = "ics:" + item.Uid,
                    Subject = item.Summary ?? Text.Get("NoSubject"),
                    Start = eventStart,
                    End = occurrence.Period.EndTime is { } eventEnd ? ToLocal(eventEnd) : eventStart,
                    TeamsMeetingUrl = link.Success ? link.Value.TrimEnd('.', ',', ')') : null
                });
            }
        }
        return matches.DistinctBy(x => x.Key).ToList();
    }

    private static DateTime ToLocal(CalDateTime date) =>
        date.IsFloating ? DateTime.SpecifyKind(date.Value, DateTimeKind.Local) : date.AsUtc.ToLocalTime();
}
