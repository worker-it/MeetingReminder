using MeetingNotifier.Localization;
using System.Globalization;
using System.IO;
using MeetingNotifier.Models;
using Microsoft.Graph;
using Microsoft.Kiota.Abstractions.Authentication;

namespace MeetingNotifier.Services;

public interface IGraphCalendarSource
{
    bool IsConfigured { get; }
    Task SignInAsync();
    Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, CancellationToken cancellationToken);
}

public sealed class GraphCalendarReader(GraphAuthenticationService authentication) : IGraphCalendarSource
{
    public bool IsConfigured => authentication.IsConfigured;
    public async Task SignInAsync() => await authentication.GetTokenAsync(true);

    public async Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, CancellationToken cancellationToken)
    {
        string token = await authentication.GetTokenAsync(false, cancellationToken);
        var client = new GraphServiceClient(new BaseBearerTokenAuthenticationProvider(new TokenProvider(token)));
        return await GraphCalendarSource.GetEventsAsync(client, now, cancellationToken);
    }

    private sealed class TokenProvider(string token) : IAccessTokenProvider
    {
        public AllowedHostsValidator AllowedHostsValidator { get; } = new(["graph.microsoft.com"]);
        public Task<string> GetAuthorizationTokenAsync(Uri uri, Dictionary<string, object>? additionalAuthenticationContext = null, CancellationToken cancellationToken = default)
        {
            if (!AllowedHostsValidator.IsUrlHostValid(uri)) throw new InvalidOperationException("Untrusted Graph host.");
            return Task.FromResult(token);
        }
    }
}

public static class GraphCalendarSource
{
    public static async Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(GraphServiceClient client, DateTime now, CancellationToken cancellationToken)
    {
        var calendars = await client.Me.Calendars.GetAsync(request =>
        {
            request.QueryParameters.Select = ["id"];
            request.QueryParameters.Top = 100;
        }, cancellationToken) ?? throw new InvalidDataException("Graph returned no calendar collection.");
        var ids = new HashSet<string>();
        while (true)
        {
            foreach (var calendar in calendars.Value ?? [])
                if (!string.IsNullOrWhiteSpace(calendar.Id)) ids.Add(calendar.Id);
            if (string.IsNullOrEmpty(calendars.OdataNextLink)) break;
            calendars = await client.Me.Calendars.WithUrl(calendars.OdataNextLink).GetAsync(cancellationToken: cancellationToken)
                ?? throw new InvalidDataException("Graph returned no calendar page.");
        }

        var events = new List<CalendarEvent>();
        foreach (string id in ids)
        {
            var builder = client.Me.Calendars[id].CalendarView;
            var page = await builder.GetAsync(request =>
            {
                request.QueryParameters.StartDateTime = now.ToUniversalTime().ToString("O");
                request.QueryParameters.EndDateTime = now.AddHours(2).ToUniversalTime().ToString("O");
                request.QueryParameters.Select = ["id", "subject", "start", "end", "onlineMeeting", "isCancelled"];
                request.QueryParameters.Top = 100;
                request.Headers.Add("Prefer", "outlook.timezone=\"UTC\"");
            }, cancellationToken) ?? throw new InvalidDataException("Graph returned no event collection.");
            while (true)
            {
                foreach (var item in page.Value ?? [])
                {
                    if (item.IsCancelled == true || string.IsNullOrWhiteSpace(item.Id) ||
                        item.Start?.DateTime is null || item.End?.DateTime is null) continue;
                    if (!string.Equals(item.Start.TimeZone, "UTC", StringComparison.OrdinalIgnoreCase) ||
                        !string.Equals(item.End.TimeZone, "UTC", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("Graph returned an unexpected time zone.");
                    var start = DateTime.Parse(item.Start.DateTime, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToLocalTime();
                    var end = DateTime.Parse(item.End.DateTime, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToLocalTime();
                    if (start < now || start > now.AddHours(2)) continue;
                    events.Add(new CalendarEvent { Id = "graph:" + item.Id, Subject = item.Subject ?? Text.Get("NoSubject"), Start = start, End = end, TeamsMeetingUrl = item.OnlineMeeting?.JoinUrl });
                }
                if (string.IsNullOrEmpty(page.OdataNextLink)) break;
                page = await builder.WithUrl(page.OdataNextLink).GetAsync(r =>
                    r.Headers.Add("Prefer", "outlook.timezone=\"UTC\""), cancellationToken)
                    ?? throw new InvalidDataException("Graph returned no event page.");
            }
        }
        return events.DistinctBy(x => x.Key).ToList();
    }
}
