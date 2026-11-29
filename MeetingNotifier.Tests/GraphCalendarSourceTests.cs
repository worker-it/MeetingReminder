using System.Net;
using System.Net.Http;
using System.Text;
using MeetingNotifier.Services;
using Microsoft.Graph;

namespace MeetingNotifier.Tests;

public sealed class GraphCalendarSourceTests
{
    [Fact]
    public async Task ReadsAllCalendarsAndPagesWithUtcHeaderAndDeduplicates()
    {
        var handler = new GraphHandler();
        using var http = new HttpClient(handler);
        var graph = new GraphServiceClient(http);
        var now = new DateTime(2026, 11, 25, 14, 0, 0, DateTimeKind.Utc).ToLocalTime();
        var events = await GraphCalendarSource.GetEventsAsync(graph, now, default);
        Assert.Equal(2, events.Count);
        Assert.Contains(events, e => e.Id == "graph:a");
        Assert.Contains(events, e => e.Id == "graph:b");
        Assert.Equal(5, handler.Requests.Count);
        Assert.All(handler.Requests.Where(r => r.Path.Contains("calendarView")), r => Assert.True(r.PreferUtc));
        Assert.Equal(2, handler.Requests.Count(r => r.Path.EndsWith("calendarView") && r.Query.Contains("startDateTime")));
    }

    [Fact]
    public async Task DoesNotReturnPartialResultsWhenACalendarFails()
    {
        using var http = new HttpClient(new GraphHandler { FailSecondCalendar = true });
        var graph = new GraphServiceClient(http);
        var now = new DateTime(2026, 11, 25, 14, 0, 0, DateTimeKind.Utc).ToLocalTime();
        await Assert.ThrowsAnyAsync<Exception>(() => GraphCalendarSource.GetEventsAsync(graph, now, default));
    }

    private sealed class GraphHandler : HttpMessageHandler
    {
        public bool FailSecondCalendar { get; init; }
        public List<(string Path, string Query, bool PreferUtc)> Requests { get; } = [];

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var uri = request.RequestUri!;
            Requests.Add((uri.AbsolutePath, uri.Query, request.Headers.TryGetValues("Prefer", out var headers) &&
                headers.Contains("outlook.timezone=\"UTC\"")));
            string json;
            if (uri.AbsolutePath.EndsWith("/me/calendars"))
                json = uri.Query.Contains("skiptoken") ? """{"value":[{"id":"second"}]}""" :
                    """{"value":[{"id":"first"}],"@odata.nextLink":"https://graph.microsoft.com/v1.0/me/calendars?$skiptoken=next"}""";
            else if (uri.AbsolutePath.Contains("/first/calendarView"))
                json = uri.Query.Contains("skiptoken") ? EventPage("b") :
                    EventPage("a", "https://graph.microsoft.com/v1.0/me/calendars/first/calendarView?$skiptoken=next");
            else if (uri.AbsolutePath.Contains("/second/calendarView") && !FailSecondCalendar)
                json = EventPage("a");
            else return Task.FromResult(new HttpResponseMessage(HttpStatusCode.ServiceUnavailable));
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                { Content = new StringContent(json, Encoding.UTF8, "application/json") });
        }

        private static string EventPage(string id, string? next = null) =>
            "{\"value\":[{\"id\":\"" + id + "\",\"subject\":\"Meeting\"," +
            "\"start\":{\"dateTime\":\"2026-11-25T15:00:00\",\"timeZone\":\"UTC\"}," +
            "\"end\":{\"dateTime\":\"2026-11-25T16:00:00\",\"timeZone\":\"UTC\"}}]" +
            (next is null ? "" : ",\"@odata.nextLink\":\"" + next + "\"") + "}";
    }
}
