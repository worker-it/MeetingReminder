namespace MeetingNotifier.Models;

public sealed class CalendarEvent
{
    public string Id { get; set; } = "";
    public string Subject { get; set; } = "";
    public DateTime Start { get; set; }
    public DateTime End { get; set; }
    public string? TeamsMeetingUrl { get; set; }

    public string Key => $"{Id}|{Start.ToUniversalTime():O}";
}
