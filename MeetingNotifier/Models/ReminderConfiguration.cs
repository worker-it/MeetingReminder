namespace MeetingNotifier.Models;

public sealed class ReminderConfiguration
{
    public List<int> ReminderMinutes { get; set; } = [15, 10, 5, 1, 0, -5];
    public bool PlaySound { get; set; } = true;
    public bool DarkTheme { get; set; }
    public string Language { get; set; } = "fr";
    public bool OutlookClassicEnabled { get; set; }
    public string ClientId { get; set; } = "";
    public string TenantId { get; set; } = "";
    public string IcsUrl { get; set; } = "";
    public string GoogleIcsUrls { get; set; } = "";
}
