using System.IO;
using System.Text.Json;
using MeetingNotifier.Models;
using Microsoft.Extensions.Logging;
using MeetingNotifier.Localization;

namespace MeetingNotifier.Services;

public sealed class ReminderService
{
    private readonly ReminderConfiguration configuration;
    private readonly string statePath;
    private readonly ILogger<ReminderService> logger;
    private readonly Dictionary<string, DateTime> dismissed;
    private readonly Dictionary<string, DateTime> snoozedUntil = new();
    private readonly Dictionary<string, HashSet<int>> triggered = new();

    public ReminderService(ConfigurationService config, ILogger<ReminderService> logger)
        : this(config.Configuration, config.StatePath, logger) { }

    public ReminderService(ReminderConfiguration configuration, string statePath, ILogger<ReminderService> logger)
    {
        this.configuration = configuration;
        this.statePath = statePath;
        this.logger = logger;
        if (File.Exists(statePath))
        {
            try
            {
                dismissed = JsonSerializer.Deserialize<Dictionary<string, DateTime>>(File.ReadAllText(statePath))
                    ?? throw new InvalidDataException(Text.Get("ReminderStateEmpty"));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException or InvalidDataException)
            {
                logger.LogError(ex, "Unable to load reminder state from {Path}", statePath);
                throw;
            }
        }
        else dismissed = new();
    }

    public IEnumerable<CalendarEvent> Due(IEnumerable<CalendarEvent> events, DateTime now)
    {
        foreach (var meeting in events.DistinctBy(x => x.Key))
        {
            if (dismissed.ContainsKey(meeting.Key) || now >= meeting.End) continue;
            if (snoozedUntil.TryGetValue(meeting.Key, out var snooze) && now < snooze) continue;
            bool snoozeExpired = snoozedUntil.Remove(meeting.Key);
            if (!triggered.TryGetValue(meeting.Key, out var pastThresholds))
                triggered[meeting.Key] = pastThresholds = new();
            var elapsed = configuration.ReminderMinutes.Where(x => now >= meeting.Start.AddMinutes(-x)).ToList();
            bool newThreshold = elapsed.Any(x => !pastThresholds.Contains(x));
            if (!snoozeExpired && !newThreshold) continue;

            pastThresholds.UnionWith(elapsed);
            logger.LogInformation("Reminder triggered for event {EventId} at {Start}", meeting.Id, meeting.Start);
            yield return meeting;
        }
    }

    public void Snooze(CalendarEvent meeting, DateTime now, int minutes)
    {
        if (minutes <= 0) throw new ArgumentOutOfRangeException(nameof(minutes));
        snoozedUntil[meeting.Key] = now.AddMinutes(minutes);
    }

    public DateTime? NextReminder(CalendarEvent meeting, DateTime now)
    {
        if (dismissed.ContainsKey(meeting.Key) || now >= meeting.End) return null;
        triggered.TryGetValue(meeting.Key, out var pastThresholds);
        return configuration.ReminderMinutes
            .Where(minutes => pastThresholds is null || !pastThresholds.Contains(minutes))
            .Select(minutes => meeting.Start.AddMinutes(-minutes))
            .Where(time => time > now && time < meeting.End)
            .Select(time => (DateTime?)time)
            .Min();
    }

    public void SnoozeUntil(CalendarEvent meeting, DateTime now, DateTime deadline)
    {
        if (deadline <= now || deadline > meeting.Start)
            throw new ArgumentOutOfRangeException(nameof(deadline));
        snoozedUntil[meeting.Key] = deadline;
    }

    public void Dismiss(CalendarEvent meeting)
    {
        dismissed[meeting.Key] = meeting.End.ToUniversalTime();
        try { ConfigurationService.WriteJson(statePath, dismissed); }
        catch
        {
            dismissed.Remove(meeting.Key);
            throw;
        }
        triggered.Remove(meeting.Key);
        snoozedUntil.Remove(meeting.Key);
    }
}
