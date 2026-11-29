using MeetingNotifier.Localization;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using MeetingNotifier.Models;

namespace MeetingNotifier.Services;

public interface IOutlookCalendarSource
{
    Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken);
}

public sealed class OutlookCalendarSource : IOutlookCalendarSource
{
    private int busy;

    public async Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken)
    {
        if (Interlocked.CompareExchange(ref busy, 1, 0) != 0)
            throw new InvalidOperationException("Classic Outlook is still processing the previous request.");

        var completion = new TaskCompletionSource<IReadOnlyList<CalendarEvent>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { completion.SetResult(GetEvents(now, until)); }
            catch (Exception ex) { completion.SetException(ex); }
            finally { Interlocked.Exchange(ref busy, 0); }
        }) { IsBackground = true, Name = "Outlook calendar" };
        thread.SetApartmentState(ApartmentState.STA);
        try { thread.Start(); }
        catch { Interlocked.Exchange(ref busy, 0); throw; }
        return await completion.Task.WaitAsync(TimeSpan.FromSeconds(20), cancellationToken);
    }

    private static IReadOnlyList<CalendarEvent> GetEvents(DateTime now, DateTime until)
    {
        object? app = null, session = null, folder = null, items = null, restricted = null;
        var result = new List<CalendarEvent>();
        try
        {
            var type = Type.GetTypeFromProgID("Outlook.Application")
                ?? throw new InvalidOperationException("Classic Outlook is not installed.");
            app = Activator.CreateInstance(type) ?? throw new InvalidOperationException("Cannot start classic Outlook.");
            dynamic outlook = app;
            session = outlook.GetNamespace("MAPI");
            dynamic ns = session;
            folder = ns.GetDefaultFolder(9);
            dynamic calendar = folder;
            items = calendar.Items;
            dynamic appointments = items;
            appointments.Sort("[Start]");
            appointments.IncludeRecurrences = true;
            string start = now.ToString("g", CultureInfo.CurrentCulture);
            string end = until.ToString("g", CultureInfo.CurrentCulture);
            restricted = appointments.Restrict($"[Start] >= '{start}' AND [Start] <= '{end}'");
            dynamic matches = restricted;
            object? item = matches.GetFirst();
            while (item is not null)
            {
                try
                {
                    dynamic appointment = item;
                    if ((int)appointment.Class == 26 && (int)appointment.MeetingStatus is not (5 or 7))
                    {
                        DateTime meetingStart = DateTime.SpecifyKind((DateTime)appointment.Start, DateTimeKind.Local);
                        DateTime meetingEnd = DateTime.SpecifyKind((DateTime)appointment.End, DateTimeKind.Local);
                        string body = appointment.Body as string ?? "";
                        var match = Regex.Match(body, @"https://(?:[a-zA-Z0-9-]+\.)*(?:teams\.microsoft\.com|teams\.live\.com)/[^\s<>""']+",
                            RegexOptions.IgnoreCase, TimeSpan.FromSeconds(1));
                        result.Add(new CalendarEvent
                        {
                            Id = "outlook:" + (string)appointment.EntryID,
                            Subject = appointment.Subject as string ?? Text.Get("NoSubject"),
                            Start = meetingStart,
                            End = meetingEnd,
                            TeamsMeetingUrl = match.Success ? match.Value.TrimEnd('.', ',', ')') : null
                        });
                    }
                }
                finally { Release(item); }
                item = matches.GetNext();
            }
            return result.DistinctBy(x => x.Key).ToList();
        }
        finally
        {
            Release(restricted); Release(items); Release(folder); Release(session); Release(app);
        }
    }

    private static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }
}
