using System.Collections.ObjectModel;
using System.Diagnostics;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using MeetingNotifier.Models;
using MeetingNotifier.Services;
using Microsoft.Extensions.Logging;
using System.Windows.Threading;
using System.Globalization;
using MeetingNotifier.Localization;

namespace MeetingNotifier.ViewModels;

public partial class MainViewModel : ObservableObject
{
    private readonly CalendarService calendar;
    private readonly ReminderService reminders;
    private readonly NotificationService notifications;
    private readonly ConfigurationService config;
    private readonly StartupService startup;
    private readonly ThemeService theme;
    private readonly ILogger<MainViewModel> logger;
    private readonly DispatcherTimer timer = new() { Interval = TimeSpan.FromSeconds(1) };
    private readonly Dictionary<string, CalendarEvent> events = new();
    private readonly Dictionary<string, Dictionary<string, CalendarEvent>> icsEvents = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Dictionary<string, CalendarEvent>> googleEvents = new(StringComparer.Ordinal);
    private DateTime nextRefresh = DateTime.MinValue;
    private DateTime pausedUntil = DateTime.MinValue;
    private bool refreshing;
    private int sourcesRevision;

    public ObservableCollection<CalendarEvent> Upcoming { get; } = new();
    public ObservableCollection<CalendarLinkViewModel> IcsLinks { get; } = new();
    public ObservableCollection<CalendarLinkViewModel> GoogleLinks { get; } = new();
    [ObservableProperty] private string status = Text.Get("LoadingCalendars");
    [ObservableProperty] private string graphStatus = Text.Get("Waiting");
    [ObservableProperty] private string outlookStatus = Text.Get("Waiting");
    [ObservableProperty] private SourceHealth graphHealth = SourceHealth.Pending;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ShowGraphConnect))]
    private bool graphSignInRequired;
    [ObservableProperty] private SourceHealth outlookHealth = SourceHealth.Pending;
    [ObservableProperty] private bool playSound;
    [ObservableProperty] private bool startWithWindows;
    [ObservableProperty] private bool isDarkTheme;
    [ObservableProperty] private bool isBusy;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ShowGraphConnect))]
    private string clientId;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ShowGraphConnect))]
    private string tenantId;
    [ObservableProperty] private bool outlookClassicEnabled;
    [ObservableProperty] private string sourcesMessage = "";
    [ObservableProperty] private string reminderMinutes;
    [ObservableProperty] private string reminderSettingsMessage = "";
    [ObservableProperty] private string language;
    [ObservableProperty] private string languageMessage = "";
    public bool ShowGraphConnect => GraphSignInRequired &&
        ClientId.Trim() == config.Configuration.ClientId && TenantId.Trim() == config.Configuration.TenantId;

    public MainViewModel(CalendarService calendar, ReminderService reminders, NotificationService notifications,
        ConfigurationService config, StartupService startup, ThemeService theme, ILogger<MainViewModel> logger)
    {
        this.calendar = calendar;
        this.reminders = reminders;
        this.notifications = notifications;
        this.config = config;
        this.startup = startup;
        this.theme = theme;
        this.logger = logger;
        playSound = config.Configuration.PlaySound;
        startWithWindows = startup.IsEnabled();
        isDarkTheme = config.Configuration.DarkTheme;
        language = config.Configuration.Language;
        reminderMinutes = string.Join(", ", config.Configuration.ReminderMinutes);
        clientId = config.Configuration.ClientId;
        tenantId = config.Configuration.TenantId;
        LoadLinks(IcsLinks, config.Configuration.IcsUrl);
        LoadLinks(GoogleLinks, config.Configuration.GoogleIcsUrls);
        outlookClassicEnabled = config.Configuration.OutlookClassicEnabled;
        timer.Tick += OnTick;
        timer.Start();
    }

    [RelayCommand]
    private void SaveReminderSettings()
    {
        var minutes = new List<int>();
        foreach (string part in ReminderMinutes.Split(','))
        {
            if (!int.TryParse(part.Trim(), out int value))
            {
                ReminderSettingsMessage = Text.Get("EnterWholeNumbers");
                return;
            }
            minutes.Add(value);
        }
        try
        {
            config.SaveReminderSettings(minutes);
            ReminderMinutes = string.Join(", ", config.Configuration.ReminderMinutes);
            ReminderSettingsMessage = Text.Get("RemindersSaved");
        }
        catch (ArgumentException ex) { ReminderSettingsMessage = ex.Message; }
        catch (Exception ex)
        {
            logger.LogError(ex, "Unable to save reminder settings.");
            ReminderSettingsMessage = Text.Get("RemindersSaveError");
        }
    }

    [RelayCommand]
    private void SaveSources()
    {
        try
        {
            var old = config.Configuration;
            bool graphChanged = old.ClientId != ClientId.Trim() || old.TenantId != TenantId.Trim();
            bool outlookChanged = old.OutlookClassicEnabled != OutlookClassicEnabled;
            string icsUrls = GetLinkValues(IcsLinks);
            string googleUrls = GetLinkValues(GoogleLinks);
            config.SaveCalendarSources(ClientId, TenantId, icsUrls, googleUrls, OutlookClassicEnabled);
            if (graphChanged)
            {
                RemoveSourceEvents("graph:");
                GraphSignInRequired = false;
            }
            if (outlookChanged) RemoveSourceEvents("outlook:");
            LoadLinks(IcsLinks, config.Configuration.IcsUrl);
            LoadLinks(GoogleLinks, config.Configuration.GoogleIcsUrls);
            PruneFeeds(icsEvents, IcsLinks.Select(x => x.Url));
            PruneFeeds(googleEvents, GoogleLinks.Select(x => x.Url));
            MergeFeedEvents();
            notifications.Reconcile(events.Values);
            UpdateUpcoming(DateTime.Now);
            ClientId = config.Configuration.ClientId;
            TenantId = config.Configuration.TenantId;
            sourcesRevision++;
            nextRefresh = DateTime.MinValue;
            ResetSourceStatuses();
            SourcesMessage = Text.Get("SourcesSaved");
        }
        catch (ArgumentException ex) { SourcesMessage = ex.Message; }
        catch (Exception ex)
        {
            logger.LogError(ex, "Unable to save calendar sources.");
            SourcesMessage = Text.Get("SettingsSaveError");
        }
    }

    private static string GetLinkValues(IEnumerable<CalendarLinkViewModel> links)
    {
        if (links.Any(x => x.Url.Contains('\r') || x.Url.Contains('\n')))
            throw new ArgumentException(Text.Get("OneLinkPerLine"));
        return string.Join("\n", links.Select(x => x.Url));
    }

    private static void LoadLinks(ObservableCollection<CalendarLinkViewModel> links, string value)
    {
        links.Clear();
        foreach (string url in value.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            links.Add(new CalendarLinkViewModel(url));
    }

    [RelayCommand]
    private void AddIcsLink() => IcsLinks.Add(new CalendarLinkViewModel());

    [RelayCommand]
    private void AddGoogleLink() => GoogleLinks.Add(new CalendarLinkViewModel());

    [RelayCommand]
    private void RemoveIcsLink(CalendarLinkViewModel link) => IcsLinks.Remove(link);

    [RelayCommand]
    private void RemoveGoogleLink(CalendarLinkViewModel link) => GoogleLinks.Remove(link);

    [RelayCommand]
    private void Refresh()
    {
        sourcesRevision++;
        nextRefresh = DateTime.MinValue;
        ResetSourceStatuses();
        Status = refreshing ? Text.Get("RefreshQueued") : Text.Get("Refreshing");
    }

    private void ResetSourceStatuses()
    {
        GraphStatus = OutlookStatus = Text.Get("Waiting");
        GraphHealth = OutlookHealth = SourceHealth.Pending;
        if (ClientId.Trim() != config.Configuration.ClientId || TenantId.Trim() != config.Configuration.TenantId) MarkGraphPending();
        if (OutlookClassicEnabled != config.Configuration.OutlookClassicEnabled)
            OutlookStatus = Text.Get("SettingChanged");
        ResetLinks(IcsLinks, config.Configuration.IcsUrl);
        ResetLinks(GoogleLinks, config.Configuration.GoogleIcsUrls);
    }

    private static void ResetLinks(IEnumerable<CalendarLinkViewModel> links, string savedUrls)
    {
        var saved = savedUrls.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .ToHashSet(StringComparer.Ordinal);
        foreach (var link in links)
        {
            link.Status = saved.Contains(link.Url.Trim()) ? Text.Get("WaitingPeriod") : Text.Get("LinkChanged");
            link.Health = SourceHealth.Pending;
        }
    }

    [RelayCommand]
    private void OpenLogs()
    {
        try
        {
            string path = System.IO.Path.Combine(config.DirectoryPath, "Logs");
            System.IO.Directory.CreateDirectory(path);
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            logger.LogError(ex, "Unable to open the logs directory.");
            Status = Text.Get("LogsError");
        }
    }

    partial void OnPlaySoundChanged(bool value)
    {
        bool old = config.Configuration.PlaySound;
        try { config.Configuration.PlaySound = value; config.Save(); }
        catch (Exception ex) { config.Configuration.PlaySound = old; playSound = old; OnPropertyChanged(nameof(PlaySound)); logger.LogError(ex, "Unable to save settings."); Status = Text.Get("SettingsError"); }
    }

    partial void OnReminderMinutesChanged(string value) => ReminderSettingsMessage = "";

    partial void OnLanguageChanged(string value)
    {
        string old = config.Configuration.Language;
        if (value is not ("fr" or "en"))
        {
            language = old;
            OnPropertyChanged(nameof(Language));
            return;
        }
        try
        {
            config.Configuration.Language = value;
            config.Save();
            LanguageMessage = value == CultureInfo.CurrentUICulture.TwoLetterISOLanguageName
                ? "" : Text.Get("LanguageRestart");
        }
        catch (Exception ex)
        {
            config.Configuration.Language = old;
            language = old;
            OnPropertyChanged(nameof(Language));
            logger.LogError(ex, "Unable to save the language.");
            LanguageMessage = Text.Get("LanguageSaveError");
        }
    }

    partial void OnClientIdChanged(string value) => MarkGraphPending();
    partial void OnTenantIdChanged(string value) => MarkGraphPending();
    partial void OnOutlookClassicEnabledChanged(bool value)
    {
        OutlookHealth = SourceHealth.Pending;
        OutlookStatus = Text.Get("SettingChanged");
    }

    private void MarkGraphPending()
    {
        GraphHealth = SourceHealth.Pending;
        GraphStatus = Text.Get("SettingsChanged");
    }

    partial void OnStartWithWindowsChanged(bool value)
    {
        try { startup.SetEnabled(value); }
        catch (Exception ex) { logger.LogError(ex, "Unable to change startup setting."); Status = Text.Format("StartupSettingError", ex.Message); startWithWindows = startup.IsEnabled(); OnPropertyChanged(nameof(StartWithWindows)); }
    }

    partial void OnIsDarkThemeChanged(bool value)
    {
        bool old = config.Configuration.DarkTheme;
        try
        {
            theme.Apply(value);
            config.Configuration.DarkTheme = value;
            config.Save();
        }
        catch (Exception ex)
        {
            config.Configuration.DarkTheme = old;
            isDarkTheme = old;
            OnPropertyChanged(nameof(IsDarkTheme));
            try { theme.Apply(old); }
            catch (Exception restoreException) { logger.LogError(restoreException, "Unable to restore the previous theme."); }
            logger.LogError(ex, "Unable to save or apply the theme.");
            Status = Text.Get("ThemeError");
        }
    }

    [RelayCommand]
    private async Task ConnectAsync()
    {
        if (IsBusy || !ShowGraphConnect) return;
        IsBusy = true;
        int revision = sourcesRevision;
        try
        {
            await calendar.SignInAsync();
            if (revision == sourcesRevision && ShowGraphConnect)
            {
                sourcesRevision++;
                GraphSignInRequired = false;
                GraphHealth = SourceHealth.Pending;
                GraphStatus = Text.Get("SignedIn");
                Status = GraphStatus;
                nextRefresh = DateTime.MinValue;
            }
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Microsoft account sign-in failed.");
            if (revision == sourcesRevision && ShowGraphConnect)
                Status = Text.Get("SignInError");
        }
        finally { IsBusy = false; }
    }

    public void Pause()
    {
        pausedUntil = DateTime.Now.AddMinutes(30);
        notifications.CloseAll();
        Status = Text.Format("Paused", pausedUntil);
    }

    private async void OnTick(object? sender, EventArgs e)
    {
        var now = DateTime.Now;
        if (!refreshing && now >= nextRefresh)
        {
            refreshing = true;
            nextRefresh = now.AddSeconds(60);
            int revision = sourcesRevision;
            try
            {
                var result = await calendar.GetEventsAsync(now);
                if (revision != sourcesRevision) return;
                if (ClientId.Trim() == config.Configuration.ClientId && TenantId.Trim() == config.Configuration.TenantId)
                {
                    GraphStatus = result.Graph.Status;
                    GraphHealth = HealthOf(result.Graph);
                    GraphSignInRequired = result.Graph.RequiresSignIn;
                }
                if (OutlookClassicEnabled == config.Configuration.OutlookClassicEnabled)
                {
                    OutlookStatus = result.Outlook.Status;
                    OutlookHealth = HealthOf(result.Outlook);
                }
                UpdateFeedResults(IcsLinks, icsEvents, result.IcsFeeds, now);
                UpdateFeedResults(GoogleLinks, googleEvents, result.GoogleFeeds, now);
                foreach (var key in events.Where(x => x.Value.End <= now || (x.Value.Start >= now &&
                    SourceSucceeded(x.Value, result)))
                    .Select(x => x.Key).ToList()) events.Remove(key);
                foreach (var item in result.Graph.Events.Concat(result.Outlook.Events)) events[item.Key] = item;
                MergeFeedEvents();
                notifications.Reconcile(events.Values);
                UpdateUpcoming(now);
                string summary = !result.Sources.Any(x => x.Enabled) ? Text.Get("NoSources") :
                    result.Sources.Any(x => x.Enabled && !x.Succeeded) ? Text.Get("SourcesUnavailable") : Text.Get("SourcesRefreshed");
                Status = pausedUntil > now ? Text.Format("PausedSummary", pausedUntil, summary) : $"{summary} · {now:t}";
            }
            catch (Exception ex)
            {
                logger.LogError(ex, "Calendar refresh failed.");
                if (revision == sourcesRevision)
                    Status = Text.Get("RefreshError");
            }
            finally { refreshing = false; }
        }
        foreach (var key in events.Where(x => x.Value.End <= DateTime.Now).Select(x => x.Key).ToList()) events.Remove(key);
        notifications.Reconcile(events.Values);
        if (DateTime.Now < pausedUntil) return;
        try
        {
            foreach (var meeting in reminders.Due(events.Values.ToList(), DateTime.Now))
                notifications.Show(meeting);
        }
        catch (Exception ex) { logger.LogError(ex, "Unable to display reminder."); Status = Text.Get("ReminderDisplayError"); }
    }

    private static bool SourceSucceeded(CalendarEvent item, CalendarReadResult result)
    {
        if (item.Id.StartsWith("graph:", StringComparison.Ordinal)) return result.Graph.Succeeded;
        if (item.Id.StartsWith("outlook:", StringComparison.Ordinal)) return result.Outlook.Succeeded;
        return false;
    }

    private static SourceHealth HealthOf(CalendarSourceResult result) =>
        !result.Enabled ? SourceHealth.Pending : result.Succeeded ? SourceHealth.Healthy : SourceHealth.Error;

    private static void UpdateFeedResults(ObservableCollection<CalendarLinkViewModel> links,
        Dictionary<string, Dictionary<string, CalendarEvent>> cache, IReadOnlyList<CalendarFeedResult> results, DateTime now)
    {
        foreach (var result in results)
        {
            foreach (var link in links.Where(x => string.Equals(x.Url.Trim(), result.Url, StringComparison.Ordinal)))
            {
                link.Status = result.Status;
                link.Health = result.Succeeded ? SourceHealth.Healthy : SourceHealth.Error;
            }
            if (!cache.TryGetValue(result.Url, out var current)) cache[result.Url] = current = new();
            foreach (string key in current.Where(x => x.Value.End <= now || (result.Succeeded && x.Value.Start >= now))
                         .Select(x => x.Key).ToList()) current.Remove(key);
            if (result.Succeeded) foreach (var item in result.Events) current[item.Key] = item;
        }
    }

    private static void PruneFeeds(Dictionary<string, Dictionary<string, CalendarEvent>> cache, IEnumerable<string> urls)
    {
        var saved = urls.ToHashSet(StringComparer.Ordinal);
        foreach (string url in cache.Keys.Where(x => !saved.Contains(x)).ToList()) cache.Remove(url);
    }

    private void MergeFeedEvents()
    {
        RemoveSourceEvents("ics:");
        RemoveSourceEvents("google:");
        foreach (var item in icsEvents.Values.Concat(googleEvents.Values).SelectMany(x => x.Values).Where(x => x.End > DateTime.Now))
            events[item.Key] = item;
    }

    private void RemoveSourceEvents(string prefix)
    {
        foreach (var key in events.Where(x => x.Value.Id.StartsWith(prefix, StringComparison.Ordinal)).Select(x => x.Key).ToList())
            events.Remove(key);
    }

    private void UpdateUpcoming(DateTime now)
    {
        Upcoming.Clear();
        foreach (var item in events.Values.Where(x => x.Start >= now).OrderBy(x => x.Start)) Upcoming.Add(item);
    }
}
