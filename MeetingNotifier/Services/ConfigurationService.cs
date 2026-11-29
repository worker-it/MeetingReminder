using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using MeetingNotifier.Models;
using MeetingNotifier.Localization;
using System.Globalization;

namespace MeetingNotifier.Services;

public sealed class ConfigurationService
{
    private const int MaxReminderOffsetMinutes = 5256000;
    private static readonly JsonSerializerOptions Options = new() { WriteIndented = true };
    private static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);
    public string DirectoryPath { get; }
    public string ConfigPath => Path.Combine(DirectoryPath, "config.json");
    public string StatePath => Path.Combine(DirectoryPath, "state.json");
    public ReminderConfiguration Configuration { get; private set; } = new();

    public ConfigurationService() : this(Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "MeetingNotifier")) { }

    public ConfigurationService(string directoryPath) => DirectoryPath = directoryPath;

    public void Load(bool applyLanguage = false)
    {
        Directory.CreateDirectory(DirectoryPath);
        Directory.CreateDirectory(Path.Combine(DirectoryPath, "Logs"));
        if (!File.Exists(ConfigPath))
        {
            if (applyLanguage) CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(Configuration.Language);
            Save();
            return;
        }

        var stored = JsonSerializer.Deserialize<StoredConfiguration>(File.ReadAllText(ConfigPath))
            ?? throw new InvalidDataException(Text.Get("ConfigEmpty"));
        if (stored.Language is not ("fr" or "en"))
            throw new InvalidDataException(Text.Get("InvalidLanguage"));
        if (applyLanguage) CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(stored.Language);
        if (stored.ReminderMinutes is null || !ValidReminderMinutes(stored.ReminderMinutes))
            throw new InvalidDataException(Text.Get("InvalidOffsets"));
        if (stored.LinksFormatVersion is not null &&
            (stored.LinksFormatVersion != 1 || stored.ProtectedIcsUrl is null || stored.ProtectedGoogleIcsUrls is null))
            throw new InvalidDataException(Text.Get("InvalidEncryptedConfig"));
        if ((stored.IcsUrl is not null && stored.ProtectedIcsUrl is not null) ||
            (stored.GoogleIcsUrls is not null && stored.ProtectedGoogleIcsUrls is not null))
            throw new InvalidDataException(Text.Get("DuplicateLinks"));

        var loaded = new ReminderConfiguration
        {
            ReminderMinutes = stored.ReminderMinutes,
            PlaySound = stored.PlaySound,
            DarkTheme = stored.DarkTheme,
            Language = stored.Language,
            OutlookClassicEnabled = stored.OutlookClassicEnabled,
            ClientId = stored.ClientId,
            TenantId = stored.TenantId,
            IcsUrl = stored.ProtectedIcsUrl is null ? stored.IcsUrl ?? "" : Unprotect(stored.ProtectedIcsUrl),
            GoogleIcsUrls = stored.ProtectedGoogleIcsUrls is null ? stored.GoogleIcsUrls ?? "" : Unprotect(stored.ProtectedGoogleIcsUrls)
        };
        if (stored.IcsUrl is not null || stored.GoogleIcsUrls is not null)
            WriteConfiguration(loaded);
        Configuration = loaded;
    }

    public void Save() => WriteConfiguration(Configuration);

    private static bool ValidReminderMinutes(IReadOnlyCollection<int> minutes) =>
        minutes.Count > 0 && minutes.All(x => x >= -MaxReminderOffsetMinutes && x <= MaxReminderOffsetMinutes);

    public void SaveReminderSettings(IReadOnlyCollection<int> minutes)
    {
        if (!ValidReminderMinutes(minutes))
            throw new ArgumentException(Text.Get("OffsetRange"));

        var oldMinutes = Configuration.ReminderMinutes;
        Configuration.ReminderMinutes = minutes.Distinct().OrderDescending().ToList();
        try { Save(); }
        catch
        {
            Configuration.ReminderMinutes = oldMinutes;
            throw;
        }
    }

    public void SaveCalendarSources(string clientId, string tenantId, string icsUrl, string googleIcsUrls, bool outlookClassicEnabled)
    {
        clientId = clientId.Trim();
        tenantId = tenantId.Trim();
        if ((clientId.Length == 0) != (tenantId.Length == 0) ||
            (clientId.Length > 0 && !Guid.TryParse(clientId, out _)))
            throw new ArgumentException(Text.Get("InvalidClient"));
        if (tenantId.Length > 0 && (Uri.CheckHostName(tenantId) != UriHostNameType.Dns &&
            !Guid.TryParse(tenantId, out _)))
            throw new ArgumentException(Text.Get("InvalidTenant"));
        icsUrl = NormalizeUrls(icsUrl);
        googleIcsUrls = NormalizeUrls(googleIcsUrls);

        var updated = new ReminderConfiguration
        {
            ReminderMinutes = Configuration.ReminderMinutes,
            PlaySound = Configuration.PlaySound,
            DarkTheme = Configuration.DarkTheme,
            Language = Configuration.Language,
            OutlookClassicEnabled = outlookClassicEnabled,
            ClientId = clientId,
            TenantId = tenantId,
            IcsUrl = icsUrl,
            GoogleIcsUrls = googleIcsUrls
        };
        WriteConfiguration(updated);
        Configuration.ClientId = clientId;
        Configuration.TenantId = tenantId;
        Configuration.IcsUrl = icsUrl;
        Configuration.GoogleIcsUrls = googleIcsUrls;
        Configuration.OutlookClassicEnabled = outlookClassicEnabled;
    }

    private static string NormalizeUrls(string value)
    {
        var urls = value.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Distinct(StringComparer.Ordinal).ToArray();
        if (urls.Any(url => !Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
            uri.Scheme != Uri.UriSchemeHttps || !string.IsNullOrEmpty(uri.UserInfo)))
            throw new ArgumentException(Text.Get("InvalidIcsLink"));
        return string.Join("\n", urls);
    }

    private void WriteConfiguration(ReminderConfiguration configuration) => WriteJson(ConfigPath, new StoredConfiguration
    {
        ReminderMinutes = configuration.ReminderMinutes,
        PlaySound = configuration.PlaySound,
        DarkTheme = configuration.DarkTheme,
        Language = configuration.Language,
        OutlookClassicEnabled = configuration.OutlookClassicEnabled,
        ClientId = configuration.ClientId,
        TenantId = configuration.TenantId,
        LinksFormatVersion = 1,
        ProtectedIcsUrl = Protect(configuration.IcsUrl),
        ProtectedGoogleIcsUrls = Protect(configuration.GoogleIcsUrls)
    });

    private static string Protect(string value) => string.IsNullOrEmpty(value) ? "" :
        Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(value), null, DataProtectionScope.CurrentUser));

    private static string Unprotect(string value)
    {
        if (value.Length == 0) return "";
        try
        {
            return StrictUtf8.GetString(ProtectedData.Unprotect(Convert.FromBase64String(value), null, DataProtectionScope.CurrentUser));
        }
        catch (Exception ex) when (ex is CryptographicException or FormatException or DecoderFallbackException)
        {
            throw new InvalidDataException(Text.Get("DecryptError"), ex);
        }
    }

    private sealed class StoredConfiguration
    {
        public List<int> ReminderMinutes { get; set; } = new ReminderConfiguration().ReminderMinutes;
        public bool PlaySound { get; set; } = true;
        public bool DarkTheme { get; set; }
        public string Language { get; set; } = "fr";
        public bool OutlookClassicEnabled { get; set; }
        public string ClientId { get; set; } = "";
        public string TenantId { get; set; } = "";
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? LinksFormatVersion { get; set; }
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? IcsUrl { get; set; }
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? GoogleIcsUrls { get; set; }
        public string? ProtectedIcsUrl { get; set; }
        public string? ProtectedGoogleIcsUrls { get; set; }
    }

    public static void WriteJson<T>(string path, T value)
    {
        string temporary = path + ".tmp";
        File.WriteAllText(temporary, JsonSerializer.Serialize(value, Options));
        File.Move(temporary, path, true);
    }
}
