using MeetingNotifier.Services;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace MeetingNotifier.Tests;

public sealed class ConfigurationServiceTests : IDisposable
{
    private readonly string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));

    [Fact]
    public void SavesSourcesWithoutChangingReminderSettings()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        config.Configuration.PlaySound = false;
        config.Configuration.DarkTheme = true;
        config.Configuration.Language = "en";
        config.Configuration.ReminderMinutes = [20, 5];
        string client = Guid.NewGuid().ToString();
        config.SaveCalendarSources($" {client} ", " tenant.example ", " https://example.test/calendar ", " https://example.test/google ", true);

        var reloaded = new ConfigurationService(directory);
        reloaded.Load();
        Assert.Equal(client, reloaded.Configuration.ClientId);
        Assert.Equal("tenant.example", reloaded.Configuration.TenantId);
        Assert.Equal("https://example.test/calendar", reloaded.Configuration.IcsUrl);
        Assert.Equal("https://example.test/google", reloaded.Configuration.GoogleIcsUrls);
        Assert.Equal([20, 5], reloaded.Configuration.ReminderMinutes);
        Assert.False(reloaded.Configuration.PlaySound);
        Assert.True(reloaded.Configuration.DarkTheme);
        Assert.Equal("en", reloaded.Configuration.Language);
        Assert.True(reloaded.Configuration.OutlookClassicEnabled);
        string disk = File.ReadAllText(config.ConfigPath);
        Assert.DoesNotContain("https://example.test/calendar", disk);
        Assert.DoesNotContain("https://example.test/google", disk);
    }

    [Theory]
    [InlineData("invalid", "tenant.example", "")]
    [InlineData("00000000-0000-0000-0000-000000000001", "", "")]
    [InlineData("", "tenant.example", "")]
    [InlineData("", "", "http://example.test/calendar")]
    [InlineData("", "", "https://user:password@example.test/calendar")]
    [InlineData("00000000-0000-0000-0000-000000000001", "https://tenant.example/path", "")]
    public void RejectsInvalidSourcesWithoutChangingSavedSettings(string client, string tenant, string url)
    {
        var config = new ConfigurationService(directory);
        config.Load();
        config.SaveCalendarSources("", "", "https://example.test/original", "", false);
        Assert.Throws<ArgumentException>(() => config.SaveCalendarSources(client, tenant, url, "", true));
        Assert.Equal("https://example.test/original", config.Configuration.IcsUrl);
        Assert.False(config.Configuration.OutlookClassicEnabled);
        var reloaded = new ConfigurationService(directory);
        reloaded.Load();
        Assert.Equal("https://example.test/original", reloaded.Configuration.IcsUrl);
    }

    [Fact]
    public void KeepsPreviousSettingsWhenSavingFails()
    {
        var config = new ConfigurationService(Path.Combine(directory, "missing"));
        Assert.ThrowsAny<IOException>(() => config.SaveCalendarSources("", "", "https://example.test/calendar", "", true));
        Assert.Empty(config.Configuration.IcsUrl);
    }

    [Fact]
    public void ReminderSettingsKeepSourcesAndRollBackOnFailure()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        config.SaveCalendarSources("", "", "https://example.test/calendar", "", true);
        config.SaveReminderSettings([0, 15, -5, 15]);
        Assert.Equal([15, 0, -5], config.Configuration.ReminderMinutes);
        var reloaded = new ConfigurationService(directory);
        reloaded.Load();
        Assert.Equal("https://example.test/calendar", reloaded.Configuration.IcsUrl);
        Assert.Equal([15, 0, -5], reloaded.Configuration.ReminderMinutes);
        Assert.Throws<ArgumentException>(() => config.SaveReminderSettings([]));
        Assert.Throws<ArgumentException>(() => config.SaveReminderSettings([int.MinValue]));
        Directory.CreateDirectory(config.ConfigPath + ".tmp");
        Assert.Throws<UnauthorizedAccessException>(() => config.SaveReminderSettings([1]));
        Assert.Equal([15, 0, -5], config.Configuration.ReminderMinutes);
    }

    [Fact]
    public void SavesMultipleLinksAndRejectsAnInvalidLineAtomically()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        config.SaveCalendarSources("", "", " https://example.test/one\r\nhttps://example.test/two\nhttps://example.test/one ", "", false);
        Assert.Equal("https://example.test/one\nhttps://example.test/two", config.Configuration.IcsUrl);
        Assert.Throws<ArgumentException>(() => config.SaveCalendarSources("", "", "https://example.test/one\nhttp://example.test/two", "", false));
        Assert.Throws<ArgumentException>(() => config.SaveCalendarSources("", "", "", "http://example.test/google", false));
        var reloaded = new ConfigurationService(directory);
        reloaded.Load();
        Assert.Equal(config.Configuration.IcsUrl, reloaded.Configuration.IcsUrl);
    }

    [Fact]
    public void MigratesExistingPlaintextFeedsAndKeepsSettings()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        File.WriteAllText(config.ConfigPath, JsonSerializer.Serialize(new
        {
            ReminderMinutes = new[] { 20, 5 },
            PlaySound = false,
            ClientId = "client",
            TenantId = "consumers",
            IcsUrl = "https://example.test/private-ics",
            GoogleIcsUrls = "https://example.test/private-google"
        }));

        config.Load();
        Assert.Equal("https://example.test/private-ics", config.Configuration.IcsUrl);
        Assert.Equal("https://example.test/private-google", config.Configuration.GoogleIcsUrls);
        Assert.Equal([20, 5], config.Configuration.ReminderMinutes);
        Assert.False(config.Configuration.PlaySound);
        string disk = File.ReadAllText(config.ConfigPath);
        Assert.DoesNotContain("private-ics", disk);
        Assert.DoesNotContain("private-google", disk);
        Assert.DoesNotContain("\"IcsUrl\"", disk);
        Assert.DoesNotContain("\"GoogleIcsUrls\"", disk);
        var reloaded = new ConfigurationService(directory);
        reloaded.Load();
        Assert.Equal(config.Configuration.IcsUrl, reloaded.Configuration.IcsUrl);
        Assert.Equal(config.Configuration.GoogleIcsUrls, reloaded.Configuration.GoogleIcsUrls);
    }

    [Fact]
    public void FailedMigrationLeavesExistingConfigurationIntact()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        string original = JsonSerializer.Serialize(new { IcsUrl = "https://example.test/private", GoogleIcsUrls = "" });
        File.WriteAllText(config.ConfigPath, original);
        Directory.CreateDirectory(config.ConfigPath + ".tmp");
        Assert.Throws<UnauthorizedAccessException>(() => new ConfigurationService(directory).Load());
        Assert.Equal(original, File.ReadAllText(config.ConfigPath));
    }

    [Fact]
    public void RejectsUnreadableProtectedLinksWithoutOverwritingConfiguration()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        config.SaveCalendarSources("", "", "https://example.test/private", "", false);
        var json = JsonNode.Parse(File.ReadAllText(config.ConfigPath))!;
        json["ProtectedIcsUrl"] = Convert.ToBase64String([1, 2, 3]);
        var damaged = json.ToJsonString();
        File.WriteAllText(config.ConfigPath, damaged);

        var reloaded = new ConfigurationService(directory);
        Assert.Throws<InvalidDataException>(() => reloaded.Load());
        Assert.Equal(damaged, File.ReadAllText(config.ConfigPath));
    }

    [Fact]
    public void RejectsIncompleteEncryptedConfigurationWithoutOverwritingIt()
    {
        var config = new ConfigurationService(directory);
        config.Load();
        config.SaveCalendarSources("", "", "", "https://example.test/private", false);
        var json = JsonNode.Parse(File.ReadAllText(config.ConfigPath))!;
        json.AsObject().Remove("ProtectedGoogleIcsUrls");
        string damaged = json.ToJsonString();
        File.WriteAllText(config.ConfigPath, damaged);
        Assert.Throws<InvalidDataException>(() => new ConfigurationService(directory).Load());
        Assert.Equal(damaged, File.ReadAllText(config.ConfigPath));
    }

    public void Dispose()
    {
        if (Directory.Exists(directory)) Directory.Delete(directory, true);
    }
}
