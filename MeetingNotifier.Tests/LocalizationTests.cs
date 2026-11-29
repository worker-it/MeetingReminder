using System.Collections;
using System.Globalization;
using System.Resources;
using MeetingNotifier.Localization;
using MeetingNotifier.Services;

namespace MeetingNotifier.Tests;

public sealed class LocalizationTests
{
    [Fact]
    public void BothLanguagesHaveTheSameResourceKeys()
    {
        var resources = new ResourceManager("MeetingNotifier.Localization.Strings", typeof(Text).Assembly);
        using var english = resources.GetResourceSet(CultureInfo.GetCultureInfo("en"), true, true)!;
        using var french = resources.GetResourceSet(CultureInfo.GetCultureInfo("fr"), true, false)!;
        var enKeys = english.Cast<DictionaryEntry>().Select(x => (string)x.Key).Order().ToArray();
        var frKeys = french.Cast<DictionaryEntry>().Select(x => (string)x.Key).Order().ToArray();
        Assert.NotEmpty(enKeys);
        Assert.Equal(enKeys, frKeys);
        foreach (string key in enKeys)
        {
            string en = (string)english.GetObject(key)!;
            string fr = (string)french.GetObject(key)!;
            var enFields = System.Text.RegularExpressions.Regex.Matches(en, @"\{\d+(?::[^}]*)?\}").Select(x => x.Value).Order().ToArray();
            var frFields = System.Text.RegularExpressions.Regex.Matches(fr, @"\{\d+(?::[^}]*)?\}").Select(x => x.Value).Order().ToArray();
            Assert.Equal(enFields, frFields);
        }
    }

    [Fact]
    public void SavedLanguageIsAppliedWhenConfigurationLoads()
    {
        string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
        var original = CultureInfo.CurrentUICulture;
        try
        {
            var config = new ConfigurationService(directory);
            config.Load();
            Assert.Equal("fr", config.Configuration.Language);
            config.Configuration.Language = "en";
            config.Save();
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("fr");
            new ConfigurationService(directory).Load(applyLanguage: true);
            Assert.Equal("en", CultureInfo.CurrentUICulture.TwoLetterISOLanguageName);
            Assert.Equal("Refresh", Text.Get("Refresh"));
        }
        finally
        {
            CultureInfo.CurrentUICulture = original;
            if (Directory.Exists(directory)) Directory.Delete(directory, true);
        }
    }
}
