using System.Globalization;
using System.Resources;
using System.Windows.Markup;

namespace MeetingNotifier.Localization;

public static class Text
{
    private static readonly ResourceManager Resources = new("MeetingNotifier.Localization.Strings", typeof(Text).Assembly);

    public static string Get(string key) =>
        Resources.GetString(key, CultureInfo.CurrentUICulture)
        ?? throw new MissingManifestResourceException($"Missing localized string: {key}");

    public static string Format(string key, params object[] arguments) =>
        string.Format(CultureInfo.CurrentCulture, Get(key), arguments);
}

[MarkupExtensionReturnType(typeof(string))]
public sealed class TextExtension(string key) : MarkupExtension
{
    public override object ProvideValue(IServiceProvider serviceProvider) => Text.Get(key);
}
