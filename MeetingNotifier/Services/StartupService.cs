using System.IO;
using Microsoft.Win32;
using MeetingNotifier.Localization;

namespace MeetingNotifier.Services;

public sealed class StartupService
{
    private const string KeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string Name = "MeetingNotifier";

    public bool IsEnabled()
    {
        using var key = Registry.CurrentUser.OpenSubKey(KeyPath);
        return key?.GetValue(Name) is string;
    }

    public void SetEnabled(bool enabled)
    {
        using var key = Registry.CurrentUser.CreateSubKey(KeyPath)
            ?? throw new InvalidOperationException(Text.Get("StartupRegistryError"));
        if (enabled)
        {
            string path = Environment.ProcessPath ?? throw new InvalidOperationException(Text.Get("ExecutablePathError"));
            if (string.Equals(Path.GetFileNameWithoutExtension(path), "dotnet", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException(Text.Get("PublishedExecutableRequired"));
            key.SetValue(Name, $"\"{path}\"");
        }
        else key.DeleteValue(Name, false);
    }
}
