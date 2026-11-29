using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using Microsoft.Extensions.Logging;

namespace MeetingNotifier.Services;

public sealed class ThemeService(ILogger<ThemeService> logger)
{
    private bool isDark;

    public void Apply(bool dark)
    {
        var application = System.Windows.Application.Current
            ?? throw new InvalidOperationException("The WPF application is not available.");
        var theme = new ResourceDictionary
        {
            Source = new Uri(dark ? "/MeetingNotifier;component/Themes/Dark.xaml" : "/MeetingNotifier;component/Themes/Light.xaml", UriKind.Relative)
        };
        application.Resources.MergedDictionaries[0] = theme;
        isDark = dark;
        foreach (Window window in application.Windows)
            ApplyTitleBar(window);
    }

    public void RegisterWindow(Window window)
    {
        window.SourceInitialized += (_, _) => ApplyTitleBar(window);
        if (new WindowInteropHelper(window).Handle != IntPtr.Zero) ApplyTitleBar(window);
    }

    private void ApplyTitleBar(Window window)
    {
        var handle = new WindowInteropHelper(window).Handle;
        if (handle == IntPtr.Zero) return;
        if (!OperatingSystem.IsWindowsVersionAtLeast(10, 0, 19041))
        {
            if (isDark) logger.LogWarning("A dark title bar is not supported on this Windows version.");
            return;
        }

        SetWindowAttribute(handle, 20, isDark ? 1 : 0);
        if (OperatingSystem.IsWindowsVersionAtLeast(10, 0, 22000))
        {
            SetWindowAttribute(handle, 35, isDark ? 0x00362C1C : -1);
            SetWindowAttribute(handle, 36, isDark ? 0x00F8F5ED : -1);
        }
    }

    private void SetWindowAttribute(IntPtr handle, int attribute, int value)
    {
        int result = DwmSetWindowAttribute(handle, attribute, ref value, sizeof(int));
        if (result < 0)
            logger.LogWarning("Unable to apply title bar attribute {Attribute}; HRESULT {Result:X8}.", attribute, result);
    }

    [DllImport("dwmapi.dll", ExactSpelling = true)]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);
}
