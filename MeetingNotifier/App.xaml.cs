using System.IO;
using System.Windows;
using MeetingNotifier.Services;
using MeetingNotifier.ViewModels;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Forms = System.Windows.Forms;
using System.Globalization;
using MeetingNotifier.Localization;

namespace MeetingNotifier;

public partial class App : System.Windows.Application
{
    private ServiceProvider? services;
    private Forms.NotifyIcon? tray;
    private System.Drawing.Icon? trayIcon;
    private MainWindow? mainWindow;
    private bool exiting;
    private Mutex? instanceMutex;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        try
        {
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("fr");
            instanceMutex = new Mutex(true, @"Local\MeetingNotifier.SingleInstance", out bool created);
            if (!created)
            {
                System.Windows.MessageBox.Show(Text.Get("AlreadyRunning"),
                    "Meeting Reminder", MessageBoxButton.OK, MessageBoxImage.Information);
                Shutdown();
                return;
            }
            var config = new ConfigurationService();
            config.Load(applyLanguage: true);
            Resources.MergedDictionaries[1] = new ResourceDictionary
            {
                Source = new Uri("/MeetingNotifier;component/Themes/Styles.xaml", UriKind.Relative)
            };
            var registrations = new ServiceCollection();
            registrations.AddLogging(builder => builder.AddFile(Path.Combine(config.DirectoryPath, "Logs", "meeting-notifier-{Date}.log")));
            registrations.AddSingleton(config);
            registrations.AddSingleton<ThemeService>();
            registrations.AddSingleton<GraphAuthenticationService>();
            registrations.AddSingleton<IGraphCalendarSource, GraphCalendarReader>();
            registrations.AddSingleton<IOutlookCalendarSource, OutlookCalendarSource>();
            registrations.AddSingleton<IIcsCalendarSource, IcsCalendarSource>();
            registrations.AddSingleton<CalendarService>();
            registrations.AddSingleton<ReminderService>();
            registrations.AddSingleton<NotificationService>();
            registrations.AddSingleton<StartupService>();
            registrations.AddSingleton<MainViewModel>();
            services = registrations.BuildServiceProvider();
            var theme = services.GetRequiredService<ThemeService>();
            theme.Apply(config.Configuration.DarkTheme);
            var vm = services.GetRequiredService<MainViewModel>();
            mainWindow = new MainWindow { DataContext = vm };
            theme.RegisterWindow(mainWindow);
            mainWindow.Closing += (_, args) => { if (!exiting) { args.Cancel = true; mainWindow.Hide(); } };
            var menu = new Forms.ContextMenuStrip();
            menu.Items.Add(Text.Get("Open"), null, (_, _) => Open());
            menu.Items.Add(Text.Get("PauseThirty"), null, (_, _) => vm.Pause());
            menu.Items.Add(Text.Get("Exit"), null, (_, _) => ExitApplication());
            using (var stream = typeof(App).Assembly.GetManifestResourceStream("MeetingNotifier.Assets.MeetingReminder.ico")
                ?? throw new InvalidOperationException("Application icon not found."))
            using (var icon = new System.Drawing.Icon(stream))
                trayIcon = (System.Drawing.Icon)icon.Clone();
            tray = new Forms.NotifyIcon
            {
                Icon = trayIcon,
                Text = "Meeting Reminder",
                ContextMenuStrip = menu,
                Visible = true
            };
            tray.DoubleClick += (_, _) => Open();
            mainWindow.Show();
        }
        catch (Exception ex)
        {
            System.Windows.MessageBox.Show(Text.Format("StartupFailed", ex.Message),
                "Meeting Reminder", MessageBoxButton.OK, MessageBoxImage.Error);
            Shutdown(1);
        }
    }

    private void Open()
    {
        if (mainWindow is null) return;
        mainWindow.Show();
        if (mainWindow.WindowState == WindowState.Minimized) mainWindow.WindowState = WindowState.Normal;
        mainWindow.Activate();
    }

    private void ExitApplication()
    {
        exiting = true;
        Shutdown();
    }

    protected override void OnExit(ExitEventArgs e)
    {
        if (tray is not null) { tray.Visible = false; tray.ContextMenuStrip?.Dispose(); tray.Dispose(); }
        trayIcon?.Dispose();
        services?.Dispose();
        instanceMutex?.Dispose();
        base.OnExit(e);
    }
}
