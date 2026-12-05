using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Interop;
using MeetingNotifier;
using MeetingNotifier.Models;
using MeetingNotifier.Services;
using MeetingNotifier.ViewModels;
using MeetingNotifier.Views;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Identity.Client;
using LogLevel = Microsoft.Extensions.Logging.LogLevel;

namespace MeetingNotifier.Tests;

public sealed class CalendarSourcesUiTests
{
    [Fact]
    public void SourceFieldsSaveThroughTheViewModel()
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
            try
            {
                CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("en");
                var app = new System.Windows.Application { ShutdownMode = System.Windows.ShutdownMode.OnExplicitShutdown };
                using var iconStream = typeof(App).Assembly.GetManifestResourceStream("MeetingNotifier.Assets.MeetingReminder.ico");
                Assert.NotNull(iconStream);
                using var icon = new System.Drawing.Icon(iconStream);
                Assert.True(icon.Width > 0);
                app.Resources.MergedDictionaries.Add(new System.Windows.ResourceDictionary
                {
                    Source = new Uri("/MeetingNotifier;component/Themes/Light.xaml", UriKind.Relative)
                });
                app.Resources.MergedDictionaries.Add(new System.Windows.ResourceDictionary
                {
                    Source = new Uri("/MeetingNotifier;component/Themes/Styles.xaml", UriKind.Relative)
                });
                var config = new ConfigurationService(directory);
                config.Load();
                config.Configuration.OutlookClassicEnabled = true;
                var reminder = new ReminderService(config, NullLogger<ReminderService>.Instance);
                var auth = new GraphAuthenticationService(config, NullLogger<GraphAuthenticationService>.Instance);
                var outlook = new TrackingOutlook();
                var calendar = new CalendarService(new GraphCalendarReader(auth), outlook, new IcsCalendarSource(config), config,
                    NullLogger<CalendarService>.Instance);
                var themeLog = new ThemeLog();
                var theme = new ThemeService(themeLog);
                theme.Apply(false);
                var notification = new NotificationService(reminder, config, theme, NullLogger<NotificationService>.Instance);
                var vm = new MainViewModel(calendar, reminder, notification, config, new StartupService(), theme, NullLogger<MainViewModel>.Instance);
                var window = new MainWindow { DataContext = vm, ShowInTaskbar = false, Opacity = 0 };
                theme.RegisterWindow(window);
                window.Show();
                window.UpdateLayout();
                AssertTitleBar(window, false);
                Assert.Equal("Meeting Reminder", window.Title);
                var sourcesBorder = Assert.IsType<Border>(window.FindName("SourcesBorder"));
                var expander = Assert.IsType<Expander>(window.FindName("SourcesExpander"));
                var configuration = Assert.IsType<Expander>(window.FindName("ConfigurationExpander"));
                Assert.Same(expander, sourcesBorder.Child);
                Assert.Equal(ExpandDirection.Up, expander.ExpandDirection);
                Assert.False(expander.IsExpanded);
                Assert.False(configuration.IsExpanded);
                configuration.IsExpanded = true;
                Assert.False(expander.IsExpanded);
                window.UpdateLayout();
                var sound = Assert.IsType<CheckBox>(window.FindName("PlaySoundCheckBox"));
                Assert.True(sound.IsVisible);
                sound.IsChecked = false;
                Assert.False(config.Configuration.PlaySound);
                var language = Assert.IsType<ComboBox>(window.FindName("LanguageInput"));
                language.SelectedValue = "en";
                Assert.Equal("en", config.Configuration.Language);
                var savedLanguage = new ConfigurationService(directory);
                savedLanguage.Load();
                Assert.Equal("en", savedLanguage.Configuration.Language);
                language.SelectedValue = "fr";
                Assert.Equal("fr", config.Configuration.Language);
                Assert.Contains("restart", vm.LanguageMessage);
                savedLanguage.Load(applyLanguage: true);
                app.Resources.MergedDictionaries[1] = new System.Windows.ResourceDictionary
                {
                    Source = new Uri("/MeetingNotifier;component/Themes/Styles.xaml", UriKind.Relative)
                };
                var frenchWindow = new MainWindow { DataContext = vm, ShowInTaskbar = false, Opacity = 0 };
                theme.RegisterWindow(frenchWindow);
                frenchWindow.Show();
                Assert.Equal("Configuration", Assert.IsType<Expander>(frenchWindow.FindName("ConfigurationExpander")).Header);
                Assert.Contains("configuration", System.Windows.Automation.AutomationProperties.GetName(
                    Assert.IsType<Thumb>(frenchWindow.FindName("ConfigurationResizeThumb"))));
                Assert.Equal("Actualiser", Assert.IsType<Button>(frenchWindow.FindName("RefreshButton")).Content);
                Assert.IsType<Expander>(frenchWindow.FindName("SourcesExpander")).IsExpanded = true;
                frenchWindow.UpdateLayout();
                var frenchScroll = Assert.IsType<ScrollViewer>(frenchWindow.FindName("SourcesScroll"));
                var frenchBar = Assert.IsType<ScrollBar>(frenchScroll.Template.FindName("PART_VerticalScrollBar", frenchScroll));
                var frenchLineDown = Assert.IsType<RepeatButton>(frenchBar.Template.FindName("LineDown", frenchBar));
                Assert.Equal("Défiler vers le bas", System.Windows.Automation.AutomationProperties.GetName(frenchLineDown));
                var frenchIndicator = Assert.IsType<Button>(frenchWindow.FindName("GraphIndicator"));
                Assert.Contains("Cliquez pour ouvrir les journaux", Assert.IsType<string>(frenchIndicator.ToolTip));
                Assert.Contains("État Microsoft Graph", System.Windows.Automation.AutomationProperties.GetName(frenchIndicator));
                Assert.Equal("En attente d'enregistrement et de vérification.", new CalendarLinkViewModel().Status);
                var frenchReminderVm = new ReminderViewModel(
                    new CalendarEvent { Id = "french", Start = DateTime.Now.AddMinutes(2), End = DateTime.Now.AddHours(1) },
                    reminder, NullLogger<ReminderViewModel>.Instance);
                var frenchReminder = new ReminderWindow { ShowInTaskbar = false, Opacity = 0, DataContext = new[] { frenchReminderVm } };
                theme.RegisterWindow(frenchReminder);
                frenchReminder.Show();
                frenchReminder.UpdateLayout();
                Assert.Equal("Rappel de réunion", frenchReminder.Title);
                var frenchSnooze = ReminderElement<Button>(frenchReminder, frenchReminderVm, "SnoozeButton");
                Assert.Equal("Reporter", System.Windows.Automation.AutomationProperties.GetName(frenchSnooze));
                frenchReminder.Close();
                frenchWindow.Close();
                CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("en");
                app.Resources.MergedDictionaries[1] = new System.Windows.ResourceDictionary
                {
                    Source = new Uri("/MeetingNotifier;component/Themes/Styles.xaml", UriKind.Relative)
                };
                var minutes = Assert.IsType<TextBox>(window.FindName("ReminderMinutesInput"));
                var saveReminders = Assert.IsType<Button>(window.FindName("SaveReminderSettingsButton"));
                Assert.Null(window.FindName("RepeatMinutesInput"));
                Assert.Equal("15, 10, 5, 1, 0, -5", minutes.Text);
                minutes.Text = "20, 10, 0, -5";
                saveReminders.Command.Execute(null);
                Assert.Equal([20, 10, 0, -5], config.Configuration.ReminderMinutes);
                var savedReminders = new ConfigurationService(directory);
                savedReminders.Load();
                Assert.Equal([20, 10, 0, -5], savedReminders.Configuration.ReminderMinutes);
                minutes.Text = "15, erreur";
                saveReminders.Command.Execute(null);
                Assert.Contains("whole numbers", vm.ReminderSettingsMessage);
                Assert.Equal([20, 10, 0, -5], config.Configuration.ReminderMinutes);
                minutes.Text = "-5256001";
                Assert.Empty(vm.ReminderSettingsMessage);
                saveReminders.Command.Execute(null);
                Assert.Contains("whole numbers", vm.ReminderSettingsMessage);
                savedReminders.Load();
                Assert.Equal([20, 10, 0, -5], savedReminders.Configuration.ReminderMinutes);
                expander.IsExpanded = true;
                Assert.True(configuration.IsExpanded);
                window.UpdateLayout();
                var graphIndicator = Assert.IsType<Button>(window.FindName("GraphIndicator"));
                AssertIndicatorColors(graphIndicator, vm);
                var connect = Assert.IsType<Button>(window.FindName("GraphConnectButton"));
                Assert.Equal(System.Windows.Visibility.Collapsed, connect.Visibility);
                vm.GraphSignInRequired = true;
                Assert.Equal(System.Windows.Visibility.Visible, connect.Visibility);
                Assert.Equal("Connect a Microsoft account", connect.Content);
                vm.GraphSignInRequired = false;
                var header = Assert.IsAssignableFrom<ToggleButton>(FindVisualChildOrNull<ToggleButton>(expander));
                var content = Assert.IsType<Grid>(expander.Content);
                Assert.True(content.TranslatePoint(new System.Windows.Point(), expander).Y <
                            header.TranslatePoint(new System.Windows.Point(), expander).Y);
                window.Width = window.MinWidth;
                window.Height = window.MinHeight;
                window.UpdateLayout();
                var mainLayout = Assert.IsType<Grid>(window.FindName("MainLayout"));
                var scroll = Assert.IsType<ScrollViewer>(window.FindName("SourcesScroll"));
                var handle = Assert.IsType<Thumb>(window.FindName("SourceResizeThumb"));
                var settingsScroll = Assert.IsType<ScrollViewer>(window.FindName("ConfigurationScroll"));
                var settingsHandle = Assert.IsType<Thumb>(window.FindName("ConfigurationResizeThumb"));
                AssertScrollbar(scroll);
                var horizontalScroll = AssertHorizontalScrollbar();
                var hint = Assert.IsType<TextBlock>(window.FindName("TrayHint"));
                var status = Assert.IsType<TextBlock>(window.FindName("StatusText"));
                var hintY = hint.TranslatePoint(new System.Windows.Point(), mainLayout).Y;
                handle.RaiseEvent(new DragDeltaEventArgs(0, -1000));
                window.UpdateLayout();
                var resizedHintY = hint.TranslatePoint(new System.Windows.Point(), mainLayout).Y;
                Assert.True(Math.Abs(resizedHintY - hintY) < 0.1,
                    $"Hint moved from {hintY} to {resizedHintY}; layout={mainLayout.ActualHeight}, source={scroll.ActualHeight}, settings={settingsScroll.ActualHeight}, source max={scroll.MaxHeight}, settings max={settingsScroll.MaxHeight}");
                Assert.InRange(hint.TranslatePoint(new System.Windows.Point(0, hint.ActualHeight), mainLayout).Y, 0, mainLayout.ActualHeight);
                Assert.InRange(status.TranslatePoint(new System.Windows.Point(0, status.ActualHeight), mainLayout).Y, 0, mainLayout.ActualHeight);
                Assert.True(scroll.ActualHeight > 80);
                Assert.True(settingsScroll.ActualHeight >= 80);
                Assert.Null(window.FindName("MainScroll"));
                double sourcesBeforeSettingsResize = scroll.ActualHeight;
                settingsHandle.RaiseEvent(new DragDeltaEventArgs(0, -700));
                window.UpdateLayout();
                Assert.InRange(scroll.ActualHeight, sourcesBeforeSettingsResize - 0.1, sourcesBeforeSettingsResize + 0.1);
                resizedHintY = hint.TranslatePoint(new System.Windows.Point(), mainLayout).Y;
                Assert.True(Math.Abs(resizedHintY - hintY) < 0.1,
                    $"Hint moved from {hintY} to {resizedHintY}; layout={mainLayout.ActualHeight}, source={scroll.ActualHeight}, settings={settingsScroll.ActualHeight}, source max={scroll.MaxHeight}, settings max={settingsScroll.MaxHeight}");
                settingsHandle.RaiseEvent(new DragDeltaEventArgs(0, 1000));
                window.UpdateLayout();
                handle.RaiseEvent(new DragDeltaEventArgs(0, 1000));
                window.UpdateLayout();
                Assert.Equal(80, settingsScroll.Height);
                Assert.Equal(80, scroll.Height);
                var key = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice,
                    System.Windows.PresentationSource.FromVisual(window)!, 0, System.Windows.Input.Key.Up)
                { RoutedEvent = System.Windows.Input.Keyboard.KeyDownEvent };
                settingsHandle.RaiseEvent(key);
                Assert.True(key.Handled);
                Assert.Equal(100, settingsScroll.Height);
                Assert.Equal(80, scroll.Height);
                configuration.IsExpanded = false;
                window.Height = 1000;
                window.UpdateLayout();
                hintY = hint.TranslatePoint(new System.Windows.Point(), mainLayout).Y;
                for (int i = 0; i < 5; i++)
                {
                    handle.RaiseEvent(new DragDeltaEventArgs(0, -100));
                    window.UpdateLayout();
                    Assert.InRange(hint.TranslatePoint(new System.Windows.Point(), mainLayout).Y, hintY - 0.1, hintY + 0.1);
                }
                handle.RaiseEvent(new DragDeltaEventArgs(0, -1000));
                window.UpdateLayout();
                Assert.True(scroll.ActualHeight > window.ActualHeight / 2);
                Assert.InRange(hint.TranslatePoint(new System.Windows.Point(), mainLayout).Y, hintY - 0.1, hintY + 0.1);
                double largeSourceHeight = scroll.ActualHeight;
                window.Height = window.MinHeight;
                configuration.IsExpanded = true;
                window.UpdateLayout();
                Assert.InRange(hint.TranslatePoint(new System.Windows.Point(0, hint.ActualHeight), mainLayout).Y, 0, mainLayout.ActualHeight);
                Assert.InRange(status.TranslatePoint(new System.Windows.Point(0, status.ActualHeight), mainLayout).Y, 0, mainLayout.ActualHeight);
                Assert.InRange(settingsHandle.TranslatePoint(new System.Windows.Point(), mainLayout).Y, 0, mainLayout.ActualHeight);
                Assert.InRange(handle.TranslatePoint(new System.Windows.Point(), mainLayout).Y, 0, mainLayout.ActualHeight);
                Assert.True(Assert.IsType<ListBox>(window.FindName("UpcomingList")).ActualHeight > 0);
                saveReminders.BringIntoView();
                window.UpdateLayout();
                Assert.InRange(saveReminders.TranslatePoint(new System.Windows.Point(0, saveReminders.ActualHeight), settingsScroll).Y, 0, settingsScroll.ViewportHeight + 0.1);
                configuration.IsExpanded = false;
                window.Height = 1000;
                window.UpdateLayout();
                Assert.InRange(scroll.ActualHeight, largeSourceHeight - 0.1, largeSourceHeight + 0.1);
                configuration.IsExpanded = true;
                window.Width = 760;
                window.Height = 680;
                expander.IsExpanded = false;
                Assert.True(configuration.IsExpanded);
                configuration.IsExpanded = false;
                window.UpdateLayout();
                Assert.False(sound.IsVisible);
                configuration.IsExpanded = true;
                window.UpdateLayout();
                Assert.True(sound.IsVisible);
                Assert.False(sound.IsChecked);
                var now = DateTime.Now;
                var firstMeeting = new CalendarEvent { Id = "live-1", Subject = "First", Start = now.AddMinutes(4), End = now.AddHours(1) };
                var secondMeeting = new CalendarEvent { Id = "live-2", Subject = "Second", Start = now.AddMinutes(25), End = now.AddHours(1) };
                foreach (var due in reminder.Due([firstMeeting, secondMeeting], now)) notification.Show(due);
                var firstWindow = Assert.Single(app.Windows.OfType<ReminderWindow>());
                var liveItems = Assert.IsAssignableFrom<IList<ReminderViewModel>>(firstWindow.DataContext);
                Assert.Single(liveItems);
                foreach (var due in reminder.Due([secondMeeting], now.AddMinutes(5))) notification.Show(due);
                Assert.Same(firstWindow, Assert.Single(app.Windows.OfType<ReminderWindow>()));
                Assert.Equal(["First", "Second"], liveItems.Select(item => item.Subject));
                notification.Show(firstMeeting);
                Assert.Equal(2, liveItems.Count);
                var updatedMeeting = new CalendarEvent { Id = firstMeeting.Id, Subject = "Updated", Start = firstMeeting.Start, End = firstMeeting.End };
                notification.Reconcile([updatedMeeting, secondMeeting]);
                Assert.Equal("Updated", liveItems[0].Subject);
                liveItems[0].SnoozeUntilNextReminderCommand.Execute(null);
                Assert.Equal("Second", Assert.Single(liveItems).Subject);
                Assert.Same(firstWindow, Assert.Single(app.Windows.OfType<ReminderWindow>()));
                Assert.Empty(reminder.Due([updatedMeeting], now.AddSeconds(1)));
                notification.Show(updatedMeeting);
                Assert.Equal(2, liveItems.Count);
                notification.Reconcile([secondMeeting]);
                Assert.Equal("Second", Assert.Single(liveItems).Subject);
                notification.Reconcile([]);
                Assert.Empty(app.Windows.OfType<ReminderWindow>());
                notification.Show(secondMeeting);
                Assert.Single(app.Windows.OfType<ReminderWindow>());
                notification.CloseAll();
                Assert.Empty(app.Windows.OfType<ReminderWindow>());

                var manyMeetings = Enumerable.Range(0, 10).Select(i => new CalendarEvent
                {
                    Id = $"many-{i}", Subject = $"Meeting {i}", Start = DateTime.Now.AddMinutes(30 + i),
                    End = DateTime.Now.AddHours(2)
                }).ToArray();
                foreach (var item in manyMeetings.Reverse()) notification.Show(item);
                var groupedWindow = Assert.Single(app.Windows.OfType<ReminderWindow>());
                groupedWindow.UpdateLayout();
                var grouped = Assert.IsAssignableFrom<IList<ReminderViewModel>>(groupedWindow.DataContext);
                Assert.Equal(manyMeetings.Select(item => item.Subject), grouped.Select(item => item.Subject));
                var groupedScroll = Assert.IsType<ScrollViewer>(FindVisualChildOrNull<ScrollViewer>(groupedWindow));
                Assert.True(groupedScroll.ScrollableHeight > 0);
                var later = grouped[1];
                var laterButton = ReminderElement<Button>(groupedWindow, later, "SnoozeButton");
                laterButton.RaiseEvent(new System.Windows.RoutedEventArgs(Button.ClickEvent));
                var laterMenu = Assert.IsType<ContextMenu>(laterButton.ContextMenu);
                Assert.Same(later.SnoozeCommand, Assert.IsType<MenuItem>(laterMenu.Items[0]).Command);
                Assert.IsType<MenuItem>(laterMenu.Items[0]).Command.Execute(1);
                Assert.Equal(9, grouped.Count);
                Assert.Equal("Meeting 0", grouped[0].Subject);
                Assert.Same(groupedWindow, Assert.Single(app.Windows.OfType<ReminderWindow>()));
                laterMenu.IsOpen = false;
                grouped[1].DismissCommand.Execute(null);
                Assert.Equal(8, grouped.Count);
                Assert.Equal("Meeting 0", grouped[0].Subject);
                Assert.Equal("Meeting 3", grouped[1].Subject);
                groupedWindow.Close();
                Assert.Empty(grouped);
                notification.Show(manyMeetings[0]);
                Assert.Single(app.Windows.OfType<ReminderWindow>());
                notification.CloseAll();

                var testClock = new ReminderClock(DateTimeOffset.Now);
                var timedFirst = new ReminderViewModel(manyMeetings[0], reminder, NullLogger<ReminderViewModel>.Instance, testClock);
                var timedSecond = new ReminderViewModel(manyMeetings[1], reminder, NullLogger<ReminderViewModel>.Instance, testClock);
                var timedWindow = new ReminderWindow { DataContext = new[] { timedFirst, timedSecond }, ShowInTaskbar = false, Opacity = 0 };
                timedWindow.Show();
                var firstTiming = timedFirst.Timing;
                var secondTiming = timedSecond.Timing;
                var firstNext = timedFirst.NextReminderTiming;
                var secondNext = timedSecond.NextReminderTiming;
                testClock.Now = testClock.Now.AddSeconds(10);
                var timerFrame = new DispatcherFrame();
                var timerWait = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1300) };
                timerWait.Tick += (_, _) => { timerWait.Stop(); timerFrame.Continue = false; };
                timerWait.Start();
                Dispatcher.PushFrame(timerFrame);
                Assert.NotEqual(firstTiming, timedFirst.Timing);
                Assert.NotEqual(secondTiming, timedSecond.Timing);
                Assert.NotEqual(firstNext, timedFirst.NextReminderTiming);
                Assert.NotEqual(secondNext, timedSecond.NextReminderTiming);
                timedWindow.Close();

                var reminderWindow = new ReminderWindow { ShowInTaskbar = false, Opacity = 0 };
                theme.RegisterWindow(reminderWindow);
                var meeting = new CalendarEvent { Id = "snooze-ui", Subject = "Test", Start = DateTime.Now.AddMinutes(16), End = DateTime.Now.AddHours(1) };
                var reminderVm = new ReminderViewModel(meeting, reminder, NullLogger<ReminderViewModel>.Instance);
                bool closeRequested = false;
                reminderVm.CloseRequested += (_, _) => closeRequested = true;
                reminderWindow.DataContext = new[] { reminderVm };
                reminderWindow.Show();
                reminderWindow.UpdateLayout();
                AssertTitleBar(reminderWindow, false);
                Assert.Equal("Meeting reminder", reminderWindow.Title);
                var snoozeButton = ReminderElement<Button>(reminderWindow, reminderVm, "SnoozeButton");
                var nextReminderText = ReminderElement<TextBlock>(reminderWindow, reminderVm, "NextReminderText");
                var snoozeNext = ReminderElement<Button>(reminderWindow, reminderVm, "SnoozeUntilNextReminderButton");
                Assert.Equal(reminderVm.NextReminderTiming, nextReminderText.Text);
                Assert.Equal("Snooze until next reminder", snoozeNext.Content);
                Assert.True(snoozeNext.IsEnabled);
                Assert.Equal("Snooze", System.Windows.Automation.AutomationProperties.GetName(snoozeButton));
                snoozeButton.RaiseEvent(new System.Windows.RoutedEventArgs(Button.ClickEvent));
                var menu = Assert.IsType<ContextMenu>(snoozeButton.ContextMenu);
                Assert.True(menu.IsOpen);
                menu.UpdateLayout();
                Assert.True(menu.IsKeyboardFocusWithin);
                var choices = menu.Items.Cast<MenuItem>().ToArray();
                Assert.Equal([1, 2, 5, 10, 15], choices.Select(x => (int)x.CommandParameter).ToArray());
                Assert.Equal(["1 minute", "2 minutes", "5 minutes", "10 minutes", "15 minutes"], choices.Select(x => Assert.IsType<string>(x.Header)).ToArray());
                Assert.All(choices, choice => Assert.Same(reminderVm.SnoozeCommand, choice.Command));
                Assert.All(choices, choice => Assert.True(choice.IsEnabled));
                var originalStart = meeting.Start;
                meeting.Start = DateTime.Now.AddMinutes(4);
                reminderVm.Refresh();
                Assert.Equal([true, true, false, false, false], choices.Select(choice => choice.IsEnabled).ToArray());
                meeting.Start = DateTime.Now.AddSeconds(30);
                reminderVm.Refresh();
                Assert.False(snoozeButton.IsEnabled);
                Assert.True(snoozeNext.IsEnabled);
                Assert.All(choices, choice => Assert.False(choice.IsEnabled));
                meeting.Start = originalStart;
                reminderVm.Refresh();
                choices[4].Command.Execute(choices[4].CommandParameter);
                Assert.True(closeRequested);
                Assert.Empty(reminder.Due([meeting], DateTime.Now.AddMinutes(14)));
                Assert.Single(reminder.Due([meeting], DateTime.Now.AddMinutes(15).AddSeconds(1)));
                menu.IsOpen = false;
                var lightColor = Assert.IsType<SolidColorBrush>(window.Background).Color;
                var themeToggle = Assert.IsType<CheckBox>(window.FindName("DarkThemeCheckBox"));
                themeToggle.IsChecked = true;
                Assert.True(config.Configuration.DarkTheme, vm.Status);
                AssertTitleBar(window, true);
                AssertTitleBar(reminderWindow, true);
                var newReminderWindow = new ReminderWindow { ShowInTaskbar = false, Opacity = 0 };
                theme.RegisterWindow(newReminderWindow);
                newReminderWindow.Show();
                AssertTitleBar(newReminderWindow, true);
                newReminderWindow.Close();
                Assert.NotEqual(lightColor, Assert.IsType<SolidColorBrush>(window.Background).Color);
                Assert.Equal(Assert.IsType<SolidColorBrush>(window.Background).Color,
                    Assert.IsType<SolidColorBrush>(reminderWindow.Background).Color);
                expander.IsExpanded = true;
                window.UpdateLayout();
                AssertIndicatorColors(graphIndicator, vm);
                AssertScrollbar(scroll);
                AssertScrollCorner(horizontalScroll);
                System.Windows.Window.GetWindow(horizontalScroll).Close();
                System.Windows.Window.GetWindow(AssertHorizontalScrollbar()).Close();
                expander.IsExpanded = false;
                var themeSettings = new ConfigurationService(directory);
                themeSettings.Load();
                Assert.True(themeSettings.Configuration.DarkTheme);
                reminderWindow.Close();
                var refresh = Assert.IsType<Button>(window.FindName("RefreshButton"));
                var logs = Assert.IsType<Button>(window.FindName("LogsButton"));
                Assert.Equal("Refresh", refresh.Content);
                Assert.Equal("Logs", logs.Content);
                Assert.Equal("Calendar connections", expander.Header);
                Assert.Equal("Settings", configuration.Header);
                Assert.Same(refresh.Parent, logs.Parent);
                Assert.Same(vm.RefreshCommand, refresh.Command);
                Assert.Same(vm.OpenLogsCommand, logs.Command);
                Assert.Null(window.FindName("VerifyButton"));
                Assert.True(refresh.Command.CanExecute(refresh.CommandParameter));
                refresh.Command.Execute(refresh.CommandParameter);
                var frame = new DispatcherFrame();
                var timeout = new DispatcherTimer { Interval = TimeSpan.FromSeconds(4) };
                timeout.Tick += (_, _) => { timeout.Stop(); frame.Continue = false; };
                outlook.OnRead = () => frame.Continue = false;
                timeout.Start();
                Dispatcher.PushFrame(frame);
                timeout.Stop();
                Assert.True(outlook.Calls > 0);
                var addIcs = Assert.IsType<Button>(window.FindName("AddIcsButton"));
                addIcs.Command.Execute(null);
                addIcs.Command.Execute(null);
                expander.IsExpanded = true;
                window.UpdateLayout();
                var list = Assert.IsType<ItemsControl>(window.FindName("IcsLinksList"));
                var row = Assert.IsAssignableFrom<System.Windows.DependencyObject>(list.ItemContainerGenerator.ContainerFromIndex(0));
                var input = Assert.IsType<PasswordBox>(FindVisualChildOrNull<PasswordBox>(row));
                input.Password = "https://example.test/ics";
                Assert.Equal("https://example.test/ics", vm.IcsLinks[0].Url);
                Assert.True(new System.Windows.Automation.Peers.PasswordBoxAutomationPeer(input).IsPassword());
                vm.IcsLinks[0].Url = "https://example.test/replacement";
                Assert.Equal("https://example.test/replacement", input.Password);
                input.Password = "https://example.test/ics";
                vm.IcsLinks[1].Url = "https://example.test/another";
                Assert.Equal(SourceHealth.Pending, vm.IcsLinks[0].Health);
                var client = Assert.IsType<TextBox>(window.FindName("ClientIdInput"));
                client.Text = "00000000-0000-0000-0000-000000000001";
                BindingOperations.GetBindingExpression(client, TextBox.TextProperty)!.UpdateSource();
                var tenant = Assert.IsType<TextBox>(window.FindName("TenantIdInput"));
                tenant.Text = "example.test";
                BindingOperations.GetBindingExpression(tenant, TextBox.TextProperty)!.UpdateSource();
                var addGoogle = Assert.IsType<Button>(window.FindName("AddGoogleButton"));
                addGoogle.Command.Execute(null);
                vm.GoogleLinks[0].Url = "https://example.test/google";
                var outlookEnabled = Assert.IsType<CheckBox>(window.FindName("OutlookEnabledInput"));
                Assert.True(outlookEnabled.IsChecked);
                vm.SaveSourcesCommand.Execute(null);
                Assert.Equal("https://example.test/ics\nhttps://example.test/another", config.Configuration.IcsUrl);
                var loaded = new ConfigurationService(directory);
                loaded.Load();
                Assert.Equal(config.Configuration.IcsUrl, loaded.Configuration.IcsUrl);
                Assert.Equal(client.Text, loaded.Configuration.ClientId);
                Assert.Equal(tenant.Text, loaded.Configuration.TenantId);
                Assert.Equal("https://example.test/google", loaded.Configuration.GoogleIcsUrls);
                Assert.True(loaded.Configuration.OutlookClassicEnabled);
                Assert.True(loaded.Configuration.DarkTheme);
                Assert.Contains("saved", vm.SourcesMessage);
                Assert.Equal(SourceHealth.Pending, vm.GraphHealth);
                vm.RemoveIcsLinkCommand.Execute(vm.IcsLinks[1]);
                vm.SaveSourcesCommand.Execute(null);
                Assert.Equal("https://example.test/ics", config.Configuration.IcsUrl);
                Directory.CreateDirectory(config.ConfigPath + ".tmp");
                language.SelectedValue = "en";
                Assert.Equal("fr", config.Configuration.Language);
                Assert.Equal("fr", language.SelectedValue);
                Assert.Contains("Unable to save", vm.LanguageMessage);
                Directory.Delete(config.ConfigPath + ".tmp");
                themeToggle.IsChecked = false;
                Assert.Equal(lightColor, Assert.IsType<SolidColorBrush>(window.Background).Color);
                AssertTitleBar(window, false);
                if (OperatingSystem.IsWindowsVersionAtLeast(10, 0, 22000)) Assert.Empty(themeLog.Warnings);
                window.Close();
            }
            catch (Exception ex) { error = ex; }
            finally
            {
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
    }

    [DllImport("dwmapi.dll", ExactSpelling = true)]
    private static extern int DwmGetWindowAttribute(IntPtr hwnd, int attribute, out int value, int size);

    private sealed class ThemeLog : ILogger<ThemeService>
    {
        public List<string> Warnings { get; } = [];
        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
        public bool IsEnabled(LogLevel logLevel) => true;
        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception,
            Func<TState, Exception?, string> formatter)
        {
            if (logLevel >= LogLevel.Warning) Warnings.Add(formatter(state, exception));
        }
    }

    private static void AssertTitleBar(System.Windows.Window window, bool dark)
    {
        if (!OperatingSystem.IsWindowsVersionAtLeast(10, 0, 22000)) return;
        var handle = new WindowInteropHelper(window).Handle;
        Assert.Equal(0, DwmGetWindowAttribute(handle, 20, out int immersiveDark, sizeof(int)));
        Assert.Equal(dark ? 1 : 0, immersiveDark);
    }

    private static void AssertScrollbar(ScrollViewer scroll)
    {
        scroll.ScrollToTop();
        scroll.UpdateLayout();
        var bar = Assert.IsType<ScrollBar>(scroll.Template.FindName("PART_VerticalScrollBar", scroll));
        Assert.True(bar.IsEnabled);
        var track = Assert.IsType<Track>(bar.Template.FindName("PART_Track", bar));
        Assert.Equal(Orientation.Vertical, track.Orientation);
        Assert.True(track.Thumb.ActualHeight > 0);
        Assert.Equal(((SolidColorBrush)scroll.FindResource("ScrollThumbBrush")).Color,
            Assert.IsType<SolidColorBrush>(track.Thumb.Background).Color);
        var lineDown = Assert.IsType<RepeatButton>(bar.Template.FindName("LineDown", bar));
        Assert.Same(ScrollBar.LineDownCommand, lineDown.Command);
        ScrollBar.LineDownCommand.Execute(null, lineDown);
        scroll.UpdateLayout();
        Assert.True(scroll.VerticalOffset > 0);
        double afterLine = scroll.VerticalOffset;
        track.Thumb.RaiseEvent(new DragDeltaEventArgs(0, 20));
        scroll.UpdateLayout();
        Assert.True(scroll.VerticalOffset > afterLine);
    }

    private static ScrollViewer AssertHorizontalScrollbar()
    {
        var scroll = new ScrollViewer
        {
            Width = 150,
            Height = 80,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Visible,
            VerticalScrollBarVisibility = ScrollBarVisibility.Visible,
            Content = new Border { Width = 500, Height = 400, Background = (Brush)System.Windows.Application.Current.FindResource("SurfaceBrush") }
        };
        var host = new System.Windows.Window { Content = scroll, ShowInTaskbar = false, Opacity = 0 };
        host.Show();
        scroll.UpdateLayout();
        AssertScrollCorner(scroll);
        var bar = Assert.IsType<ScrollBar>(scroll.Template.FindName("PART_HorizontalScrollBar", scroll));
        var track = Assert.IsType<Track>(bar.Template.FindName("PART_Track", bar));
        Assert.Equal(Orientation.Horizontal, track.Orientation);
        Assert.True(track.Thumb.ActualWidth > 0);
        Assert.Equal(((SolidColorBrush)scroll.FindResource("ScrollThumbBrush")).Color,
            Assert.IsType<SolidColorBrush>(track.Thumb.Background).Color);
        var lineRight = Assert.IsType<RepeatButton>(bar.Template.FindName("LineRight", bar));
        Assert.Same(ScrollBar.LineRightCommand, lineRight.Command);
        ScrollBar.LineRightCommand.Execute(null, lineRight);
        scroll.UpdateLayout();
        Assert.True(scroll.HorizontalOffset > 0);
        double afterLine = scroll.HorizontalOffset;
        ScrollBar.PageRightCommand.Execute(null, track.IncreaseRepeatButton);
        scroll.UpdateLayout();
        Assert.True(scroll.HorizontalOffset > afterLine);
        double afterPage = scroll.HorizontalOffset;
        track.Thumb.RaiseEvent(new DragDeltaEventArgs(20, 0));
        scroll.UpdateLayout();
        Assert.True(scroll.HorizontalOffset > afterPage);
        return scroll;
    }

    private static void AssertScrollCorner(ScrollViewer scroll)
    {
        var hit = VisualTreeHelper.HitTest(scroll, new System.Windows.Point(145, 75));
        var corner = Assert.IsType<System.Windows.Shapes.Rectangle>(hit?.VisualHit);
        Assert.Equal(((SolidColorBrush)scroll.FindResource("ScrollTrackBrush")).Color,
            Assert.IsType<SolidColorBrush>(corner.Fill).Color);
    }

    private static void AssertIndicatorColors(Button indicator, MainViewModel vm)
    {
        Color Render(SourceHealth health)
        {
            vm.GraphHealth = health;
            indicator.UpdateLayout();
            Assert.Equal(health, indicator.Tag);
            var sample = new Button { Style = indicator.Style, Tag = health };
            sample.Measure(new System.Windows.Size(36, 28));
            sample.Arrange(new System.Windows.Rect(0, 0, 36, 28));
            sample.UpdateLayout();
            Assert.Same(indicator.Background, sample.Background);
            var bitmap = new RenderTargetBitmap(28, 28, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(sample);
            var pixel = new byte[4];
            bitmap.CopyPixels(new System.Windows.Int32Rect(14, 16, 1, 1), pixel, 4, 0);
            return Color.FromArgb(pixel[3], pixel[2], pixel[1], pixel[0]);
        }

        var yellow = Render(SourceHealth.Pending);
        var green = Render(SourceHealth.Healthy);
        var red = Render(SourceHealth.Error);
        Assert.True(yellow.R > yellow.B && yellow.G > yellow.B, $"Pending indicator: {yellow}");
        Assert.True(green.G > green.R && green.G > green.B, $"Healthy indicator: {green}");
        Assert.True(red.R > red.G && red.R > red.B, $"Error indicator: {red}");
        vm.GraphHealth = SourceHealth.Pending;
    }

    private static T ReminderElement<T>(ReminderWindow window, ReminderViewModel reminder, string name) where T : class
    {
        var list = Assert.IsType<ItemsControl>(window.FindName("RemindersList"));
        var container = Assert.IsType<ContentPresenter>(list.ItemContainerGenerator.ContainerFromItem(reminder));
        return Assert.IsType<T>(list.ItemTemplate.FindName(name, container));
    }

    private sealed class ReminderClock(DateTimeOffset now) : TimeProvider
    {
        public DateTimeOffset Now { get; set; } = now;
        public override DateTimeOffset GetUtcNow() => Now.ToUniversalTime();
    }

    private static T? FindVisualChildOrNull<T>(System.Windows.DependencyObject parent) where T : System.Windows.DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) return match;
            var descendant = FindVisualChildOrNull<T>(child);
            if (descendant is not null) return descendant;
        }
        return null;
    }

    [Fact]
    public void GoogleEventsSurviveFailedRefreshAndDisappearWhenFeedIsRemoved()
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
            try
            {
                var config = new ConfigurationService(directory);
                config.Load();
                config.Configuration.OutlookClassicEnabled = true;
                config.Configuration.GoogleIcsUrls = "https://example.test/google";
                var reminder = new ReminderService(config, NullLogger<ReminderService>.Instance);
                var auth = new GraphAuthenticationService(config, NullLogger<GraphAuthenticationService>.Instance);
                var google = new MutableGoogleSource();
                var calendar = new CalendarService(new GraphCalendarReader(auth), new TrackingOutlook(), google, config, NullLogger<CalendarService>.Instance);
                var theme = new ThemeService(NullLogger<ThemeService>.Instance);
                var notifications = new NotificationService(reminder, config, theme, NullLogger<NotificationService>.Instance);
                var vm = new MainViewModel(calendar, reminder, notifications, config, new StartupService(), theme, NullLogger<MainViewModel>.Instance);

                PumpUntil(() => vm.Upcoming.Count == 1);
                Assert.Equal(SourceHealth.Healthy, Assert.Single(vm.GoogleLinks).Health);
                Assert.Equal("Read succeeded", vm.OutlookStatus);
                Assert.Equal("Not configured", vm.GraphStatus);
                google.Fail = true;
                vm.RefreshCommand.Execute(null);
                PumpUntil(() => vm.GoogleLinks[0].Health == SourceHealth.Error);
                Assert.Equal("google:ics:event", Assert.Single(vm.Upcoming).Id);

                vm.RemoveGoogleLinkCommand.Execute(vm.GoogleLinks[0]);
                vm.SaveSourcesCommand.Execute(null);
                Assert.Empty(vm.Upcoming);
            }
            catch (Exception ex) { error = ex; }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown();
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) throw error;
    }

    [Fact]
    public void FailedFeedRetainsEventsWhileOtherFeedRefreshes()
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
            try
            {
                var config = new ConfigurationService(directory);
                config.Load();
                config.Configuration.IcsUrl = "https://example.test/one\nhttps://example.test/two";
                var reminder = new ReminderService(config, NullLogger<ReminderService>.Instance);
                var auth = new GraphAuthenticationService(config, NullLogger<GraphAuthenticationService>.Instance);
                var feeds = new MutableFeedSource();
                var calendar = new CalendarService(new GraphCalendarReader(auth), new TrackingOutlook(), feeds, config, NullLogger<CalendarService>.Instance);
                var theme = new ThemeService(NullLogger<ThemeService>.Instance);
                var notifications = new NotificationService(reminder, config, theme, NullLogger<NotificationService>.Instance);
                var vm = new MainViewModel(calendar, reminder, notifications, config, new StartupService(), theme, NullLogger<MainViewModel>.Instance);
                PumpUntil(() => vm.Upcoming.Count == 2);
                Assert.All(vm.IcsLinks, link => Assert.Equal(SourceHealth.Healthy, link.Health));

                feeds.FailFirst = true;
                vm.RefreshCommand.Execute(null);
                PumpUntil(() => vm.IcsLinks[0].Health == SourceHealth.Error);
                Assert.Equal(SourceHealth.Healthy, vm.IcsLinks[1].Health);
                Assert.Contains(vm.Upcoming, item => item.Id == "ics:one" && item.Subject == "Original");
                Assert.Contains(vm.Upcoming, item => item.Id == "ics:two" && item.Subject == "Updated");

                vm.IcsLinks[1].Url = "https://example.test/changed";
                Assert.Equal(SourceHealth.Pending, vm.IcsLinks[1].Health);
                vm.ClientId = "00000000-0000-0000-0000-000000000001";
                vm.OutlookClassicEnabled = true;
                Assert.Equal(SourceHealth.Pending, vm.GraphHealth);
                Assert.Equal(SourceHealth.Pending, vm.OutlookHealth);
                vm.RefreshCommand.Execute(null);
                PumpUntil(() => vm.IcsLinks[0].Health == SourceHealth.Error);
                Assert.Equal(SourceHealth.Pending, vm.IcsLinks[1].Health);
                Assert.Equal(SourceHealth.Pending, vm.GraphHealth);
                Assert.Equal(SourceHealth.Pending, vm.OutlookHealth);
            }
            catch (Exception ex) { error = ex; }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown();
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
    }

    [Fact]
    public void FailedGraphKeepsItsEventsWhileOutlookUpdatesAndCanBeDisabled()
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
            try
            {
                var config = new ConfigurationService(directory);
                config.Load();
                config.Configuration.OutlookClassicEnabled = true;
                var reminder = new ReminderService(config, NullLogger<ReminderService>.Instance);
                var graph = new MutableGraph();
                var outlook = new MutableOutlook();
                var calendar = new CalendarService(graph, outlook, new IcsCalendarSource(config), config, NullLogger<CalendarService>.Instance);
                var theme = new ThemeService(NullLogger<ThemeService>.Instance);
                var notifications = new NotificationService(reminder, config, theme, NullLogger<NotificationService>.Instance);
                var vm = new MainViewModel(calendar, reminder, notifications, config, new StartupService(), theme, NullLogger<MainViewModel>.Instance);
                PumpUntil(() => vm.Upcoming.Count == 2);

                graph.Fail = true;
                outlook.Subject = "Updated";
                vm.RefreshCommand.Execute(null);
                PumpUntil(() => vm.GraphStatus.StartsWith("Unavailable"));
                Assert.Contains(vm.Upcoming, x => x.Id == "graph:event");
                Assert.Contains(vm.Upcoming, x => x.Id == "outlook:event" && x.Subject == "Updated");

                vm.OutlookClassicEnabled = false;
                vm.SaveSourcesCommand.Execute(null);
                Assert.Contains(vm.Upcoming, x => x.Id == "graph:event");
                Assert.DoesNotContain(vm.Upcoming, x => x.Id == "outlook:event");
                Assert.False(config.Configuration.OutlookClassicEnabled);
            }
            catch (Exception ex) { error = ex; }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown();
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
    }

    [Fact]
    public void GraphConnectAppearsOnlyWhenAuthenticationIsNeededAndCanBeRetried()
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            string directory = Path.Combine(Path.GetTempPath(), "MeetingNotifierTests", Guid.NewGuid().ToString("N"));
            try
            {
                var config = new ConfigurationService(directory);
                config.Load();
                config.Configuration.ClientId = "00000000-0000-0000-0000-000000000001";
                config.Configuration.TenantId = "consumers";
                var reminder = new ReminderService(config, NullLogger<ReminderService>.Instance);
                var graph = new AuthenticationGraph();
                var calendar = new CalendarService(graph, new TrackingOutlook(), new IcsCalendarSource(config), config, NullLogger<CalendarService>.Instance);
                var theme = new ThemeService(NullLogger<ThemeService>.Instance);
                var notifications = new NotificationService(reminder, config, theme, NullLogger<NotificationService>.Instance);
                var vm = new MainViewModel(calendar, reminder, notifications, config, new StartupService(), theme, NullLogger<MainViewModel>.Instance);

                PumpUntil(() => vm.ShowGraphConnect);
                Assert.Contains("Sign-in required", vm.GraphStatus);
                vm.ClientId = "00000000-0000-0000-0000-000000000002";
                Assert.False(vm.ShowGraphConnect);
                vm.ClientId = config.Configuration.ClientId;
                Assert.True(vm.ShowGraphConnect);

                graph.SignInFails = true;
                vm.ConnectCommand.ExecuteAsync(null).GetAwaiter().GetResult();
                Assert.True(vm.ShowGraphConnect);
                Assert.Contains("Unable", vm.Status);

                graph.SignInFails = false;
                vm.ConnectCommand.ExecuteAsync(null).GetAwaiter().GetResult();
                Assert.False(vm.ShowGraphConnect);
                PumpUntil(() => vm.GraphHealth == SourceHealth.Healthy);
                Assert.False(vm.ShowGraphConnect);

                graph.NetworkFails = true;
                vm.RefreshCommand.Execute(null);
                PumpUntil(() => vm.GraphStatus.StartsWith("Network error"));
                Assert.Equal(SourceHealth.Error, vm.GraphHealth);
                Assert.False(vm.ShowGraphConnect);
            }
            catch (Exception ex) { error = ex; }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown();
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
    }

    private static void PumpUntil(Func<bool> condition)
    {
        var frame = new DispatcherFrame();
        var timeout = DateTime.UtcNow.AddSeconds(5);
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(20) };
        timer.Tick += (_, _) => { if (condition() || DateTime.UtcNow >= timeout) frame.Continue = false; };
        timer.Start();
        Dispatcher.PushFrame(frame);
        timer.Stop();
        Assert.True(condition(), "The expected calendar refresh did not complete.");
    }

    private sealed class MutableGoogleSource : IIcsCalendarSource
    {
        public bool Configured { get; set; } = true;
        public bool Fail { get; set; }
        public bool HasMicrosoftCalendars => false;
        public bool HasGoogleCalendars => Configured;
        public async Task<IReadOnlyList<CalendarFeedResult>> ReadFeedsAsync(bool google, DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            if (!google || !Configured) return [];
            try
            {
                var events = await GetGoogleEventsAsync(now, until, cancellationToken);
                return [new CalendarFeedResult("https://example.test/google", events, true, "Read succeeded.")];
            }

            catch (InvalidOperationException) { return [new CalendarFeedResult("https://example.test/google", [], false, "Unavailable.")]; }
        }
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"));
        public Task<IReadOnlyList<CalendarEvent>> GetGoogleEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Fail ? Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"))
                 : Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "google:ics:event", Start = now.AddMinutes(30), End = until }]);
    }

    private sealed class MutableFeedSource : IIcsCalendarSource
    {
        public bool FailFirst { get; set; }
        public bool HasMicrosoftCalendars => true;
        public bool HasGoogleCalendars => false;
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) => throw new NotSupportedException();
        public Task<IReadOnlyList<CalendarEvent>> GetGoogleEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) => throw new NotSupportedException();
        public Task<IReadOnlyList<CalendarFeedResult>> ReadFeedsAsync(bool google, DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            if (google) return Task.FromResult<IReadOnlyList<CalendarFeedResult>>([]);
            var first = new CalendarEvent { Id = "ics:one", Subject = "Original", Start = now.AddMinutes(30), End = until };
            var second = new CalendarEvent { Id = "ics:two", Subject = FailFirst ? "Updated" : "Original", Start = now.AddMinutes(30), End = until };
            return Task.FromResult<IReadOnlyList<CalendarFeedResult>>([
                new("https://example.test/one", FailFirst ? [] : [first], !FailFirst, FailFirst ? "Unavailable." : "Read succeeded."),
                new("https://example.test/two", [second], true, "Read succeeded.")
            ]);
        }
    }

    private sealed class AuthenticationGraph : IGraphCalendarSource
    {
        public bool IsConfigured => true;
        public bool SignInFails { get; set; }
        public bool NetworkFails { get; set; }
        private bool signedIn;
        public Task SignInAsync()
        {
            if (SignInFails) throw new InvalidOperationException("Sign-in cancelled");
            signedIn = true;
            return Task.CompletedTask;
        }

        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, CancellationToken cancellationToken)
        {
            if (NetworkFails) throw new System.Net.Http.HttpRequestException("Network unavailable");
            if (!signedIn) throw new MsalUiRequiredException("sign_in_required", "Sign-in required");
            return Task.FromResult<IReadOnlyList<CalendarEvent>>([]);
        }
    }

    private sealed class MutableGraph : IGraphCalendarSource
    {
        public bool IsConfigured => true;
        public bool Fail { get; set; }
        public Task SignInAsync() => Task.CompletedTask;
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, CancellationToken cancellationToken) =>
            Fail ? Task.FromException<IReadOnlyList<CalendarEvent>>(new InvalidOperationException("Unavailable"))
                 : Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "graph:event", Start = now.AddMinutes(30), End = now.AddHours(1) }]);
    }

    private sealed class MutableOutlook : IOutlookCalendarSource
    {
        public string Subject { get; set; } = "Original";
        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<CalendarEvent>>([new() { Id = "outlook:event", Subject = Subject, Start = now.AddMinutes(30), End = until }]);
    }

    private sealed class TrackingOutlook : IOutlookCalendarSource
    {
        public int Calls { get; private set; }
        public Action? OnRead { get; set; }

        public Task<IReadOnlyList<CalendarEvent>> GetEventsAsync(DateTime now, DateTime until, CancellationToken cancellationToken)
        {
            Calls++;
            OnRead?.Invoke();
            return Task.FromResult<IReadOnlyList<CalendarEvent>>([]);
        }
    }
}
