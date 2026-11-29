using CommunityToolkit.Mvvm.ComponentModel;
using MeetingNotifier.Localization;

namespace MeetingNotifier.ViewModels;

public enum SourceHealth { Pending, Healthy, Error }

public partial class CalendarLinkViewModel(string url = "") : ObservableObject
{
    [ObservableProperty] private string url = url;
    [ObservableProperty] private string status = Text.Get("LinkWaitingSave");
    [ObservableProperty] private SourceHealth health = SourceHealth.Pending;

    partial void OnUrlChanged(string value)
    {
        Status = Text.Get("LinkChanged");
        Health = SourceHealth.Pending;
    }
}
