using System.Globalization;
using System.Windows.Data;

namespace MeetingNotifier.Localization;

public sealed class StatusTooltipConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
        Text.Format("StatusTooltip", value);

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}
