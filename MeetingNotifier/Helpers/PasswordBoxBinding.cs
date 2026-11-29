using System.Windows;
using System.Windows.Controls;

namespace MeetingNotifier.Helpers;

public static class PasswordBoxBinding
{
    public static readonly DependencyProperty ValueProperty = DependencyProperty.RegisterAttached(
        "Value", typeof(string), typeof(PasswordBoxBinding),
        new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.BindsTwoWayByDefault, OnValueChanged));

    public static string GetValue(DependencyObject target) => (string)target.GetValue(ValueProperty);
    public static void SetValue(DependencyObject target, string value) => target.SetValue(ValueProperty, value);

    private static void OnValueChanged(DependencyObject target, DependencyPropertyChangedEventArgs e)
    {
        if (target is not PasswordBox box) return;
        box.PasswordChanged -= OnPasswordChanged;
        var value = e.NewValue as string ?? "";
        if (box.Password != value) box.Password = value;
        box.PasswordChanged += OnPasswordChanged;
    }

    private static void OnPasswordChanged(object sender, RoutedEventArgs e)
    {
        var box = (PasswordBox)sender;
        box.SetCurrentValue(ValueProperty, box.Password);
    }
}
