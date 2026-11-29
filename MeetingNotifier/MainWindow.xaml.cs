using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace MeetingNotifier;

/// <summary>
/// Interaction logic for MainWindow.xaml
/// </summary>
public partial class MainWindow : Window
{
    private const double MinimumPanelHeight = 80;

    public MainWindow()
    {
        InitializeComponent();
    }

    private void PanelResizeThumb_DragDelta(object sender, System.Windows.Controls.Primitives.DragDeltaEventArgs e)
    {
        ResizePanel(sender, -e.VerticalChange);
    }

    private void PanelResizeThumb_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
    {
        if (e.Key is not (System.Windows.Input.Key.Up or System.Windows.Input.Key.Down)) return;
        ResizePanel(sender, e.Key == System.Windows.Input.Key.Up ? 20 : -20);
        e.Handled = true;
    }

    private void ResizePanel(object sender, double change)
    {
        var scroll = ReferenceEquals(sender, SourceResizeThumb) ? SourcesScroll : ConfigurationScroll;
        var other = ReferenceEquals(sender, SourceResizeThumb) ? ConfigurationScroll : SourcesScroll;
        var otherExpanded = ReferenceEquals(sender, SourceResizeThumb) ? ConfigurationExpander.IsExpanded : SourcesExpander.IsExpanded;
        if (otherExpanded) other.Height = other.ActualHeight;
        var maximum = Math.Max(0, AvailablePanelHeight() - (otherExpanded ? other.ActualHeight : 0));
        scroll.Height = Math.Clamp(scroll.ActualHeight + change, Math.Min(MinimumPanelHeight, maximum), maximum);
    }

    private double AvailablePanelHeight()
    {
        double panelHeights = (SourcesExpander.IsExpanded ? SourcesScroll.ActualHeight : 0)
                            + (ConfigurationExpander.IsExpanded ? ConfigurationScroll.ActualHeight : 0);
        double fixedSectionsHeight = Sections.ActualHeight - panelHeights;
        double minimumUpcomingHeight = UpcomingArea.MinHeight + UpcomingArea.Margin.Top + UpcomingArea.Margin.Bottom;
        return Math.Max(0, MainLayout.ActualHeight - WindowHeader.ActualHeight - minimumUpcomingHeight
            - Sections.Margin.Top - fixedSectionsHeight);
    }

    private void MainLayout_LayoutUpdated(object? sender, EventArgs e)
    {
        double available = AvailablePanelHeight();
        double sources = SourcesExpander.IsExpanded ? SourcesScroll.Height : 0;
        double settings = ConfigurationExpander.IsExpanded ? ConfigurationScroll.Height : 0;
        if (sources + settings > available)
        {
            int count = (SourcesExpander.IsExpanded ? 1 : 0) + (ConfigurationExpander.IsExpanded ? 1 : 0);
            double minimum = Math.Min(MinimumPanelHeight, available / count);
            double extra = available - minimum * count;
            double sourcesExtra = SourcesExpander.IsExpanded ? Math.Max(0, sources - minimum) : 0;
            double settingsExtra = ConfigurationExpander.IsExpanded ? Math.Max(0, settings - minimum) : 0;
            double totalExtra = sourcesExtra + settingsExtra;
            sources = SourcesExpander.IsExpanded ? minimum + (totalExtra > 0 ? extra * sourcesExtra / totalExtra : 0) : 0;
            settings = ConfigurationExpander.IsExpanded ? minimum + (totalExtra > 0 ? extra * settingsExtra / totalExtra : 0) : 0;
        }

        if (Math.Abs(SourcesScroll.MaxHeight - sources) > 0.1) SourcesScroll.MaxHeight = sources;
        if (Math.Abs(ConfigurationScroll.MaxHeight - settings) > 0.1) ConfigurationScroll.MaxHeight = settings;
    }
}