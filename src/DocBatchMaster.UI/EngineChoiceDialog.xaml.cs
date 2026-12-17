using System.Windows;

namespace DocBatchMaster.UI;

/// <summary>首次检测到两家引擎都安装时，让用户直接点选 Microsoft Office 或 WPS。</summary>
public partial class EngineChoiceDialog : Window
{
    public EngineChoiceDialog()
    {
        InitializeComponent();
    }

    public string? SelectedPreference { get; private set; }

    private void OnMicrosoftOffice(object sender, RoutedEventArgs e)
    {
        SelectedPreference = "MicrosoftWord";
        DialogResult = true;
    }

    private void OnWps(object sender, RoutedEventArgs e)
    {
        SelectedPreference = "Wps";
        DialogResult = true;
    }

    private void OnCancel(object sender, RoutedEventArgs e)
    {
        SelectedPreference = null;
        DialogResult = false;
    }
}
