using System.Windows;

namespace DocBatchMaster.UI;

public partial class AboutWindow : Window
{
    public AboutWindow(string information)
    {
        InitializeComponent();
        InfoBox.Text = information;
    }

    private void OnOk(object sender, RoutedEventArgs e) => Close();
}
