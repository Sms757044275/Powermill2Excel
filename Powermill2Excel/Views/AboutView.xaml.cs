using System;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;

namespace Powermill2Excel.Views;

/// <summary>
/// AboutView.xaml 的交互逻辑
/// </summary>
public partial class AboutView : UserControl
{
    public AboutView()
    {
        InitializeComponent();
    }

    private void Hyperlink_Click(object sender, RoutedEventArgs e)
    {
        string url = ((Hyperlink)sender).NavigateUri.ToString();
        Process.Start(new ProcessStartInfo { FileName = url, UseShellExecute = true });
    }

    private void Hyperlink_OpenPPT(object sender, RoutedEventArgs e)
    {
        string documentationPath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "Documentation"
        );
        Process.Start("explorer.exe", documentationPath);
    }
}
