using MaterialDesignThemes.Wpf;
using Powermill2Excel.Models;
using Prism.Commands;
using Prism.Mvvm;
using Prism.Navigation.Regions;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Powermill2Excel.ViewModels;

public class MainWindowViewModel : BindableBase
{
    private static readonly Color TPCheckPageColor = Color.FromRgb(255, 107, 1);
    private static readonly Color ExportExcelPageColor = Color.FromRgb(19, 128, 69);
    private static readonly Color GreyColor = Color.FromRgb(129, 129, 129);

    private readonly IRegionManager _regionManager;
    private readonly PaletteHelper _paletteHelper = new();

    private string _title = "Powermill2Excel";

    public string Title
    {
        get => _title;
        set => SetProperty(ref _title, value);
    }

    //用于页面绑定的命令
    public DelegateCommand<object> OpenViewCommand { get; }
    public DelegateCommand AppLoadCommand { get; }

    public MainWindowViewModel(IRegionManager regionManager)
    {
        _regionManager = regionManager;
        OpenViewCommand = new DelegateCommand<object>(OpenView);
        AppLoadCommand = new DelegateCommand(AppLoad);

        //win主题色改变后触发
        SystemParameters.StaticPropertyChanged += SystemParameters_StaticPropertyChanged;
    }

    /// <summary>
    /// 启动app的时候进行加载动作
    /// </summary>
    private void AppLoad()
    {
        // 先取主题色，各页面加载时才能读到正确的颜色。
        WinColorHelper.Instance.GetBrush();

        _regionManager.RequestNavigate("TPCheckRegion", "TPCheckView");
        _regionManager.RequestNavigate("ExportExcelRegion", "ExportExcelView");
        _regionManager.RequestNavigate("HomeRegion", "HomeView");
    }

    /// <summary>
    /// 底部导航条进行view切换
    /// </summary>
    public void OpenView(object obj)
    {
        if (obj is not TabItem tab)
            return;

        switch (tab.Name)
        {
            case "HomeTab":
                Navigate("HomeRegion", "HomeView", GreyColor);
                break;
            case "TPCheckTab":
                Navigate("TPCheckRegion", "TPCheckView", TPCheckPageColor);
                break;
            case "ExportExcelTab":
                Navigate("ExportExcelRegion", "ExportExcelView", ExportExcelPageColor);
                break;
            case "AboutTab":
                _regionManager.RequestNavigate("AboutRegion", "AboutView");
                break;
        }
    }

    private void Navigate(string region, string view, Color primaryColor)
    {
        _regionManager.RequestNavigate(region, view);

        var theme = _paletteHelper.GetTheme();
        theme.SetPrimaryColor(primaryColor);
        _paletteHelper.SetTheme(theme);
    }

    private void SystemParameters_StaticPropertyChanged(object sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(SystemParameters.WindowGlassBrush))
        {
            WinColorHelper.Instance.GetBrush();
        }
    }
}
