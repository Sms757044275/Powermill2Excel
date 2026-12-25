using Powermill2Excel.Views;
using Prism.Ioc;
using System.Windows;

namespace Powermill2Excel;

public partial class App
{
    protected override Window CreateShell()
    {
        return Container.Resolve<MainWindow>();
    }

    protected override void RegisterTypes(IContainerRegistry containerRegistry)
    {
        containerRegistry.RegisterForNavigation<TPCheckView>();
        containerRegistry.RegisterForNavigation<ExportExcelView>();
        containerRegistry.RegisterForNavigation<AboutView>();
        containerRegistry.RegisterForNavigation<HomeView>();
    }
}
