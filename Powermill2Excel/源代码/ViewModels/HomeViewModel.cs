using Autodesk.ProductInterface.PowerMILL;
using MaterialDesignThemes.Wpf;
using Powermill2Excel.Models;
using Prism.Commands;
using Prism.Mvvm;
using System;
using System.Diagnostics;
using System.Threading.Tasks;
using System.Windows.Media;

namespace Powermill2Excel.ViewModels;

internal class HomeViewModel : BindableBase
{
    //操作完成提示的显示时长
    private static readonly TimeSpan CompletionMessageDuration = TimeSpan.FromSeconds(1);

    #region 字段属性

    private SnackbarMessageQueue _myMessageQueue; //用于提示用户的信息

    public SnackbarMessageQueue MyMessageQueue
    {
        get => _myMessageQueue;
        set => SetProperty(ref _myMessageQueue, value);
    }

    private Brush _winColor;

    public Brush WinColor
    {
        get => _winColor;
        set => SetProperty(ref _winColor, value);
    }

    private bool _progressBarState; // 首页进度条 的状态属性

    public bool ProgressBarState
    {
        get => _progressBarState;
        set => SetProperty(ref _progressBarState, value);
    }

    private int _progressBarValue; // 首页进度条 的属性

    public int ProgressBarValue
    {
        get => _progressBarValue;
        set => SetProperty(ref _progressBarValue, value);
    }

    private string _projectkName; // 项目名称

    public string ProjectkName
    {
        get => _projectkName;
        set => SetProperty(ref _projectkName, value);
    }

    private string _projectkPath2Open; // 项目路径

    public string ProjectkPath2Open
    {
        get => _projectkPath2Open;
        set => SetProperty(ref _projectkPath2Open, value);
    }

    private string _partName; // 零件名称

    public string PartName
    {
        get => _partName;
        set => SetProperty(ref _partName, value);
    }

    private string _znNumber; // 图号编码

    public string ZNNumber
    {
        get => _znNumber;
        set => SetProperty(ref _znNumber, value);
    }

    private string _partNumber; // 物料编码

    public string PartNumber
    {
        get => _partNumber;
        set => SetProperty(ref _partNumber, value);
    }

    private string _machineName; // 加工机台

    public string MachineName
    {
        get => _machineName;
        set => SetProperty(ref _machineName, value);
    }

    #endregion

    #region command

    public DelegateCommand ViewLoadedCommand { get; }
    public DelegateCommand ConnectPMCommand { get; }
    public DelegateCommand OpenProjectkPathCommand { get; }

    #endregion

    public HomeViewModel()
    {
        MyMessageQueue = new SnackbarMessageQueue();

        ConnectPMCommand = new DelegateCommand(ConnectPM);
        OpenProjectkPathCommand = new DelegateCommand(OpenProjectkPath);
        ViewLoadedCommand = new DelegateCommand(ViewLoaded);
    }

    //加载事件
    public void ViewLoaded()
    {
        //获取主题色
        WinColor = WinColorHelper.Instance.Brush;
        ProgressBarState = false;

        var pm = PwoermillObjeck.Instance;

        if (pm.PowerMill == null) //没有连接到pm窗口
        {
            ResetProjectInfo("双击上方LOGO以连接PM");
            ProgressBarValue = 0;
        }
        else if (pm.Session?.Directory == null) //pm窗口中没有实际项目
        {
            ResetProjectInfo("双击上方LOGO以连接PM");
            ProgressBarValue = 0;
            ShowMessage("项目为空或者未保存！");
        }
        //当前实际项目中的项目名是否和单例中的名称一致
        //不一致说明pm窗口中的项目发生了改变，需要重新连接一次
        else if (pm.Session.Directory.Name != pm.PMProjectName)
        {
            ConnectPM();
        }
    }

    /// <summary>
    /// 双击主页的pm logo 进行连接pm
    /// </summary>
    public async void ConnectPM()
    {
        ResetProjectInfo("Loading...  ");
        //进度条操作
        ProgressBarState = true;
        //消息提示
        ShowMessage("正在连接中...");

        WinColor = WinColorHelper.Instance.Brush;

        try
        {
            await Task.Run(() =>
            {
                //开始连接pm 创建当前pm窗口对象
                PwoermillObjeck.Instance.PowerMill = new PMAutomation(
                    Autodesk.ProductInterface.InstanceReuse.UseExistingInstance
                );
                //获取当前pm档对象
                PwoermillObjeck.Instance.Session = PwoermillObjeck.Instance.PowerMill.ActiveProject;
            });
        }
        catch (Exception)
        {
            ProgressBarState = false;
            ResetProjectInfo("双击上方LOGO以连接PM");
            ShowMessage("连接 PowerMill 失败，请确认 PowerMill 已正确安装并运行！");
            return;
        }

        var pm = PwoermillObjeck.Instance;
        bool isProjectInfoParsed = false;

        if (pm.Session?.Directory != null)
        {
            //项目名称
            pm.ProjectPath = pm.Session.Directory.Path;
            pm.PMProjectName = pm.Session.Directory.Name;
            ProjectkName = "已连接：" + pm.PMProjectName;
            pm.PowerMill.RunMacro("TOOLBAR COMMANDBAR LOWER"); //关闭命令行以提高取参速度

            try
            {
                const string SplitString = "PM";
                string[] pathTokens = pm.ProjectPath.Split(
                    new string[] { SplitString },
                    StringSplitOptions.RemoveEmptyEntries
                );
                //项目路径
                ProjectkPath2Open = pathTokens[0];
                string[] pmInfoTokens = pathTokens[^1].Replace("\\", "").Split('-');
                //零件名称、机台名称
                pm.PartName = PartName = pmInfoTokens[^2];
                pm.MachineName = MachineName = pmInfoTokens[^1];

                //大的项目名称
                string[] projectDirTokens = pathTokens[0].Split('\\', StringSplitOptions.RemoveEmptyEntries);
                pm.ProjectName = projectDirTokens[^2];
                string[] numberTokens = projectDirTokens[^1].Split('-');
                //zn 代码
                pm.ZNNumber = ZNNumber = numberTokens[0];
                pm.ZNNumPatr2 = ZNNumber.Split('.')[1];
                //物料编码
                pm.PartNumber = PartNumber = numberTokens[2];
                isProjectInfoParsed = true;
            }
            catch (Exception)
            {
                ProjectkName = "双击上方LOGO以连接PM";
                ProgressBarState = false;
                ShowMessage("PM项目文件夹命名规范有问题，请检查！");
            }

            //进度条操作
            ProgressBarState = false;
            ProgressBarValue = 100;

            if (isProjectInfoParsed)
                ShowMessage("PowerMill 连接完成", CompletionMessageDuration);
        }
        else
        {
            ProjectkName = "双击上方LOGO以连接PM";
            ProgressBarState = false;
            ShowMessage("项目为空或者未保存！");
        }
    }

    /// <summary>
    /// 打开项目文件夹
    /// </summary>
    private void OpenProjectkPath()
    {
        if (!ProjectkName.Contains("已连接"))
            return;

        Task.Run(() =>
        {
            try
            {
                Process.Start("explorer.exe", ProjectkPath2Open);
            }
            catch (Exception) { }
        });
    }

    private void ResetProjectInfo(string projectName)
    {
        ProjectkName = projectName;
        PartName = "";
        ZNNumber = "";
        PartNumber = "";
        MachineName = "";
        ProjectkPath2Open = "";
    }

    //显示一条消息；新消息会替换上一条，默认 3 秒后自动隐藏，也可指定时长
    private void ShowMessage(string message, TimeSpan? duration = null)
    {
        MyMessageQueue.Clear();
        MyMessageQueue.Enqueue(message, null, null, null, false, true, duration);
    }
}
