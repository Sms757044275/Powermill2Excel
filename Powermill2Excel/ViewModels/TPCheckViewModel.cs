using Autodesk.ProductInterface.PowerMILL;
using MaterialDesignThemes.Wpf;
using Powermill2Excel.Models;
using Prism.Commands;
using Prism.Mvvm;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using System.Xml;
using ListBox = System.Windows.Controls.ListBox;

namespace Powermill2Excel.ViewModels;

internal class TPCheckViewModel : BindableBase
{
    //操作完成提示的显示时长
    private static readonly TimeSpan CompletionMessageDuration = TimeSpan.FromSeconds(1);

    #region 字段属性

    //用于多线程取消任务
    private CancellationTokenSource _cts;

    private SnackbarMessageQueue _myMessageQueue; //Snackbar的持续时间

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

    private bool _isPageAble;

    public bool IsPageAble
    {
        get => _isPageAble;
        set => SetProperty(ref _isPageAble, value);
    }

    //当前pm中的刀路集合/用来绑定前台
    private List<PMToolpath> _tpList;

    public List<PMToolpath> TPList
    {
        get => _tpList;
        set => SetProperty(ref _tpList, value);
    }

    //过滤无用刀路的切换开关
    private bool _filterSwitch;

    public bool FilterSwitch
    {
        get => _filterSwitch;
        set => SetProperty(ref _filterSwitch, value);
    }

    //加前缀
    private bool _prefixCheckbox;

    public bool PrefixCheckbox
    {
        get => _prefixCheckbox;
        set => SetProperty(ref _prefixCheckbox, value);
    }

    //加后缀的0
    private bool _postfixCheckbox;

    public bool PostfixCheckbox
    {
        get => _postfixCheckbox;
        set => SetProperty(ref _postfixCheckbox, value);
    }

    //刀路重名预览框
    private string _tpNamePreviewTextBox;

    public string TPNamePreviewTextBox
    {
        get => _tpNamePreviewTextBox;
        set => SetProperty(ref _tpNamePreviewTextBox, value);
    }

    //刀具刀号排序
    private bool _toolNumRearrangeProgress;

    public bool ToolNumRearrangeProgress
    {
        get => _toolNumRearrangeProgress;
        set => SetProperty(ref _toolNumRearrangeProgress, value);
    }

    //设置安全高度
    private double _safeZTextBox;

    public double SafeZTextBox
    {
        get => _safeZTextBox;
        set => SetProperty(ref _safeZTextBox, value);
    }

    private bool _safeZButtonProgress;

    public bool SafeZButtonProgress
    {
        get => _safeZButtonProgress;
        set => SetProperty(ref _safeZButtonProgress, value);
    }

    private string _safeZButtonText;

    public string SafeZButtonText
    {
        get => _safeZButtonText;
        set => SetProperty(ref _safeZButtonText, value);
    }

    //过切
    private bool _overCuttingCheckbox;

    public bool OverCuttingCheckbox
    {
        get => _overCuttingCheckbox;
        set => SetProperty(ref _overCuttingCheckbox, value);
    }

    //碰撞
    private bool _toolCrashCheckbox;

    public bool ToolCrashCheckbox
    {
        get => _toolCrashCheckbox;
        set => SetProperty(ref _toolCrashCheckbox, value);
    }

    //钻孔和刀号
    private bool _toolnumAndDrillCheckbox;

    public bool ToolnumAndDrillCheckbox
    {
        get => _toolnumAndDrillCheckbox;
        set => SetProperty(ref _toolnumAndDrillCheckbox, value);
    }

    //刀柄间隙
    private double _clearanceShankTextBox;

    public double ClearanceShankTextBox
    {
        get => _clearanceShankTextBox;
        set => SetProperty(ref _clearanceShankTextBox, value);
    }

    //夹持间隙
    private double _clearanceHolderTextBox;

    public double ClearanceHolderTextBox
    {
        get => _clearanceHolderTextBox;
        set => SetProperty(ref _clearanceHolderTextBox, value);
    }

    //是否开启设定安全高度功能
    private bool _safeZSwitch;

    public bool SafeZSwitch
    {
        get => _safeZSwitch;
        set => SetProperty(ref _safeZSwitch, value);
    }

    //安全检查按钮的属性
    private bool _safeCheckProgress;

    public bool SafeCheckProgress
    {
        get => _safeCheckProgress;
        set => SetProperty(ref _safeCheckProgress, value);
    }

    private string _safeCheckButtonText;

    public string SafeCheckButtonText
    {
        get => _safeCheckButtonText;
        set => SetProperty(ref _safeCheckButtonText, value);
    }

    #endregion

    #region command

    //切换到此view时进行触发的command
    public DelegateCommand TPCheckViewLoadedCommand { get; }

    //切换出此视图时的操作
    public DelegateCommand TPCheckViewLostFocusCommand { get; }

    //刷新tp列表的按钮命令
    public DelegateCommand<ListBox> RefreshTPListCommand { get; }

    //过滤无用刀路
    public DelegateCommand<ListBox> FilterSwitchCheckedCommand { get; }
    public DelegateCommand<ListBox> FilterSwitchUnCheckedCommand { get; }

    //刀路批量改名有关的命令
    public DelegateCommand PrefixAndPostfixCheckboxCommand { get; } //前后缀
    public DelegateCommand<ListBox> TPRenameCommand { get; }

    //非刀库刀 刀号排序
    public DelegateCommand ToolNumRearrangeCommand { get; }

    //设置安全高度
    public DelegateCommand<ListBox> SetSafeZCommand { get; }

    //刀路安全检查
    public DelegateCommand<ListBox> SafeCheckCommand { get; }

    #endregion

    public TPCheckViewModel()
    {
        //Snackbar 消息队列（在 UI 线程创建一次即可，所有消息都会自动隐藏）
        MyMessageQueue = new SnackbarMessageQueue();

        //初始化command
        RefreshTPListCommand = new DelegateCommand<ListBox>(RefreshTPList);
        TPCheckViewLoadedCommand = new DelegateCommand(CreateTPList);
        TPCheckViewLostFocusCommand = new DelegateCommand(TPCheckViewLostFocus);
        FilterSwitchCheckedCommand = new DelegateCommand<ListBox>(RefreshTPList);
        FilterSwitchUnCheckedCommand = new DelegateCommand<ListBox>(RefreshTPList);
        PrefixAndPostfixCheckboxCommand = new DelegateCommand(TPNamePrefixAndPostfix);
        TPRenameCommand = new DelegateCommand<ListBox>(TPRename);
        ToolNumRearrangeCommand = new DelegateCommand(ToolNumRearrange);
        SetSafeZCommand = new DelegateCommand<ListBox>(SetSafeZ);
        SafeCheckCommand = new DelegateCommand<ListBox>(SafeCheck);

        //初始化容器
        TPList = [];

        //初始化控件状态
        ReadCacheInfo();
    }

    #region 页面按钮

    //刷新tp列表的按钮命令
    public async void RefreshTPList(ListBox box)
    {
        ShowMessage("刷新列表中...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //取消pm提示
        powerMill.DialogsOff();
        powerMill.RefreshOff();

        await RefreshFromPowerMillAsync();

        //取消pm提示
        powerMill.DialogsOn();
        powerMill.RefreshOn();

        //清除列表中的选中项
        box.SelectedItems.Clear();

        ShowMessage("刀路列表刷新完成", CompletionMessageDuration);
    }

    //过滤刀具路径
    public static List<PMToolpath> TPlistFilter(List<PMToolpath> pMToolpaths, bool isFilter)
    {
        if (!isFilter)
            return pMToolpaths;

        return pMToolpaths
            .Where(tp => !tp.Name.Contains("无用") && !tp.Name.Contains('注'))
            .ToList();
    }

    //刀路批量改名
    private async void TPRename(ListBox box)
    {
        string tpNamePostfix = PostfixCheckbox ? "0" : ""; //刀路名称尾部
        string tpNamePrefix = TPNamePreviewTextBox.Split(
            new string[] { "xx" },
            StringSplitOptions.RemoveEmptyEntries
        )[0];

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //取消pm提示
        powerMill.DialogsOff();
        powerMill.RefreshOff();
        //显示开始
        ShowMessage("正在重命名，格式为:" + TPNamePreviewTextBox + "...");

        //先重新获取列表然后进行操作
        await RefreshFromPowerMillAsync();

        //没有选择特定刀路时，对全部刀路改名
        var targetToolpaths = GetTargetToolpaths(box);

        await Task.Run(() =>
        {
            int index = 1;
            foreach (var tp in targetToolpaths)
            {
                tp.Name = tpNamePrefix + index.ToString("000") + tpNamePostfix;
                index++;
            }
            //重新获得重命名随机数
            TPNamePrefixAndPostfix();
            //刷新列表
            CreateTPList();
        });

        //取消pm提示
        powerMill.DialogsOn();
        powerMill.RefreshOn();

        ShowMessage("刀路改名完成", CompletionMessageDuration);
    }

    //非刀库刀 刀号排序
    private async void ToolNumRearrange()
    {
        //显示开始
        ShowMessage("正在对非刀库刀具进行刀号排序...");
        ToolNumRearrangeProgress = true;

        await Task.Run(() =>
        {
            var powerMill = PwoermillObjeck.Instance.PowerMill;
            powerMill.DialogsOn();
            powerMill.RefreshOn();

            powerMill.RunMacro(
                "INFOBOX NEW \"ToolNumRearrange\"",
                "INFOBOX STYLE \"Normal\"",
                "INFOBOX STATE \"auto_newline\" TRUE",
                "INFOBOX STATE \"text_colour\" '0,0,0'"
            );

            string pathsReadout = powerMill.ExecuteEx("PRINT FOLDER 'TOOL'").ToString();

            //创建非刀库文件夹
            if (!pathsReadout.Contains("Tool\\非刀库\\"))
                powerMill.RunMacro("CREATE FOLDER \"Tool\" 非刀库");

            // 截取分段
            pathsReadout = pathsReadout.Replace("\r", string.Empty);
            string[] toolFolderPaths = pathsReadout.Split('\n');

            //获取固定刀库文件夹名称
            string fixedFolderName = toolFolderPaths.FirstOrDefault(t => t.Contains("固定刀库"));

            //获取固定刀库、非刀库文件夹下的刀具名称
            var fixedToolNames = powerMill
                .GetPowerMillParameterXML("extract(folder('" + fixedFolderName + "'),'name')")
                .GetElementsByTagName("string");
            var nonToolNames = powerMill
                .GetPowerMillParameterXML("extract(folder('TOOL\\非刀库'),'name')")
                .GetElementsByTagName("string");

            //获取固定刀库最大刀号
            List<int> fixedNumbers = [];
            foreach (XmlNode toolName in fixedToolNames)
            {
                fixedNumbers.Add(
                    powerMill.ActiveProject.Tools.GetByName(toolName.InnerText).ToolNumber
                );
            }
            int toolNumber = fixedNumbers.Max(); //固定刀库的最大刀号

            if (nonToolNames.Count != 0)
            {
                powerMill.Execute("INFOBOX APPEND \"清理非刀库文件夹中，请等待...\"");
                foreach (XmlNode toolName in nonToolNames)
                {
                    powerMill.Execute("EDIT FOLDER \"Tool\\非刀库\" REMOVE " + toolName.InnerText);
                }
            }

            List<string> nonToolNamesOut = []; //非刀库刀具的新名称
            powerMill.Execute(
                "INFOBOX APPEND \"清理已完成！\"",
                "INFOBOX CLEAR",
                "INFOBOX STYLE \"Normal\"",
                "INFOBOX STATE \"auto_newline\" TRUE",
                "INFOBOX STATE \"text_colour\" '0,200,0'",
                "INFOBOX APPEND \"非刀库列表：\"",
                "INFOBOX APPEND \"=======================================\""
            );

            foreach (var tp in TPList)
            {
                if (tp.ToolName.Contains("非刀库") && !nonToolNamesOut.Contains(tp.ToolName))
                {
                    toolNumber++; //固定刀号+1
                    powerMill.Execute(
                        "EDIT TOOL \"" + tp.ToolName + "\" NUMBER " + toolNumber + "Yes"
                    ); //更改刀号
                    string newName = "T" + toolNumber + "-非刀库" + tp.ToolName.Split("非刀库")[1];
                    powerMill.RunMacro(
                        "RENAME TOOL " + tp.ToolName + " " + newName,
                        "INFOBOX APPEND \"" + newName + "\"",
                        "EDIT FOLDER  \"Tool\\非刀库\" INSERT " + newName + " last"
                    ); //重命名刀具，打印信息，移动刀具
                    nonToolNamesOut.Add(newName); //保存重命名后的刀具名
                }
            }

            //输出信息 汇总刀具数量
            powerMill.RunMacro(
                "INFOBOX APPEND \"=======================================\"",
                "INFOBOX APPEND \"共：" + nonToolNamesOut.Count + "把非刀库刀具" + "\""
            );
        });
        ToolNumRearrangeProgress = false;
        ShowMessage("非刀库刀号排序完成", CompletionMessageDuration);
    }

    //设置安全高度
    private async void SetSafeZ(ListBox box)
    {
        bool isStarting = SafeZButtonText.Contains("设定");
        bool hasValue = SafeZTextBox != 0;
        bool isCanceled = false;

        if (isStarting) //开始检查状态
        {
            //用于异步取消的方法
            _cts = new CancellationTokenSource();

            //获得用户的输入
            string[] safeZMacros =
            [
                "EDIT PAR 'Rapid.IncrementalSafeZ' '" + SafeZTextBox + "'",
                "EDIT PAR 'Rapid.IncrementalStartZ' '5'",
                "EDIT TOOLPATH SAFEAREA RESET",
                "RESET TOOLPATH RAPID"
            ];

            var powerMill = PwoermillObjeck.Instance.PowerMill;
            //取消pm提示
            powerMill.DialogsOff();
            powerMill.RefreshOff();
            //显示开始
            ShowMessage("正在修改安全高度为:" + SafeZTextBox + "...");

            SafeZButtonText = "停止";
            SafeZButtonProgress = true;

            //先重新获取列表然后进行操作
            await RefreshFromPowerMillAsync();

            //没有选择特定刀路时，对全部刀路进行设置
            var targetToolpaths = GetTargetToolpaths(box);

            if (hasValue)
            {
                await Task.Run(() =>
                {
                    var pm = PwoermillObjeck.Instance.PowerMill;
                    pm.RunMacro("DEACTIVATE TOOLPATH", "DEACTIVATE TOOL");
                    foreach (var tp in targetToolpaths)
                    {
                        //每次循环都进行检查是否触发停止
                        if (_cts.Token.IsCancellationRequested)
                        {
                            _cts.Dispose();
                            return;
                        }

                        tp.IsActive = true;
                        pm.RunMacro(safeZMacros);
                        if (tp.Strategy == "drill")
                        {
                            tp.Connections.Link1st = LinkTypes.Incremental;
                            tp.Connections.Link2nd = LinkTypes.Incremental;
                        }
                    }
                });
            }
            else
            {
                MessageBox.Show(
                    "请先输入安全高度！！！",
                    "温馨提示",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information,
                    MessageBoxResult.OK,
                    MessageBoxOptions.DefaultDesktopOnly
                );
            }

            isCanceled = _cts.IsCancellationRequested;

            //注销线程 节约内存
            _cts.Dispose();
        }
        else //停止检查
        {
            _cts.Cancel();
            isCanceled = true;
        }

        box.SelectedItems.Clear();
        SafeZButtonText = "设定";
        SafeZButtonProgress = false;

        await Task.Run(() =>
        {
            var powerMill = PwoermillObjeck.Instance.PowerMill;
            powerMill.RunMacro("DEACTIVATE TOOLPATH", "DEACTIVATE TOOL");
            //刷新列表
            powerMill.ActiveProject.Refresh();
            CreateTPList();
            //取消pm提示
            powerMill.DialogsOn();
            powerMill.RefreshOn();
        });

        if (isCanceled)
            ShowMessage("安全高度设置已停止", CompletionMessageDuration);
        else if (hasValue)
            ShowMessage("安全高度设置完成", CompletionMessageDuration);
    }

    //批量刀路检查
    private async void SafeCheck(ListBox box)
    {
        //显示开始
        ShowMessage("正在批量检查...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //取消pm提示
        powerMill.DialogsOff();
        powerMill.RefreshOff();

        bool isStarting = SafeCheckButtonText.Contains("安全");
        bool isCanceled = false;

        if (isStarting) //开始检查状态
        {
            //用于异步取消的方法
            _cts = new CancellationTokenSource();

            //用于刀号检查的一个字典
            Dictionary<int, string> toolDic = [];

            //修改控件状态
            SafeCheckButtonText = "停止检查";
            SafeCheckProgress = true;

            //获得用户的输入
            string[] gougeMacros =
            [
                "EDIT COLLISION TYPE Gouge",
                "EDIT COLLISION SCOPE ALL",
                "EDIT COLLISION SPLIT_TOOLPATH N",
                "EDIT COLLISION STOCKMODEL_CHECK N",
                "EDIT COLLISION APPLY"
            ];

            string[] collisionMacros =
            [
                "EDIT COLLISION TYPE COLLISION",
                "EDIT COLLISION SPLIT_TOOLPATH N",
                "EDIT COLLISION STOCKMODEL_CHECK N",
                "EDIT COLLISION ADJUST_TOOL N",
                "EDIT COLLISION HOLDER_CLEARANCE '" + ClearanceHolderTextBox + "'",
                "EDIT COLLISION SHANK_CLEARANCE '" + ClearanceShankTextBox + "'",
                "EDIT COLLISION APPLY"
            ];

            powerMill.DialogsOff();
            powerMill.RefreshOff();
            powerMill.RunMacro("DEACTIVATE TOOLPATH", "DEACTIVATE TOOL");

            //先重新获取列表然后进行操作
            await RefreshFromPowerMillAsync();

            //如果用户有选择特定刀路就使用特定刀路，没有就全部刀路进行执行
            var targetToolpaths = GetTargetToolpaths(box);

            await Task.Run(() =>
            {
                try
                {
                    foreach (var tp in targetToolpaths)
                    {
                        //每次循环都进行检查是否触发停止
                        if (_cts.Token.IsCancellationRequested)
                        {
                            _cts.Dispose();
                            return;
                        }

                        if (OverCuttingCheckbox) //过切检查
                        {
                            tp.IsActive = true;
                            powerMill.RunMacro(gougeMacros);
                        }
                        if (ToolCrashCheckbox) //碰撞检查
                        {
                            tp.IsActive = true;
                            powerMill.RunMacro(collisionMacros);
                        }
                        if (ToolnumAndDrillCheckbox && tp.Strategy == "drill") //钻孔检查
                        {
                            DrillCheck(tp as PMToolpathDrilling);
                        }
                    }

                    if (ToolnumAndDrillCheckbox) //刀号检查需要全局做一次，以确保安全
                    {
                        foreach (var tp in TPList)
                        {
                            ToolNumCheck(tp, toolDic); //刀号检查 刀号为零 或者 刀号重复
                        }
                    }
                }
                catch (TaskCanceledException) { }

                powerMill.RunMacro("DEACTIVATE TOOLPATH", "DEACTIVATE TOOL");
                //修改控件状态
                SafeCheckButtonText = "安全检查";
                SafeCheckProgress = false;
                //注销线程 节约内存
                _cts.Dispose();
            });

            isCanceled = _cts.IsCancellationRequested;
        }
        else //停止检查
        {
            _cts.Cancel();
            isCanceled = true;
            //修改控件状态
            SafeCheckButtonText = "安全检查";
            SafeCheckProgress = false;
        }

        await Task.Run(() =>
        {
            powerMill.RunMacro("DEACTIVATE TOOLPATH", "DEACTIVATE TOOL");
            //刷新列表
            powerMill.ActiveProject.Refresh();
            CreateTPList();
            //取消pm提示
            powerMill.DialogsOn();
            powerMill.RefreshOn();
        });
        box.SelectedItems.Clear();

        if (isCanceled)
            ShowMessage("刀路安全检查已停止", CompletionMessageDuration);
        else
            ShowMessage("刀路安全检查完成", CompletionMessageDuration);
    }

    #endregion

    #region 方法

    //当view失去焦点（用户切换出tpcheck模块后发生）
    private void TPCheckViewLostFocus()
    {
        //保存当前窗口的按钮文本框的值
        var cache = TPCheckviewInfo.Instance;
        cache.FilterSwitch = FilterSwitch;
        cache.PrefixCheckbox = PrefixCheckbox;
        cache.PostfixCheckbox = PostfixCheckbox;
        cache.TPNamePreviewTextBox = TPNamePreviewTextBox;
        cache.SafeZSwitch = SafeZSwitch;
        cache.SafeZTextBox = SafeZTextBox;
        cache.OverCuttingCheckbox = OverCuttingCheckbox;
        cache.ToolCrashCheckbox = ToolCrashCheckbox;
        cache.ToolnumAndDrillCheckbox = ToolnumAndDrillCheckbox;
        cache.ClearanceShankTextBox = ClearanceShankTextBox;
        cache.ClearanceHolderTextBox = ClearanceHolderTextBox;
        cache.Save();
    }

    // 获取pm项目中的 tplist
    private void CreateTPList()
    {
        WinColor = WinColorHelper.Instance.Brush;

        if (PwoermillObjeck.Instance.IsConnected)
        {
            //连接好了pm，且打开了保存的pm项目
            var powerMill = PwoermillObjeck.Instance.PowerMill;
            powerMill.RunMacro("TOOLBAR COMMANDBAR LOWER"); //关闭命令行以提高取参速度
            powerMill.RunMacro("TEXTINFO ACCEPT"); //关闭消息提示框

            TPList = ToolpathsSorted(PwoermillObjeck.Instance.Session);
            TPList = TPlistFilter(TPList, FilterSwitch);
            IsPageAble = true;
            SafeZSwitch = true;

            if (TPList.Count != 0) //切换了pm项目 提示用户重新连接
            {
                if (TPList[0].Exists == false) //切换项目后，刀路名称原先的刀路不存在。
                {
                    InvalidateProjectState();
                }
                else
                {
                    //切换了项目 但是有和原来刀路重名的刀路，进行刀路id匹配
                    Guid oldId = TPList[0].ID;
                    Guid newId = PwoermillObjeck.Instance
                        .Session.Toolpaths.GetByName(TPList[0].Name)
                        .ID;
                    if (oldId != newId)
                    {
                        InvalidateProjectState();
                    }
                }
            }
        }
        else //连接了pm，但是没有打开pm项目
        {
            SafeZSwitch = false;
            IsPageAble = false;
            TPList.Clear();
            ShowMessage("项目为空或者未保存！");
        }
    }

    //切换项目后重置页面状态
    private void InvalidateProjectState()
    {
        SafeZSwitch = false;
        IsPageAble = false;
        TPList.Clear();
        ShowMessage("pm项目已改变，请返回主页刷新！");
    }

    // 读取缓存文件 对页面的控件进行初始化
    public void ReadCacheInfo()
    {
        var cache = TPCheckviewInfo.Instance;
        FilterSwitch = cache.FilterSwitch;
        PrefixCheckbox = cache.PrefixCheckbox;
        PostfixCheckbox = cache.PostfixCheckbox;
        TPNamePreviewTextBox = cache.TPNamePreviewTextBox;
        SafeZSwitch = cache.SafeZSwitch;
        SafeZTextBox = cache.SafeZTextBox;
        OverCuttingCheckbox = cache.OverCuttingCheckbox;
        ToolCrashCheckbox = cache.ToolCrashCheckbox;
        ToolnumAndDrillCheckbox = cache.ToolnumAndDrillCheckbox;
        ClearanceShankTextBox = cache.ClearanceShankTextBox;
        ClearanceHolderTextBox = cache.ClearanceHolderTextBox;

        SafeCheckButtonText = "安全检查";
        SafeCheckProgress = false;
        SafeZButtonText = "设定";
        SafeZButtonProgress = false;
    }

    //刀路改名预览框
    private void TPNamePrefixAndPostfix()
    {
        string tpNamePostfix = PostfixCheckbox ? "0" : ""; //刀路名称尾部
        TPNamePreviewTextBox = (PrefixCheckbox ? GetRandom_char() : "") + GetRandom_NUM() + "xx" + tpNamePostfix;
    }

    //生成随机字母
    public static string GetRandom_char()
    {
        return ((char)Random.Shared.Next('a', 'z' + 1)).ToString();
    }

    //生成随机数
    public static string GetRandom_NUM()
    {
        return ((char)Random.Shared.Next('0', '9' + 1)).ToString();
    }

    /// <summary>
    /// 刀号检查
    /// </summary>
    public static void ToolNumCheck(PMToolpath TP, Dictionary<int, string> ToolDic)
    {
        int toolNum = TP.ToolNumber; //获取当前刀号（PMToolpath 已有该属性，无需再取 Tool）
        string toolName = TP.ToolName;
        string toolNumKeyChar = toolName.Split('-')[0];

        if (toolNumKeyChar == "T") //刀号为零,或者没有进行非刀库排序
        {
            TP.Name += "***刀号为零";
        }
        else if (!ToolDic.TryAdd(toolNum, toolName)) //字典中有相同刀号
        {
            ToolDic.TryGetValue(toolNum, out string toolNameTemp); //获取已存在的刀名进行比对
            if (toolName != toolNameTemp) //同刀号不同名
            {
                TP.Name += "***刀号重复";
            }
        }
    }

    /// <summary>
    /// 钻孔检查
    /// </summary>
    public static void DrillCheck(PMToolpathDrilling dril)
    {
        var powerMill = PwoermillObjeck.Instance.PowerMill;

        void Mark(string reason) => dril.Name += reason;

        double GetParameter(string parameter) =>
            powerMill.GetPowerMillEntityParameter<double>("toolpath", dril.Name, parameter);

        string toolType = dril.ToolType; //该属性会向 PowerMill 取参数，缓存一次即可

        switch (dril.CycleType.ToString())
        {
            case "SinglePeck": //"single_peck"
                if (toolType == "taper_tipped" && dril.CuttingFeed > 200)
                    Mark("***孔倒角进给过快");
                if (dril.ToolName.Contains("麻花钻"))
                    Mark("***麻花钻使用啄钻");
                if (toolType == "tap")
                    Mark("***丝锥不能钻孔");
                break;

            case "DeepDrill": //"deep_drill"
                if (GetParameter("Drill.PeckDepth.Value") == 0)
                    Mark("***深钻的步距为零");
                if (toolType == "taper_tipped" && dril.CuttingFeed > 200)
                    Mark("***孔倒角进给过快");
                if (toolType == "tap")
                    Mark("***丝锥不能钻孔");
                break;

            case "Tap": //"tap"
                double feedPerTooth = GetParameter("FeedRate.FeedPerTooth.Value");
                double pitch = GetParameter("Drill.Pitch");

                if (pitch == 0)
                    Mark("***螺纹牙距为零");
                if (Math.Round(pitch, 3) != Math.Round(feedPerTooth, 3))
                    Mark("***转速进给与螺距不匹配");
                if (toolType != "tap") //////
                    Mark("***攻牙刀具非丝锥");
                break;

            case "RigidTapping": //"tap_2"
                feedPerTooth = GetParameter("FeedRate.FeedPerTooth.Value");
                pitch = GetParameter("Drill.Pitch");
                double peckDepth = GetParameter("Drill.PeckDepth.Value");

                if (pitch == 0)
                    Mark("***螺纹牙距为零");
                if (Math.Round(pitch, 3) != Math.Round(feedPerTooth, 3))
                    Mark("***转速进给与螺距不匹配");
                if (peckDepth == 0)
                    Mark("***刚性攻丝步距为零");
                if (toolType != "tap")
                    Mark("***攻牙刀具非丝锥");
                break;

            case "Ream": // 铰孔 "bore_1"
                if (!dril.ToolName.Contains("铰刀"))
                    Mark("***铰孔策略刀具错误");
                break;

            case "Helical": //"helical""孔螺旋";
                peckDepth = GetParameter("Drill.PeckDepth.Value");
                bool useCycles = powerMill.GetPowerMillEntityParameter<bool>(
                    "toolpath",
                    dril.Name,
                    "Drill.UseCycles"
                );

                if (peckDepth == 0)
                    Mark("***螺旋节距为零");
                if (useCycles)
                    Mark("***孔螺旋循环打开");
                break;

            case "Profile": //"profile""孔轮廓"
                useCycles = powerMill.GetPowerMillEntityParameter<bool>(
                    "toolpath",
                    dril.Name,
                    "Drill.UseCycles"
                );
                if (useCycles)
                    Mark("***孔轮廓循环打开");
                break;

            case "ThreadMill": // "thread_mill"螺纹铣
                peckDepth = GetParameter("Drill.PeckDepth.Value");
                useCycles = powerMill.GetPowerMillEntityParameter<bool>(
                    "toolpath",
                    dril.Name,
                    "Drill.UseCycles"
                );
                if (peckDepth == 0)
                    Mark("***螺纹铣节距为零");
                if (useCycles)
                    Mark("***铣螺纹循环打开");
                break;
        }
    }

    /// <summary>
    /// 按 Setup 及刀路顺序获取当前项目的全部刀路
    /// </summary>
    public static List<PMToolpath> ToolpathsSorted(PMProject Session)
    {
        List<PMToolpath> output = [];

        Session.Toolpaths.OrderByExplorer(); //刀路先按路径排序

        var pmSetups = Session.Setups.ToList();
        //出来setup中的数据
        if (pmSetups.Count > 0 && pmSetups[0].Exists == true)
        {
            foreach (var pmSetup in pmSetups)
            {
                if (pmSetup.Toolpaths.Count > 0)
                    output.AddRange(pmSetup.Toolpaths);
            }
        }

        //出来toolpaths中的数据
        foreach (var tp in Session.Toolpaths.ToList())
        {
            if (!output.Exists(item => item.Name == tp.Name)) //过滤掉在Setup中重复的
                output.Add(Session.Toolpaths.GetByName(tp.Name));
        }
        return output;
    }

    #endregion

    #region 公共辅助

    //先重新获取列表然后进行操作（PowerMill 必须刷新两次，不然会报错）
    private Task RefreshFromPowerMillAsync()
    {
        return Task.Run(() =>
        {
            var powerMill = PwoermillObjeck.Instance.PowerMill;
            powerMill.ActiveProject.Refresh();
            powerMill.ActiveProject.Refresh();
            CreateTPList();
        });
    }

    //若选中了刀路则处理选中的刀路，否则处理全部刀路
    private List<PMToolpath> GetTargetToolpaths(ListBox box)
    {
        if (box.SelectedItems.Count == 0)
            return TPList;

        return box.SelectedItems.Cast<PMToolpath>().ToList();
    }

    //显示一条消息；新消息会替换上一条，默认 3 秒后自动隐藏，也可指定时长
    private void ShowMessage(string message, TimeSpan? duration = null)
    {
        MyMessageQueue.Clear();
        MyMessageQueue.Enqueue(message, null, null, null, false, true, duration);
    }

    #endregion
}
