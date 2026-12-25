using Autodesk.Geometry;
using Autodesk.ProductInterface.PowerMILL;
using MaterialDesignThemes.Wpf;
using MetadataExtractor;
using Microsoft.Office.Interop.Excel;
using Powermill2Excel.Models;
using Prism.Commands;
using Prism.Mvvm;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using System.Xml;

using Application = Microsoft.Office.Interop.Excel.Application;
using ListBox = System.Windows.Controls.ListBox;
using Range = Microsoft.Office.Interop.Excel.Range;
using Vector = Autodesk.Geometry.Vector;
using Workbook = Microsoft.Office.Interop.Excel.Workbook;
using Worksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace Powermill2Excel.ViewModels;

internal partial class ExportExcelViewModel : BindableBase
{
    private const char Quote = '"';

    //操作完成提示的显示时长
    private static readonly TimeSpan CompletionMessageDuration = TimeSpan.FromSeconds(1);

    #region 字段属性

    //excel 对象
    public static Application Ex { get; set; } = new Application();
    public static Workbook ExBook { get; set; }
    public static Worksheet EXSheet { get; set; }

    private SnackbarMessageQueue _myMessageQueue; //Snackbar的持续时间

    public SnackbarMessageQueue MyMessageQueue
    {
        get => _myMessageQueue;
        set => SetProperty(ref _myMessageQueue, value);
    }

    //是否启用此页面
    private bool _isPageAble;

    public bool IsPageAble
    {
        get => _isPageAble;
        set => SetProperty(ref _isPageAble, value);
    }

    private Brush _winColor;

    public Brush WinColor
    {
        get => _winColor;
        set => SetProperty(ref _winColor, value);
    }

    //用于存nc的一个list
    private List<PMNCProgram> _ncList;

    public List<PMNCProgram> NCList
    {
        get => _ncList;
        set => SetProperty(ref _ncList, value);
    }

    //工艺卡保存路径
    private string _savePath;

    public string SavePath
    {
        get => _savePath;
        set => SetProperty(ref _savePath, value);
    }

    //nc文件路径
    private string _ncPath;

    public string NCPath
    {
        get => _ncPath;
        set => SetProperty(ref _ncPath, value);
    }

    //全选和清空 按钮
    private string _selectedButtonModSwitch;

    public string SelectedButtonModSwitch
    {
        get => _selectedButtonModSwitch;
        set => SetProperty(ref _selectedButtonModSwitch, value);
    }

    #endregion

    #region command

    // 页面加载事件command
    public DelegateCommand ViewLoadedCommand { get; }

    //用户双击listbox时的command
    public DelegateCommand<ListBox> NCListboxMouseDoubleClickCommand { get; }

    //刷新按钮
    public DelegateCommand<ListBox> RefiashNCListCommand { get; }

    //全选和清空 按钮
    public DelegateCommand<ListBox> SelectedAllCommand { get; }

    //一键生成工艺卡
    public DelegateCommand<ListBox> CreateAllCardCommand { get; }

    //生成工艺卡按钮
    public DelegateCommand<ListBox> CreateCNCProcessCardCommand { get; }

    //生成非刀库列表按钮
    public DelegateCommand<ListBox> CreateToolListCardCommand { get; }

    //生成工艺卡封面按钮
    public DelegateCommand<ListBox> CreateCNCProcessCardCoverCommand { get; }

    //打开nc存放路径文件夹
    public DelegateCommand OpenNCPathCommand { get; }

    #endregion

    #region 构造

    public ExportExcelViewModel()
    {
        //Snackbar 消息队列（在 UI 线程创建一次即可，所有消息都会自动隐藏）
        MyMessageQueue = new SnackbarMessageQueue();

        //初始化command
        ViewLoadedCommand = new DelegateCommand(CreateNCList);
        NCListboxMouseDoubleClickCommand = new DelegateCommand<ListBox>(NCListboxMultipleSelect);
        RefiashNCListCommand = new DelegateCommand<ListBox>(RefreshNCList);
        SelectedAllCommand = new DelegateCommand<ListBox>(SelectedAll);
        CreateAllCardCommand = new DelegateCommand<ListBox>(CreateAllCard);
        CreateCNCProcessCardCommand = new DelegateCommand<ListBox>(CreateCNCProcessCard);
        CreateToolListCardCommand = new DelegateCommand<ListBox>(CreateToolListCard);
        CreateCNCProcessCardCoverCommand = new DelegateCommand<ListBox>(CreateCNCProcessCardCover);
        OpenNCPathCommand = new DelegateCommand(OpenNCPath);

        //初始化容器
        NCList = [];
    }

    #endregion

    #region 页面按钮

    //刷新按钮
    private async void RefreshNCList(ListBox box)
    {
        ShowMessage("刷新列表中...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //取消pm提示
        powerMill.DialogsOff();
        powerMill.RefreshOff();

        // 必须刷新两次，不然会报错
        await RefreshFromPowerMillAsync();

        //取消pm提示
        powerMill.DialogsOn();
        powerMill.RefreshOn();

        //清除列表中的选中项
        box.SelectedItems.Clear();

        ShowMessage("NC 列表刷新完成", CompletionMessageDuration);
    }

    //全选和清空 按钮
    private void SelectedAll(ListBox box)
    {
        if (box.Items.Count == 0)
            return;

        if (SelectedButtonModSwitch == "全选")
        {
            box.SelectAll();
            SelectedButtonModSwitch = "清空";
        }
        else
        {
            box.UnselectAll();
            SelectedButtonModSwitch = "全选";
        }

        ShowMessage(
            SelectedButtonModSwitch == "清空" ? "已全选 NC" : "已清空 NC 选择",
            CompletionMessageDuration
        );
    }

    //一键出工艺卡按钮
    private async void CreateAllCard(ListBox box)
    {
        ShowMessage("正在导出...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //最小化pm窗口
        powerMill.RunMacro("GUI MINIMISE");
        powerMill.DialogsOff();

        box.SelectAll();

        //先重新获取列表然后进行操作
        await RefreshFromPowerMillAsync();
        List<List<PMNCProgram>> allNcGroups = GroupNCList();

        if (allNcGroups.Count == 0)
        {
            powerMill.DialogsOn();
            MessageBox.Show(
                "没有nc项目",
                "温馨提示",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.DefaultDesktopOnly
            );
            return;
        }

        //模板文件位置
        string excelPath = ExcelTemplatePath("工艺卡（总）.xlsx");
        if (!File.Exists(excelPath))
        {
            powerMill.DialogsOn();
            MessageBox.Show(
                "Excel模板文件不存在，请检查！",
                "温馨提示",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.DefaultDesktopOnly
            );
            return;
        }

        //开始excel操作，先准备好excel中的sheet
        Ex.Visible = true; //是否显示excel
        ExBook = Ex.Workbooks.Open(excelPath, null, true); //打开excel
        ExBook.Activate();
        EXSheet = (Worksheet)ExBook.Sheets[3]; //第三个是工艺卡

        for (int i = 0; i < allNcGroups.Count - 1; i++)
        {
            EXSheet.Copy(Type.Missing, (Worksheet)ExBook.Sheets[3]);
        }

        for (int k = 1; k <= allNcGroups.Count; k++)
        {
            EXSheet = (Worksheet)ExBook.Sheets[k + 2];
            EXSheet.Name = "OP" + k + "0";
        }

        //写入nc信息
        await Task.Run(async () =>
        {
            for (int i = 0; i < allNcGroups.Count; i++)
            {
                await WriteNCinfo(6, allNcGroups[i], i + 3);
            }
        });

        //写入刀具列表和封面
        await Task.Run(() => WriteToolPage(2, NCList));
        await Task.Run(() => WriteCardCoverPage());

        //保存文件
        SaveExcelFile("工艺卡(总)-OP");

        powerMill.DialogsOn();
        ShowMessage("一键生成工艺卡完成", CompletionMessageDuration);
    }

    //生成工艺卡按钮
    private async void CreateCNCProcessCard(ListBox box)
    {
        ShowMessage("正在导出...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        powerMill.DialogsOff();
        //最小化pm窗口
        powerMill.RunMacro("GUI MINIMISE");

        //模板文件位置
        string ncListPagePath = ExcelTemplatePath("程序卡.xlsx");
        const int startRow = 6; //写excel的开始行

        await RefreshFromPowerMillAsync();

        //如果用户有选择特定刀路就使用特定刀路
        if (box.SelectedItems.Count == 0)
        {
            MessageBox.Show(
                "请先选择需要输出的NC！",
                "温馨提示",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.DefaultDesktopOnly
            );
            powerMill.DialogsOn();
            return;
        }

        List<PMNCProgram> selectedNc = GetSelectedNCPrograms(box);
        bool isExported = false;

        //开始excel操作
        await Task.Run(async () =>
        {
            if (File.Exists(ncListPagePath))
            {
                Ex.Visible = true; //是否显示excel
                ExBook = Ex.Workbooks.Open(ncListPagePath, null, true); //打开excel

                //写入信息
                await WriteNCinfo(startRow, selectedNc, 1);

                SaveExcelFile("程序卡-" + PwoermillObjeck.Instance.MachineName + "-OP");
                isExported = true;
            }
            else
            {
                MessageBox.Show(
                    "没有程序卡模板，或者没有勾选列表nc",
                    "温馨提示",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information,
                    MessageBoxResult.OK,
                    MessageBoxOptions.DefaultDesktopOnly
                );
            }
        });

        powerMill.DialogsOn();

        if (isExported)
            ShowMessage("程序卡生成完成", CompletionMessageDuration);
    }

    //生成非刀库列表按钮
    private async void CreateToolListCard(ListBox box)
    {
        ShowMessage("正在导出...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //最小化pm窗口
        powerMill.RunMacro("GUI MINIMISE");

        //模板文件位置
        string toolListPagePath = ExcelTemplatePath("非刀库清单.xlsx");

        await RefreshFromPowerMillAsync();

        //如果用户有选择特定刀路就使用特定刀路
        if (box.SelectedItems.Count == 0)
        {
            MessageBox.Show(
                "请先选择需要输出的NC！",
                "温馨提示",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.DefaultDesktopOnly
            );
            powerMill.DialogsOn();
            return;
        }

        List<PMNCProgram> selectedNc = GetSelectedNCPrograms(box);

        if (!File.Exists(toolListPagePath))
        {
            MessageBox.Show(
                "没有非刀库模板，或者没有勾选列表nc",
                "温馨提示",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.DefaultDesktopOnly
            );
            powerMill.DialogsOn();
            return;
        }

        await Task.Run(async () =>
        {
            //开始excel操作
            Ex.Visible = true; //是否显示excel
            ExBook = Ex.Workbooks.Open(toolListPagePath, null, true); //打开excel
            await WriteToolPage(1, selectedNc);
            SaveExcelFile("非刀库清单-" + PwoermillObjeck.Instance.MachineName + "-OP");
        });

        powerMill.DialogsOn();
        ShowMessage("非刀库清单生成完成", CompletionMessageDuration);
    }

    //生成工艺卡封面
    private async void CreateCNCProcessCardCover(ListBox box)
    {
        ShowMessage("正在导出...");

        var powerMill = PwoermillObjeck.Instance.PowerMill;
        //取消pm提示
        powerMill.DialogsOff();

        string coverPagePath = ExcelTemplatePath("工艺卡（封面）.xlsx");

        bool isExported = await Task.Run(() =>
        {
            if (File.Exists(coverPagePath))
            {
                //开始excel操作
                Ex.Visible = true; //是否显示excel
                ExBook = Ex.Workbooks.Open(coverPagePath, null, true); //打开excel
                WriteCardCoverPage();
                SaveExcelFile("工艺卡-OP");
                return true;
            }

            MessageBox.Show(
                "Excel模板文件不存在，请检查！",
                "温馨提示",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.DefaultDesktopOnly
            );
            powerMill.DialogsOn();
            return false;
        });

        powerMill.DialogsOn();

        if (isExported)
            ShowMessage("工艺卡封面生成完成", CompletionMessageDuration);
    }

    //打开nc存放路径文件夹
    private void OpenNCPath()
    {
        Task.Run(() =>
        {
            if (NCPath == null)
                return;

            try
            {
                System.Diagnostics.Process.Start("explorer.exe", NCPath.Replace("NC路径：", ""));
            }
            catch (Exception) { }
        });
    }

    #endregion

    #region 方法

    //加载页面时动作 创建list 等初始化操作
    private void CreateNCList()
    {
        WinColor = WinColorHelper.Instance.Brush;

        var pm = PwoermillObjeck.Instance;
        if (pm.IsConnected)
        {
            //连接好了pm，且打开了保存的pm项目
            pm.PowerMill.RunMacro("TOOLBAR COMMANDBAR LOWER"); //关闭命令行以提高取参速度
            pm.PowerMill.RunMacro("TEXTINFO ACCEPT"); //关闭消息提示框

            NCList = GetNCProgramList();

            if (NCList.Count != 0)
            {
                if (NCList[0] == null) //切换了pm项目 提示用户重新连接
                {
                    NCList.Clear();
                    NCPath = "";
                    IsPageAble = false;
                    ShowMessage("pm项目已改变，请返回主页刷新！");
                }
                else
                {
                    //获取nc输出路径
                    const string NcProgramToken = "{ncprogram}";
                    const string PmToken = "PM";
                    var nc = NCList[0];
                    NCPath = nc.OutputFileName.Split(NcProgramToken)[0];
                    NCPath = "NC路径：" + NCPath.Replace(@"/", @"\");
                    SavePath = Path.Combine(
                        pm.ProjectPath.Split([PmToken], StringSplitOptions.RemoveEmptyEntries)[0],
                        "joblistreport"
                    );
                    IsPageAble = true;
                }
            }
        }
        else //连接了pm，但是没有打开pm项目
        {
            NCList.Clear();
            NCPath = "";
            IsPageAble = false;
            ShowMessage("项目为空或者未保存！");
        }

        SelectedButtonModSwitch = "全选";
    }

    //listbox的操作
    private void NCListboxMultipleSelect(ListBox box)
    {
        if (box.SelectedItem is PMNCProgram selected && selected.Name.Length > 8)
        {
            string keyStr = selected.Name[..8];
            box.UnselectAll();
            foreach (var item in box.Items.OfType<PMNCProgram>().Where(nc => nc.Name.Contains(keyStr)))
            {
                box.SelectedItems.Add(item);
            }
            if (box.SelectedItems.Count > 0)
                SelectedButtonModSwitch = "清空";
        }
    }

    /// <summary>
    /// 对list进行分序
    /// </summary>
    public List<List<PMNCProgram>> GroupNCList()
    {
        if (NCList == null || NCList.Count == 0)
            return [];

        return NCList
            .Where(nc => nc.Name.Length > 8)
            .GroupBy(nc => nc.Name[..8])
            .Select(group => group.ToList())
            .ToList();
    }

    /// <summary>
    /// 用于获取PMNCProgram的一个方法
    /// </summary>
    private static List<PMNCProgram> GetNCProgramList()
    {
        PwoermillObjeck.Instance.PowerMill.DialogsOff();

        List<PMNCProgram> nameList = [];
        //查询语句，查询现有的nc
        var groupsXml = PwoermillObjeck.Instance.PowerMill
            .GetPowerMillParameterXML("extract(folder('NCProgram'), 'name')")
            .GetElementsByTagName("string");

        //通过查询到的list进行找对应的nc对象。
        foreach (XmlNode groupNode in groupsXml)
        {
            nameList.Add(PwoermillObjeck.Instance.Session.NCPrograms.GetByName(groupNode.InnerText));
        }

        PwoermillObjeck.Instance.PowerMill.DialogsOn();
        return nameList;
    }

    /// <summary>
    /// 写入nc信息
    /// </summary>
    public static async Task<bool> WriteNCinfo(int startRow, List<PMNCProgram> ncTempList, int excelPage)
    {
        EXSheet = (Worksheet)ExBook.Sheets[excelPage];
        EXSheet.Activate();

        //写入零件信息、机床信息、时间
        Ex.Cells[2, 2] = PwoermillObjeck.Instance.ZNNumber;
        Ex.Cells[3, 2] = PwoermillObjeck.Instance.ZNNumPatr2;
        Ex.Cells[4, 2] = PwoermillObjeck.Instance.PartName;
        Ex.Cells[2, 11] = PwoermillObjeck.Instance.PartNumber;
        Ex.Cells[3, 11] = DateTime.Now.ToString("D");
        Ex.Cells[4, 12] = EXSheet.Name;
        Ex.Cells[5, 19] = PwoermillObjeck.Instance.MachineName;

        TimeSpan totalTime = TimeSpan.Zero;

        for (int j = 0; j < ncTempList.Count; j++)
        {
            PMNCProgram ncOutput = ncTempList[j];
            List<PMToolpath> tpOutput = ncOutput.Toolpaths;
            string ncName = ncOutput.Name;
            string pmOptz = Path.GetFileName(ncOutput.MachineOptionFileName); //后处理名称
            string ncOutPath = Path.GetDirectoryName(ncOutput.OutputFileName); //输出nc路径
            string ncOutWP = ncOutput.OutputWorkplaneName; //工作平面名称

            //写入nc名称
            startRow += 1;
            Range range1 = Ex.Range["A" + startRow];
            range1.MergeCells = true;
            range1.Font.Name = "微软雅黑";
            range1.Font.Bold = true;
            range1.Font.Size = 14;
            range1.Cells.RowHeight = 25;
            range1.HorizontalAlignment = XlHAlign.xlHAlignCenter;
            range1.VerticalAlignment = XlVAlign.xlVAlignCenter;

            Range range2 = Ex.Range[Ex.Cells[startRow, 2], Ex.Cells[startRow, 3]];
            range2.MergeCells = true;
            range2.Font.ColorIndex = 3; //RED
            range2.Font.Size = 14;

            Range range3 = Ex.Range[Ex.Cells[startRow, 4], Ex.Cells[startRow, 20]];
            range3.MergeCells = true;
            range3.Font.ColorIndex = 3; //RED
            range3.Font.Size = 14;

            range1.Value2 = ncName;
            range2.Value2 = "程序";
            Ex.Cells[startRow, 23] = pmOptz; //后处理

            //写入单条nc中的toolpath 数据
            TimeSpan tpTime = await WriteTPinfo(tpOutput, startRow, ncOutWP);
            totalTime = totalTime.Add(tpTime);
            startRow += tpOutput.Count;

            if (j == ncTempList.Count - 1)
            {
                await Task.WhenAll(
                    Task.Run(() =>
                    {
                        //截图：宏命令内嵌在 ScreenShotMacro 中；写成临时 .mac 后按 PowerMill 的
                        //原生命令执行，行为与手动运行 ScreenShot.ini 一致（执行后立即删除临时文件）
                        var powerMill = PwoermillObjeck.Instance.PowerMill;
                        powerMill.RunMacro(
                            "ACTIVATE Workplane " + Quote + ncOutWP + Quote
                        );
                        ExecuteScreenshotMacro();
                    }),
                    Task.Run(() => SetBlock(0)) //设置毛坯
                );

                Ex.Cells[2, 18] = totalTime.ToString().Split('.')[0]; //工艺卡总时间
                Ex.Cells[5, 2] = ncOutPath; //nc路径
                Ex.Cells[5, 15] = pmOptz; //后处理

                //设置表格边框
                ApplyThinBorders(Ex.Range["A6:T" + startRow]);

                //毛坯对象
                BoundingBox blockBox = PwoermillObjeck.Instance.Session.GetBlockLimits(); //获取当前毛坯的尺寸

                //表格尾部
                startRow += 1;
                Range range6 = Ex.Range[Ex.Cells[startRow, 1], Ex.Cells[startRow, 11]];
                range6.MergeCells = true;
                range6.HorizontalAlignment = XlHAlign.xlHAlignLeft;
                range6.Font.Size = 12;
                range6.Cells.RowHeight = 21;
                range6.Font.ColorIndex = 3;
                range6.Value2 =
                    "模型X、Y、Z方向尺寸: "
                    + Math.Round(blockBox.XSize, 3)
                    + " X "
                    + Math.Round(blockBox.YSize, 3)
                    + " X "
                    + Math.Round(blockBox.ZSize, 3);

                Range range7 = Ex.Range[Ex.Cells[startRow, 18], Ex.Cells[startRow, 20]];
                range7.MergeCells = true;
                range7.HorizontalAlignment = XlHAlign.xlHAlignLeft;
                range7.Font.Size = 12;
                range7.Cells.RowHeight = 21;
                range7.Font.ColorIndex = 3;
                range7.Value2 = "输出坐标:" + ncOutWP;

                startRow += 1;
                Range range8 = Ex.Range[Ex.Cells[startRow, 1], Ex.Cells[startRow + 12, 8]];
                InsertPicture(range8, EXSheet, PwoermillObjeck.Instance.ProjectPath + @"\1.png");
                Range range9 = Ex.Range[Ex.Cells[startRow + 13, 1], Ex.Cells[startRow + 25, 8]];
                InsertPicture(range9, EXSheet, PwoermillObjeck.Instance.ProjectPath + @"\2.png");
                Range range10 = Ex.Range[Ex.Cells[startRow + 1, 9], Ex.Cells[startRow + 19, 20]];
                InsertPicture(range10, EXSheet, PwoermillObjeck.Instance.ProjectPath + @"\3.png");

                startRow += 25;
                EXSheet.PageSetup.PrintArea = "A1:T" + startRow;
            }
        }

        try
        {
            File.Delete(Path.Combine(PwoermillObjeck.Instance.ProjectPath, "1.png"));
            File.Delete(Path.Combine(PwoermillObjeck.Instance.ProjectPath, "2.png"));
            File.Delete(Path.Combine(PwoermillObjeck.Instance.ProjectPath, "3.png"));
        }
        catch (Exception) { }

        return true;
    }

    /// <summary>
    /// 写入tp信息
    /// </summary>
    public static async Task<TimeSpan> WriteTPinfo(
        List<PMToolpath> tpOutPut,
        int startRow,
        string ncOutWP
    )
    {
        TimeSpan totalTime = TimeSpan.Zero;
        Vector ncWPZVector = GetWPZVector(ncOutWP); //nc输出坐标的z朝向

        foreach (var tp in tpOutPut)
        {
            var powerMill = PwoermillObjeck.Instance.PowerMill;

            //变量
            PMTool tool = tp.Tool; //PMToolpath.Tool 每次都会重新向 PowerMill 查询，缓存一次即可
            string tpName = tp.Name;
            int toolNum = tp.ToolNumber;
            string toolName = tool.Name;
            bool tpChecked = IsChecked(tpName);
            string strategyName = TpStrategy(tp);
            double tpTol = tp.Tolerance;
            string speed = "S" + tp.SpindleSpeed;
            string feed = "F" + tp.CuttingFeed;
            string toolDia = "D" + tool.Diameter;
            TimeSpan tpTime = tp.TotalCuttingTime;
            //装刀信息
            string toolHolder = tool.HolderName;
            string overHang = tool.Overhang.ToString();
            string coolant = ToolCool(tool.Coolant);
            string toolR = "0";

            try
            {
                toolR = powerMill
                    .GetPowerMillEntityParameter("tool", toolName, "tipradius")
                    .Trim();
            }
            catch (Exception) { }

            //工作平面及其朝向
            string toolpathWP = tp.WorkplaneName;
            Vector tpWPZVector = tp.ToolZAxisVector;
            powerMill.RunMacro(
                "ACTIVATE Workplane "
                    + Quote
                    + (
                        (toolpathWP != ncOutWP && tpWPZVector != ncWPZVector)
                            ? toolpathWP
                            : ncOutWP
                    )
                    + Quote
            ); //激活工作平面

            //最小z值（官方 PMEntity.BoundingBox 内部同样是 SIZE TOOLPATH，不再手工解析输出）
            BoundingBox toolpathBounds = tp.BoundingBox;
            double toolpathMinZ = 0;
            if (toolpathBounds != null)
                toolpathMinZ = toolpathBounds.MinZ.Value;

            //余量情况
            string useAxialThickness = powerMill
                .GetPowerMillEntityParameter("toolpath", tp.Name, "UseAxialThickness")
                .Trim();
            string radialThickness = powerMill
                .GetPowerMillEntityParameter("toolpath", tp.Name, "Thickness")
                .Trim();
            string axialThickness = powerMill
                .GetPowerMillEntityParameter("toolpath", tp.Name, "AxialThickness")
                .Trim();
            string curveThickness = powerMill
                .GetPowerMillEntityParameter("toolpath", tp.Name, "CurveThickness")
                .Trim();
            //步距和行距
            string stepover = powerMill
                .GetPowerMillEntityParameter("toolpath", tp.Name, "Stepover")
                .Trim();
            string stepdown = powerMill
                .GetPowerMillEntityParameter("toolpath", tp.Name, "Stepdown")
                .Trim();
            //刀路描述
            string tpDescription = "";
            if (tpOutPut.Count == 1) //只有一条刀路时打印刀路描述信息
            {
                tpDescription = powerMill
                    .GetPowerMillEntityParameter("toolpath", tp.Name, "Description")
                    .Trim();
            }

            startRow += 1; //增加行

            //当只有一条刀路时且刀路描述信息不为空时进行输出
            //用于输出刀补信息 镗孔信息等
            if (tpDescription != "")
            {
                Ex.Cells[startRow - 1, 4] = tpDescription;
            }

            if (tpChecked == false) //判断刀路是否做过检查
            {
                Ex.Range[Ex.Cells[startRow, 1], Ex.Cells[startRow, 20]].Interior.ColorIndex = 6;
            }

            Ex.Cells[startRow, 1] = tpName; //写入tp名称
            Ex.Cells[startRow, 2] = "T" + toolNum; //写入刀号
            Ex.Cells[startRow, 3] = strategyName; //写入策略名称

            //刀路的公差
            if (tpTol <= 0.015)
            {
                Ex.Cells[startRow, 6] = "√";
            }
            else if (tpTol < 0.03)
            {
                Ex.Cells[startRow, 5] = "√";
            }
            else if (tpTol >= 0.03)
            {
                Ex.Cells[startRow, 4] = "√";
            }

            //刀具类型写入
            if (toolName.Contains("非刀库"))
            {
                Ex.Cells[startRow, 4] = "非";
            }

            string[] toolname = toolName.Split('-');
            Ex.Cells[startRow, 7] = toolname[^1];
            //刀具直径写入
            if (strategyName.Contains("攻丝"))
            {
                Ex.Cells[startRow, 8] = toolname[^2];
            }
            else
            {
                Ex.Cells[startRow, 8] = toolDia;
            }
            //刀具r角的写入
            Ex.Cells[startRow, 9] = toolR;

            //转速进给
            Ex.Cells[startRow, 10] = speed;
            Ex.Cells[startRow, 11] = feed;

            if (useAxialThickness == "0")
            {
                axialThickness = radialThickness;
            }
            //曲线余量
            switch (strategyName)
            {
                case "曲线区域":
                case "曲线轮廓":
                case "平倒角":
                case "线框轮廓":
                    radialThickness = curveThickness;
                    break;
            }
            Ex.Cells[startRow, 12] = radialThickness;
            Ex.Cells[startRow, 13] = axialThickness;

            Ex.Cells[startRow, 14] =
                Convert.ToDouble(stepover).ToString("0.##")
                + "\\"
                + Convert.ToDouble(stepdown).ToString("0.##");
            Ex.Cells[startRow, 15] = tpTol;
            Ex.Cells[startRow, 16] = Math.Round(toolpathMinZ, 3);
            //时间
            Ex.Cells[startRow, 17] = tpTime.ToString().Split('.')[0];
            //刀柄规格
            Ex.Cells[startRow, 18] = toolHolder;
            //装刀长度
            Ex.Cells[startRow, 19] = overHang;
            //冷却
            Ex.Cells[startRow, 20] = coolant;
            //编程坐标
            Ex.Cells[startRow, 21] = toolpathWP;
            //输出坐标
            Ex.Cells[startRow, 22] = ncOutWP;

            totalTime = totalTime.Add(tpTime);
        } //tp循环

        return totalTime;
    }

    //写入刀具信息的方法 包括excel的写入
    private static async Task<bool> WriteToolPage(int excelPage, List<PMNCProgram> ncList)
    {
        EXSheet = (Worksheet)ExBook.Sheets[excelPage];
        EXSheet.Activate();
        int startRow = 7; //写excel的开始行

        //写入表头信息
        Ex.Cells[2, 2] = PwoermillObjeck.Instance.ZNNumber;
        Ex.Cells[3, 2] = PwoermillObjeck.Instance.ZNNumPatr2;
        Ex.Cells[4, 2] = PwoermillObjeck.Instance.PartName;
        Ex.Cells[5, 2] = PwoermillObjeck.Instance.PartNumber;
        Ex.Cells[5, 8] = PwoermillObjeck.Instance.MachineName;

        //写入刀具信息
        List<string> toolListOut = [];
        foreach (var nc in ncList)
        {
            PwoermillObjeck.Instance.PowerMill.DialogsOff();

            foreach (var tp in nc.Toolpaths)
            {
                string toolName = tp.ToolName;
                //只输出未记录过的非刀库刀具
                if (!toolName.Contains("非刀库") || toolListOut.Contains(toolName))
                    continue;

                ToolpathInfo info = ReadToolpathInfo(tp);
                startRow += 1;
                toolListOut.Add(info.ToolName);

                Ex.Cells[startRow, 2] = "T" + info.ToolNumber;

                //刀路的公差
                if (info.Tolerance <= 0.015)
                {
                    Ex.Cells[startRow, 6] = "√";
                    Ex.Cells[startRow, 5] = null;
                    Ex.Cells[startRow, 4] = null;
                }
                else if (info.Tolerance < 0.03)
                {
                    Ex.Cells[startRow, 5] = "√";
                    Ex.Cells[startRow, 6] = null;
                    Ex.Cells[startRow, 4] = null;
                }
                else
                {
                    Ex.Cells[startRow, 4] = "√";
                    Ex.Cells[startRow, 5] = null;
                    Ex.Cells[startRow, 6] = null;
                }

                string[] toolname = info.ToolName.Split('-');
                Ex.Cells[startRow, 7] = toolname[^1]; //刀具类型
                //刀具直径写入
                if (info.Strategy.Contains("攻丝"))
                {
                    Ex.Cells[startRow, 8] = toolname[^2];
                }
                else
                {
                    Ex.Cells[startRow, 8] = info.ToolDiameter;
                }
                //刀具r角的写入
                Ex.Cells[startRow, 9] = info.ToolRadius;

                Ex.Cells[startRow, 1] = info.Name; //写入tp名称
                Ex.Cells[startRow, 3] = info.Strategy; //写入策略名称
                //刀柄规格
                Ex.Cells[startRow, 10] = info.Holder;
                //装刀长度
                Ex.Cells[startRow, 11] = info.Overhang;
                //冷却
                Ex.Cells[startRow, 12] = info.Coolant;
            }
        }

        //写入表尾
        startRow += 1;
        Range range1 = FormatFooterRange(startRow, 1, 1);
        Range range2 = FormatFooterRange(startRow, 2, 7);
        Range range3 = FormatFooterRange(startRow, 8, 9);
        Range range4 = FormatFooterRange(startRow, 10, 15);

        startRow += 1;
        Range range5 = FormatFooterRange(startRow, 1, 1);
        Range range6 = FormatFooterRange(startRow, 2, 7);
        Range range7 = FormatFooterRange(startRow, 8, 9);
        Range range8 = FormatFooterRange(startRow, 10, 15);

        range1.Value2 = "编程人员：";
        range2.Value2 = "=S1";
        range3.Value2 = "电话号码：";
        range4.Value2 = "=T1";
        range5.Value2 = "审核人员：";
        range7.Value2 = "加工材料：";

        //设置表格边框
        ApplyThinBorders(Ex.Range["A8:O" + startRow]);

        return true;
    }

    //写封面的具体实现 包括excel的写入
    private static void WriteCardCoverPage()
    {
        EXSheet = (Worksheet)ExBook.Sheets[1];
        EXSheet.Activate();
        Ex.Cells[4, 12] = "物料编码：" + PwoermillObjeck.Instance.PartNumber;
        Ex.Cells[4, 4] = "项目名称：" + PwoermillObjeck.Instance.ProjectName;
        Ex.Cells[5, 4] = "零件名称：" + PwoermillObjeck.Instance.ZNNumber + PwoermillObjeck.Instance.PartName;
        EXSheet.PageSetup.PrintArea = "A1:O29";
    }

    //保存文件的方法
    private void SaveExcelFile(string KeyName)
    {
        string newName; //保存文件名称
        int i = 10;
        do
        {
            newName = Path.Combine(SavePath, PwoermillObjeck.Instance.PartName + KeyName + i + ".xlsx");
            i += 10;
        } while (File.Exists(newName)); //如果存在就继续执行

        Ex.DisplayAlerts = false;
        ExBook.SaveAs(newName);
        Marshal.ReleaseComObject(EXSheet);
        Marshal.ReleaseComObject(ExBook);
    }

    /// <summary>
    /// 刀路策略判断
    /// </summary>
    public static string TpStrategy(PMToolpath TP)
    {
        string outStr = TP.Strategy.Trim();
        //开始判断
        outStr = outStr switch
        {
            "corner_clear" => "拐角区域",
            "profile_area_clear" => "轮廓区域",
            "offset_area_clear" => "偏置区域清除",
            "curve_area_clear" => "曲线区域",
            "plunge" => "插铣",
            "curve_profile" => "曲线轮廓",
            "chamfer" => "平倒角",
            "face" => "飞面",
            "offset_3d" => "3D偏置",
            "constantz" => "等高",
            "_corner" => "清角",
            "disc_profile" => "盘轮廓加工",
            "embedded" => "镶嵌曲线",
            "offset_flat" => "偏置平坦面",
            "opti_constz" => "最佳等高",
            "parametric_offset" => "参数偏置",
            "parametric_spiral" => "参数螺旋",
            "pattern" => "参考线",
            "profile" => "轮廓精加工",
            "_proj" => "投影精加工",
            "radial" => "放射精加工",
            "raster" => "平行精加工",
            "raster_flat" => "平行平坦面",
            "raster_area_clear" => "平行区域清除",
            "adaptive_area_clear" => "旋风铣区域清除",
            "rotary" => "旋转精加工",
            "spiral" => "螺旋精加工",
            "inter_constz" => "陡峭和浅滩",
            "surface_machine" => "曲面精加工",
            "wireframe_profile" => "线框轮廓",
            "wireframe_swarf" => "线框Swarf",
            //钻孔需要进行二次判断
            "drill" => DrilStrategy(TP as PMToolpathDrilling),
            _ => "未适配策略",
        };
        return outStr;
    }

    /// <summary>
    /// 刀路策略判断 （钻孔）
    /// </summary>
    public static string DrilStrategy(PMToolpathDrilling dril)
    {
        string outStr = dril.CycleType.ToString();
        outStr = outStr switch
        {
            //"single_peck"
            "SinglePeck" => dril.ToolType == "taper_tipped" ? "孔倒角" : "单个啄孔",
            //"deep_drill"
            "DeepDrill" => "深钻",
            //"tap"
            "Tap" => "攻丝x" + Math.Round(dril.FeedPerTooth.Value, 3),
            //"tap_2"
            "RigidTapping" => "刚性攻丝x" + Math.Round(dril.FeedPerTooth.Value, 3),
            //"break_chip"
            "BreakChip" => "间断切削",
            //"bore_1"  Ream 铰孔
            "Ream" => "铰孔",
            //"bore_2"
            "CounterBore" => "镗孔",
            //"helical"
            "Helical" => "孔螺旋",
            //"profile"
            "Profile" => "孔轮廓",
            //"fine"
            "FineBoring" => "精镗孔",
            // "thread_mill"
            "ThreadMill" => "螺纹铣",
            //"profile_cw" 孔轮廓 逆时针
            "ProfileClockwise" or "TapClockwise" or "ReverseHelical" or "HelicalClockwise" or "ReverseHelicalClockwise" or "Bore" or "ExternalThread" => "不常用钻孔策略",
            _ => "未定义钻孔策略",
        };
        return outStr;
    }

    /// <summary>
    /// 判断刀路的冷却方式
    /// </summary>
    public static string ToolCool(CoolantOptions cool)
    {
        string outStr = cool switch
        {
            CoolantOptions.None => "无",
            CoolantOptions.Standard => "标准",
            CoolantOptions.Flood => "液体",
            CoolantOptions.Mist => "雾状",
            CoolantOptions.Tap => "水冷",
            CoolantOptions.Air => "吹气",
            CoolantOptions.Through => "通过",
            CoolantOptions.Double => "两者",
            _ => "未适配",
        };
        return outStr;
    }

    /// <summary>
    /// 判断刀路是否做了安全检查
    /// </summary>
    public static bool IsChecked(string tpname)
    {
        var powerMill = PwoermillObjeck.Instance.PowerMill;
        return powerMill.GetPowerMillEntityParameter<bool>(
                "toolpath",
                tpname,
                "Verification.CollisionChecked"
            )
            && powerMill.GetPowerMillEntityParameter<bool>(
                "toolpath",
                tpname,
                "Verification.GougeChecked"
            );
    }

    /// <summary>
    /// 设置毛坯
    /// </summary>
    public static void SetBlock(MM blockExpansion)
    {
        string[] strings =
        [
            "EDIT MODEL ALL DESELECT ALL",
            $"EDIT MODEL ALL SELECT ALL",
            "DELETE BLOCK",
            $"EDIT BLOCK RESETLIMIT \"{blockExpansion}\"",
            "EDIT BLOCK LIMITTYPE MODEL",
            "EDIT BLOCK RESET",
            "BLOCK ACCEPT"
        ];
        PwoermillObjeck.Instance.PowerMill.RunMacro(strings);
    }

    /// <summary>
    /// 获取当前workplane 的z轴方向
    /// </summary>
    public static Vector GetWPZVector(string WPName)
    {
        var powerMill = PwoermillObjeck.Instance.PowerMill;
        return new Vector(
            powerMill.GetPowerMillEntityParameter<double>("workplane", WPName, "Zaxis.x"),
            powerMill.GetPowerMillEntityParameter<double>("workplane", WPName, "Zaxis.y"),
            powerMill.GetPowerMillEntityParameter<double>("workplane", WPName, "Zaxis.z")
        );
    }

    /// <summary>
    /// 添加图片的方法
    /// </summary>
    public static void InsertPicture(Range rng, _Worksheet sheet, string PicturePath)
    {
        rng.Select();

        float picLeft = Convert.ToSingle(rng.Left);
        float picTop = Convert.ToSingle(rng.Top);
        float picWidth = Convert.ToSingle(rng.Width);

        void AddPicture(float picHeight)
        {
            sheet.Shapes.AddPicture(
                PicturePath,
                Microsoft.Office.Core.MsoTriState.msoFalse,
                Microsoft.Office.Core.MsoTriState.msoTrue,
                picLeft,
                picTop,
                picWidth,
                picHeight
            );
        }

        try
        {
            Size pngSize = GetJpgSizeByME(PicturePath);
            float aspectRatio = (float)(pngSize.Width / pngSize.Height);
            AddPicture((float)(rng.Width / aspectRatio));
        }
        catch (Exception)
        {
            AddPicture(Convert.ToSingle(rng.Height));
        }
    }

    /// <summary>
    /// 获取图片长宽的方法
    /// </summary>
    public static Size GetJpgSizeByME(string JpgPath)
    {
        var rmd = ImageMetadataReader.ReadMetadata(JpgPath);
        Size jpgSize = new(0, 0);

        foreach (var rd in rmd)
        {
            if (jpgSize.Height > 0 && jpgSize.Width > 0)
                break;

            foreach (var tag in rd.Tags)
            {
                //图片高的标签
                if (tag.Name == "Image Height" && jpgSize.Height == 0)
                {
                    jpgSize.Height = int.Parse(MyRegex().Replace(tag.Description, ""));
                }
                //图片宽的标签
                else if (tag.Name == "Image Width" && jpgSize.Width == 0)
                {
                    jpgSize.Width = int.Parse(MyRegex().Replace(tag.Description, ""));
                }
            }
        }
        return jpgSize;
    }

    [GeneratedRegex(@"[^0-9]+")]
    private static partial Regex MyRegex();

    #endregion

    #region 公共辅助

    /// <summary>
    /// 一条刀路的常用信息，供工艺卡与刀具清单共同使用。
    /// </summary>
    private sealed class ToolpathInfo
    {
        public string Name { get; init; }
        public int ToolNumber { get; init; }
        public string ToolName { get; init; }
        public string Strategy { get; init; }
        public double Tolerance { get; init; }
        public string ToolDiameter { get; init; }
        public string ToolRadius { get; init; }
        public string Holder { get; init; }
        public string Overhang { get; init; }
        public string Coolant { get; init; }
    }

    private static ToolpathInfo ReadToolpathInfo(PMToolpath tp)
    {
        PMTool tool = tp.Tool;
        int toolNumber = tp.ToolNumber;
        string toolName = tool.Name;
        double tolerance = tp.Tolerance;
        string toolDiameter = "D" + tool.Diameter;
        string holder = tool.HolderName;
        string overhang = tool.Overhang.ToString();
        string coolant = ToolCool(tool.Coolant);

        string toolRadius = "0";
        try
        {
            toolRadius = PwoermillObjeck.Instance.PowerMill
                .GetPowerMillEntityParameter("tool", toolName, "tipradius")
                .Trim();
        }
        catch (Exception) { }

        return new ToolpathInfo
        {
            Name = tp.Name,
            ToolNumber = toolNumber,
            ToolName = toolName,
            Strategy = TpStrategy(tp),
            Tolerance = tolerance,
            ToolDiameter = toolDiameter,
            ToolRadius = toolRadius,
            Holder = holder,
            Overhang = overhang,
            Coolant = coolant,
        };
    }

    //先重新获取列表然后进行操作（PowerMill 必须刷新两次，不然会报错）
    private Task RefreshFromPowerMillAsync()
    {
        return Task.Run(() =>
        {
            var powerMill = PwoermillObjeck.Instance.PowerMill;
            powerMill.ActiveProject.Refresh();
            powerMill.ActiveProject.Refresh();
            CreateNCList();
        });
    }

    private static List<PMNCProgram> GetSelectedNCPrograms(ListBox box)
    {
        return box.SelectedItems.Cast<PMNCProgram>().ToList();
    }

    private static string ExcelTemplatePath(string fileName)
    {
        return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ExcelTemp", fileName);
    }

    private static void ApplyThinBorders(Range range)
    {
        Borders border = range.Borders;
        border.LineStyle = XlLineStyle.xlContinuous;
        border.Weight = XlBorderWeight.xlThin;
        // 设置内部边框
        border.Item[XlBordersIndex.xlInsideHorizontal].LineStyle = XlLineStyle.xlContinuous;
        border.Item[XlBordersIndex.xlInsideHorizontal].Weight = XlBorderWeight.xlThin;
        border.Item[XlBordersIndex.xlInsideVertical].LineStyle = XlLineStyle.xlContinuous;
        border.Item[XlBordersIndex.xlInsideVertical].Weight = XlBorderWeight.xlThin;
    }

    private static Range FormatFooterRange(int row, int firstColumn, int lastColumn)
    {
        Range range = Ex.Range[Ex.Cells[row, firstColumn], Ex.Cells[row, lastColumn]];
        range.MergeCells = true;
        range.Font.Name = "微软雅黑";
        range.Font.Bold = true;
        range.Font.Size = 12;
        range.Cells.RowHeight = 20;
        range.HorizontalAlignment = XlHAlign.xlHAlignCenter;
        range.VerticalAlignment = XlVAlign.xlVAlignCenter;
        return range;
    }

    //显示一条消息；新消息会替换上一条，默认 3 秒后自动隐藏，也可指定时长
    // API 的 RunMacro(...) 是逐行 DoCommand，含 $变量 / IF 块 / YES 应答的截图宏执行不完整。
    // 用 API 的 PMMacro.RunComplete()：它把内部命令行作为一整段宏执行（API 内部临时 .mac，
    // 执行完就删除；程序不再依赖外部的 ScreenShot.ini）。
    private static void ExecuteScreenshotMacro()
    {
        var powerMill = PwoermillObjeck.Instance.PowerMill;
        var macro = powerMill.LoadMacro(ScreenShotMacro.Commands);
        macro.RunComplete();

        if (!WaitForScreenshotFiles())
        {
            throw new FileNotFoundException(
                "PowerMill 未生成截图文件：" + PwoermillObjeck.Instance.ProjectPath
            );
        }
    }

    //KEEP BITMAP 正常是同步完成的；这里留一点余量，等三张截图文件真正落盘后再继续。
    private static bool WaitForScreenshotFiles()
    {
        string projectPath = PwoermillObjeck.Instance.ProjectPath;
        for (int i = 0; i < 50; i++)
        {
            if (
                File.Exists(Path.Combine(projectPath, "1.png"))
                && File.Exists(Path.Combine(projectPath, "2.png"))
                && File.Exists(Path.Combine(projectPath, "3.png"))
            )
                return true;

            Thread.Sleep(100);
        }
        return false;
    }

    private void ShowMessage(string message, TimeSpan? duration = null)
    {
        MyMessageQueue.Clear();
        MyMessageQueue.Enqueue(message, null, null, null, false, true, duration);
    }

    #endregion
}
