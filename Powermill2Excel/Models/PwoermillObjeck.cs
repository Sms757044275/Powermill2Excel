using Autodesk.ProductInterface.PowerMILL;

namespace Powermill2Excel.Models;

/// <summary>
/// PowerMill 连接和当前项目信息的共享状态（单例）。
/// </summary>
public class PwoermillObjeck
{
    public static PwoermillObjeck Instance { get; } = new();

    private PwoermillObjeck() { }

    //pm连接实例
    public PMAutomation PowerMill { get; set; }

    //当前pm中的项目实例
    public PMProject Session { get; set; }

    //项目路径
    public string ProjectPath { get; set; }
    //PM项目名称
    public string PMProjectName { get; set; }
    //项目名称
    public string ProjectName { get; set; }
    //zn代码
    public string ZNNumber { get; set; }
    //zn代码的第二段
    public string ZNNumPatr2 { get; set; }
    //零件名称
    public string PartName { get; set; }
    //物料代码
    public string PartNumber { get; set; }
    //机台名称
    public string MachineName { get; set; }

    /// <summary>是否已经连接到 PowerMill 并且打开了已保存的项目。</summary>
    public bool IsConnected => PowerMill != null && Session?.Directory != null;
}
