using System;
using System.IO;
using System.Text.Json;

namespace Powermill2Excel.Models;

/// <summary>
/// 刀路检查页的界面设置缓存（Cache/Cache.json）。
/// 启动时读取一次；页面失去焦点时保存。
/// </summary>
public class TPCheckviewInfo
{
    private static readonly string CachePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Cache", "Cache.json");

    public static TPCheckviewInfo Instance { get; } = Load();

    private static TPCheckviewInfo Load()
    {
        try
        {
            if (!File.Exists(CachePath))
                return new TPCheckviewInfo();

            return JsonSerializer.Deserialize<TPCheckviewInfo>(File.ReadAllText(CachePath)) ?? new TPCheckviewInfo();
        }
        catch (Exception)
        {
            // 缓存损坏或无法读取时使用默认设置，不能因此阻止程序启动。
            return new TPCheckviewInfo();
        }
    }

    // System.Text.Json 需要公开的无参构造函数进行反序列化。
    public TPCheckviewInfo() { }

    public bool FilterSwitch { get; set; } = true;
    public bool PrefixCheckbox { get; set; } = false;
    public bool PostfixCheckbox { get; set; } = true;
    public string TPNamePreviewTextBox { get; set; } = "6xx0";
    public bool SafeZSwitch { get; set; } = true;
    public double SafeZTextBox { get; set; } = 30;
    public bool OverCuttingCheckbox { get; set; } = true;
    public bool ToolCrashCheckbox { get; set; } = true;
    public bool ToolnumAndDrillCheckbox { get; set; } = true;
    public double ClearanceShankTextBox { get; set; } = 5;
    public double ClearanceHolderTextBox { get; set; } = 5;

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(CachePath) ?? ".");
            File.WriteAllText(CachePath, JsonSerializer.Serialize(this));
        }
        catch (Exception)
        {
            // 缓存写入失败不影响当前操作。
        }
    }
}
