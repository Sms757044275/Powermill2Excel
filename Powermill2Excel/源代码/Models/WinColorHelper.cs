using System;
using System.Windows;
using System.Windows.Media;

namespace Powermill2Excel.Models;

public class WinColorHelper
{
    public static WinColorHelper Instance { get; } = new();

    private static readonly Brush FallbackBrush = new SolidColorBrush(Color.FromRgb(187, 187, 187));

    private WinColorHelper() { }

    //获取当前win的主题色
    public Brush Brush { get; set; }

    public void GetBrush()
    {
        try
        {
            Color color = SystemParameters.WindowGlassColor;

            //颜色偏灰偏暗时（例如强调色获取失败）使用统一的灰色，否则使用系统主题色。
            bool isDarkNeutral =
                color.R - color.G <= 20
                && color.R - color.B <= 20
                && color.R + color.G + color.B <= 150;

            Brush = isDarkNeutral ? FallbackBrush : SystemParameters.WindowGlassBrush;
        }
        catch (Exception)
        {
            Brush = FallbackBrush;
        }
    }
}
