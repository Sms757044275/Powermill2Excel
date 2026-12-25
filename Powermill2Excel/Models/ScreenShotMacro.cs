using System;
using System.Linq;

namespace Powermill2Excel.Models;

/// <summary>
/// 工艺卡截图用的 PowerMill 宏。
/// 宏命令原先保存在 Cache/ScreenShot.ini 中，现在内嵌到程序里，
/// 通过一次 <c>PMAutomation.RunMacro(string)</c> 调用执行，运行时不再依赖外部宏文件。
/// </summary>
internal static class ScreenShotMacro
{
    // 内嵌的宏命令（与原 ScreenShot.ini 相同，216 行）。
    // 注意：PMAutomation.RunMacro(...) 会把数组逐行 DoCommand，含 $变量 / IF 块 / YES 应答的
    // 截图宏必须以“一整段文件宏”的方式执行。API 为这种情况提供了 PMMacro.RunComplete()：
    // 它会把这里的行写入 API 自己管理的临时 .mac，执行 MACRO 命令后立刻删除。
    public static string[] Commands { get; } = LoadCommands();

    private static string[] LoadCommands()
    {
        return MacroText
            .Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries)
            .Select(line => line.Trim())
            .Where(line => line.Length > 0 && !line.StartsWith("//"))
            .ToArray();
    }

    private const string MacroText = """
        DIALOGS MESSAGE Off
        DIALOGS ERROR Off
        GRAPHICS LOCK
        EDIT COLOUR UPDATEFORM
        EDIT COLOUR COLOUREDITOR
        EDIT COLOUR ModelShading 1.00000 1.00000 1.00000
        EDIT COLOUR UPDATEFORM
        EDIT COLOUR COLOUREDITOR
        EDIT COLOUR ViewBGTop 0.98824 0.98824 0.98824
        EDIT COLOUR UPDATEFORM
        EDIT COLOUR COLOUREDITOR
        EDIT COLOUR ViewBGBottom 1.00000 1.00000 1.00000
        UNDRAW Setup ALL
        UNDRAW PATTERN ALL
        UNDRAW WORKPLANE ALL
        UNDRAW STOCKMODEL ALL
        UNDRAW FEATURESET ALL
        UNDRAW BOUNDARY ALL
        UNDRAW TOOLPATH ALL
        UNDRAW NCPROGRAM ALL
        UNDRAW TOOL ALL
        UNDRAW BLOCK
        UNDRAW TRANSFORM
        UNDRAW AXES
        VIEW MODEL ; SHADE NORMAL
        VIEW MODEL ; WIREFRAME OFF
        EDIT MODEL ALL SELECT ALL
        EDIT BLOCK ALL LOCK
        EDIT BLOCK ALL UNLOCK
        DELETE BLOCK
        EDIT BLOCK COORDINATE WORKPLANE
        EDIT BLOCK TOLERANCE '0.01'
        EDIT BLOCK RESETLIMIT '0'
        EDIT BLOCK LIMITTYPE MODEL
        EDIT PAR powermill.Options.Block.UseReferenceModel 0
        UNDRAW BLOCK
        EDIT BLOCKTYPE BOX
        EDIT BLOCK RESET
        EDIT MODEL ALL DESELECT ALL
        string $path=project_pathname(0)
        string $path1=replace($path,"/","\") + "\1.png"
        string $path2=replace($path,"/","\") + "\2.png"
        string $path3=replace($path,"/","\") + "\3.png"
        real $KK=0
        real $X = $Block.limits.Xmax+$Block.limits.Xmax*0.3+25
        real $Y = $Block.limits.Ymax+$Block.limits.Ymax*0.3+25
        real $Z = $Block.limits.Zmax+$Block.limits.Zmax*0.3+25
        IF $X < 0 {
        $X=-$X
        }
        IF $Y < 0 {
        $Y=-$Y
        }
        IF $Z < 0 {
        $Z=-$Z
        }
        real $A = ($X - $Block.limits.Xmax) * 0.45
        real $AA = -($X - $Block.limits.Xmax) * 0.45
        real $B = ($X - $Block.limits.Xmax) * 0.5 * 0.2
        real $BB = -($X - $Block.limits.Xmax) * 0.5 * 0.2
        real $C = 2 * ($X - $Block.limits.Xmax) * 0.5 * 0.2
        real $CC = -2 * ($X - $Block.limits.Xmax) * 0.5 * 0.2
        IF $X >= $Z AND $X >= $Y {
        $KK=$X*0.06
        }
        IF $Y >= $X AND $Y >= $Z {
        $KK=$Y*0.06
        }
        IF $Z >= $X AND $Z >= $Y {
        $KK=$Z*0.06
        }
        IF $X < 2 * $KK {
        $X=$X+2*$KK
        }
        IF $Y < 2 * $KK {
        $Y=$Y+2*$KK
        }
        IF $Z < 2 * $KK {
        $Z=$Z+2*$KK
        }
        real $XX = $X + 0.6 * $A
        real $YY = $Y + 0.6 * $A
        real $ZZ = $Z + 0.6 * $A
        real $XB=$B*1.5
        real $XBB=$BB*1.5
        real $XC=$C*1.5
        real $XCC=-$C*1.5
        real $YC=$C*1.5*0.8
        real $YC1=$C*1.5*0.5
        real $YC2=$C*0.5
        real $YC3=-$C*1.5*0.5
        real $YC4=-$C*0.5
        real $YC5=$C*0.2
        IF Entity_exists('PATTERN',"WPxyz") {
        DELETE PATTERN "WPxyz"
        }
        EDIT COLOUR PatternActive 1.00000 0.00000 0.00000
        EDIT MODEL ALL TRANSLUCENCY "0"
        DELETE SCALE
        VIEW MODEL ; SHADE BOUNDARY_THICKNESS
        VIEW MODEL ; WIREFRAME OFF
        DRAW Workplane ;
        UNDRAW BLOCK
        FORM COLOUR
        EDIT COLOUR UPDATEFORM
        EDIT COLOUR COLOUREDITOR
        EDIT COLOUR ModelShading 1.00000 1.00000 1.00000
        EDIT COLOUR UPDATEFORM
        EDIT COLOUR COLOUREDITOR
        EDIT COLOUR ViewBGTop 1.00000 1.00000 1.00000
        EDIT COLOUR UPDATEFORM
        EDIT COLOUR COLOUREDITOR
        EDIT COLOUR ViewBGBottom 1.00000 1.00000 1.00000
        EDIT COLOUR WorkplaneText 0.00000 0.00000 0.00000
        COLOUR CLOSE
        UNDRAW Workplane ;
        ROTATE TRANSFORM TOP
        CREATE PATTERN "WPxyz"  DEBUG
        EDIT PATTERN ; CURVEEDITOR NOGUI START
        CURVEEDITOR MODE CIRCLE
        CURVEEDITOR CIRCLE RADIUS $YC5
        MODE COORDINPUT COORDINATES 0 0 0
        CURVEEDITOR MODE LINE_MULTI
        MODE COORDINPUT COORDTYPE RELATIVE
        MODE COORDINPUT COORDINATES 0 0 0
        MODE COORDINPUT COORDINATES $XX 0 0
        MODE COORDINPUT COORDINATES  $AA  $B $B
        MODE COORDINPUT COORDINATES 0 $CC 0
        MODE COORDINPUT COORDINATES $A $B $BB
        MODE COORDINPUT COORDINATES $AA $BB $BB
        MODE COORDINPUT COORDINATES 0 $C 0
        MODE COORDINPUT COORDINATES $A $BB $B
        MODE COORDINPUT COORDINATES $AA $BB $BB
        MODE COORDINPUT COORDINATES 0 0 $C
        MODE COORDINPUT COORDINATES 0 $C 0
        MODE COORDINPUT COORDINATES 0 0 $CC
        CURVEEDITOR MODE DEFAULT
        CURVEEDITOR MODE LINE_SINGLE
        MODE COORDINPUT COORDTYPE RELATIVE
        MODE COORDINPUT COORDINATES $XX $XB $B
        MODE COORDINPUT COORDINATES $C $XCC $CC
        MODE COORDINPUT COORDINATES $XX $XBB $BB
        MODE COORDINPUT COORDINATES $C $XC $C
        CURVEEDITOR MODE DEFAULT
        CURVEEDITOR MODE LINE_MULTI
        MODE COORDINPUT COORDTYPE RELATIVE
        MODE COORDINPUT COORDINATES 0 0 0
        MODE COORDINPUT COORDINATES  0 $YY 0
        MODE COORDINPUT COORDINATES    $B $AA $B
        MODE COORDINPUT COORDINATES $CC 0  0
        MODE COORDINPUT COORDINATES  $B $A $BB
        MODE COORDINPUT COORDINATES  $BB $AA $BB
        MODE COORDINPUT COORDINATES $C 0  0
        MODE COORDINPUT COORDINATES $BB $A  $B
        MODE COORDINPUT COORDINATES  $BB $AA $BB
        MODE COORDINPUT COORDINATES 0 0 $C
        MODE COORDINPUT COORDINATES  $C 0 0
        MODE COORDINPUT COORDINATES 0 0 $CC
        CURVEEDITOR MODE DEFAULT
        CURVEEDITOR MODE LINE_MULTI
        MODE COORDINPUT COORDTYPE RELATIVE
        MODE COORDINPUT COORDINATES $YC $YY 0
        MODE COORDINPUT COORDINATES 0 $YC 0
        MODE COORDINPUT COORDINATES $YC2 $YC1 0
        MODE COORDINPUT COORDINATES $YC4 $YC3 0.01
        MODE COORDINPUT COORDINATES $YC4 $YC1 -0.01
        CURVEEDITOR MODE DEFAULT
        CURVEEDITOR MODE LINE_MULTI
        MODE COORDINPUT COORDTYPE RELATIVE
        MODE COORDINPUT COORDINATES 0 0 0
        MODE COORDINPUT COORDINATES 0 0 $ZZ
        MODE COORDINPUT COORDINATES   $B $B $AA
        MODE COORDINPUT COORDINATES 0 $CC 0
        MODE COORDINPUT COORDINATES   $BB $B $A
        MODE COORDINPUT COORDINATES  $BB $BB $AA
        MODE COORDINPUT COORDINATES 0 $C 0
        MODE COORDINPUT COORDINATES  $B $BB $A
        MODE COORDINPUT COORDINATES  $BB $BB $AA
        MODE COORDINPUT COORDINATES $C 0 0
        MODE COORDINPUT COORDINATES 0 $C 0
        MODE COORDINPUT COORDINATES $CC 0 0
        CURVEEDITOR MODE DEFAULT
        CURVEEDITOR MODE LINE_MULTI
        MODE COORDINPUT COORDTYPE RELATIVE
        MODE COORDINPUT COORDINATES $XC 0 $ZZ
        MODE COORDINPUT COORDINATES $CC 0 0
        MODE COORDINPUT COORDINATES $C 0 $XC
        MODE COORDINPUT COORDINATES $CC 0 0
        CURVEEDITOR MODE DEFAULT
        CURVEEDITOR FINISH ACCEPT
        YES
        EDIT MODEL ALL TRANSLUCENCY "100"
        ROTATE TRANSFORM FRONT
        DELETE SCALE
        DELETE FILE $path1
        KEEP BITMAP $path1
        YES
        EDIT MODEL ALL TRANSLUCENCY "0"
        ROTATE TRANSFORM TOP
        DELETE SCALE
        DELETE FILE $path2
        KEEP BITMAP $path2
        YES
        ROTATE TRANSFORM ISO2
        DELETE FILE $path3
        KEEP BITMAP $path3
        YES
        EDIT COLOUR PatternActive RESET
        EDIT COLOUR RESETFULL
        YES
        VIEW MODEL ; SHADE NORMAL
        YES
        DEACTIVATE Pattern
        DIALOGS MESSAGE ON
        DIALOGS ERROR ON
        GRAPHICS UNLOCK
        """;
}
