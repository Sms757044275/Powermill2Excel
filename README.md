<div align="center">

# PowerMill2Excel

**面向 Autodesk PowerMill 的刀路检查与工艺卡 Excel 导出工具**

[![.NET](https://img.shields.io/badge/.NET-11.0-512BD4?logo=dotnet&logoColor=white)](https://dotnet.microsoft.com/)
[![Platform](https://img.shields.io/badge/platform-Windows%20x64-0078D4?logo=windows&logoColor=white)](https://www.microsoft.com/windows)
[![WPF](https://img.shields.io/badge/UI-WPF-6A4C93)](https://learn.microsoft.com/dotnet/desktop/wpf/)
[![License](https://img.shields.io/badge/license-MIT-2EA44F)](LICENSE.txt)

[项目简介](#项目简介) · [功能一览](#功能一览) · [快速开始](#快速开始) · [使用说明](#使用说明) · [项目结构](#项目结构)

</div>

---

## 项目简介

**PowerMill2Excel** 是一款用 C# / WPF 开发的 **Autodesk PowerMill** 编程辅助软件，主要用于 **刀路检查** 和 **工艺卡 Excel 输出**。

它把 PM 编程流程中常见的重复操作集中到一个桌面工具里：连接当前 PowerMill 项目、检查刀路、整理非刀库刀具，再按 NC 顺序输出工艺卡、程序卡、刀具清单和封面。

![PowerMill2Excel 使用说明总览](ReadMe-美化版-总览.png)

## 功能一览

| 页面 | 主要能力 |
| --- | --- |
| **主页** | 双击 Logo 连接 PowerMill；读取当前项目基础信息和项目路径 |
| **刀路检查** | 过滤刀路、批量重命名、非刀库刀号排序、设置安全高度、批量安全检查 |
| **Excel 导出** | 一键生成工艺卡；程序卡、非刀库清单、工艺卡封面；NC 选择与输出路径 |
| **关于** | 软件信息、版本与使用说明入口 |

### 主页

- 双击 Logo 连接 PowerMill。若当前已有打开的项目，会显示项目信息；若 PowerMill 尚未启动，软件会自动打开。
- 项目目录命名不规范时会提示报错，命名规则见 [使用说明](ReadMe-美化版-预览.pdf)。
- 显示图号、零件名称、加工设备、物料编码和项目路径；单击项目路径可打开对应目录。

### 刀路检查

- **过滤刀具列表**：刀路名称中包含“无用”“注”关键字时会被过滤。
- **批量重命名**：可设置是否加首字母、末尾是否补 0。
- **非刀库刀号排序**：按固定刀库的最大刀号递增，自动指定刀号、修改刀具名称，并移动到“非刀库”文件夹。
- **设置安全高度**：批量设置刀路的安全高度。
- **安全检查**：过切、碰撞、刀号重复和钻孔策略检查；过切/碰撞结果与夹持间隙、刀柄间隙有关。

### Excel 导出

- **一键生成工艺卡**：按 NC 名称分序后，依次导出全部工艺卡。
- **单项导出**：分别生成程序卡、非刀库清单和工艺卡封面。
- 支持选择 NC；也可以直接双击左侧 NC，自动勾选同序的 NC。
- 工艺卡中可显示装夹方式、单条刀路描述、装夹/分中信息，并自动标出未做安全检查的刀路行。

## 快速开始

### 运行环境

- Windows 10 / 11 x64
- [.NET 11 SDK](https://dotnet.microsoft.com/download)（构建）
- Autodesk PowerMill（含有效授权）
- Microsoft Excel 桌面版（COM 导出）
- 推荐使用 `x64` 平台配置

### 构建

```powershell
git clone https://github.com/Sms757044275/Powermill2Excel.git
cd Powermill2Excel
dotnet restore .\Powermill2Excel\Powermill2Excel.csproj
dotnet build .\Powermill2Excel\Powermill2Excel.csproj -c Release -p:Platform=x64
```

也可以直接用 Visual Studio 打开 `Powermill2Excel.sln`，选择 `Release | x64` 构建并运行。

### 第一次使用

1. 打开 PowerMill，并打开一个已保存到磁盘的 PM 项目。
2. 运行 PowerMill2Excel，在主页 **双击 Logo** 连接 PowerMill。
3. 在“刀路检查”页进行过滤、重命名、刀号排序或批量安全检查。
4. 在“Excel 导出”页勾选需要导出的 NC，生成工艺卡或单项 Excel 文件。

> [!IMPORTANT]
> 使用前请先检查文档路径、刀具命名和 NC 命名是否符合规范，否则可能出现排序错误、刀具信息缺失或工艺卡顺序混乱。

## 使用说明

这里有一份随项目维护的 **13 页软件使用说明**，包含每个页面、按钮和注意事项的截图说明：

- [使用说明 · PDF 预览](ReadMe-美化版-预览.pdf)
- [使用说明 · PPT 源文件](ReadMe-美化版.pptx)
- [使用说明 · 全页总览](ReadMe-美化版-总览.png)
- [刀库示例.ptf](刀库示例.ptf)

### 命名规范速览

文档目录：

```text
E:\CAM-Work
└─ 年份（如 2018 / 2019 …）
   └─ 项目名称
      └─ 零件编号 + 零件名称 + 物料编码
         ├─ 2D
         ├─ 3D
         ├─ joblistreport
         └─ PM
```

- 刀具示例：`T1-D63R0.8-开粗（阿纳尔/钢）`、`T-非刀库-D6-尖角倒角刀`
- NC 示例：`H909101A01` = `H`（姓名代号）+ `9`（年份末位）+ `0910`（月日）+ `1`（当日第几个零件）+ `A`（装夹代码）+ `01`（顺序）

完整规则、全部示例及注意事项请查阅使用说明第 10–12 页。

## 项目结构

```text
Powermill2Excel/
├─ Powermill2Excel.sln
├─ Powermill2Excel/                  WPF 项目
│  ├─ App.xaml / App.xaml.cs
│  ├─ Views/                         XAML 页面
│  ├─ ViewModels/                    页面逻辑（主页 / 刀路检查 / Excel 导出）
│  ├─ Models/                        项目对象、屏幕截图宏、视图辅助
│  ├─ ICO/                           图标与 Logo
│  └─ Powermill2Excel.csproj
├─ ReadMe-美化版.pptx                 使用说明 PPT
├─ ReadMe-美化版-预览.pdf             使用说明 PDF 预览
├─ ReadMe-美化版-总览.png             13 页缩略总览
├─ 刀库示例.ptf                       刀具命名示例
├─ 优化报告.md                        代码优化记录
└─ LICENSE.txt                       MIT License
```

## 技术栈

- **.NET 11 / C# / WPF**
- **Prism 9**（DryIoc）
- **MaterialDesignThemes / MaterialDesignInXamlToolkit**
- **Autodesk PowerShapeAndPowerMillAPI** 及 `Autodesk.WPFControls.ProductControls.PowerMILL`
- **Microsoft.Office.Interop.Excel**（Excel 导出）
- **MetadataExtractor**（读取截图尺寸）

特别感谢 [Autodesk PowerShapeAndPowerMillAPI](https://github.com/Autodesk/PowerShapeAndPowerMillAPI)、[MaterialDesignInXamlToolkit](https://github.com/MaterialDesignInXAML/MaterialDesignInXamlToolkit)、[Prism](https://github.com/PrismLibrary/Prism) 以及阿里巴巴矢量图库 iconfont。

## License

本项目采用 [MIT License](LICENSE.txt)。

> 本项目仅供个人学习与交流使用，请勿用于商业用途。Autodesk PowerMill、Microsoft Excel 等第三方软件的使用需遵守各自的许可协议，并确保拥有相应授权。
