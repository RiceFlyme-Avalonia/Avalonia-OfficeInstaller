# Avalonia-OfficeInstaller Office 在线安装

基于 **Avalonia UI 12 + .NET 10（C#）** 的 Office / Visio 在线部署工具，基于微软 **ODT（Office Deployment Tool）** 生成配置并在线下载安装，支持组件选择、位宽与语言、快捷方式以及激活模式选项。

> 当前版本：**v1.0.2**　|　目标框架：`net10.0-windows`　|　平台：Windows 10/11 x64

## 功能特性

- **Office / Visio 部署**：选择 Office 版本、Visio 版本、架构（32/64 位）与界面语言，生成 ODT 配置并在线安装。
- **组件选择**：默认勾选 Word、Excel、PowerPoint 三个组件（发布版默认配置一致）；另支持 Outlook、OneNote、Access、Publisher、Teams、Visio 等，未选组件不安装。选中项使用高对比背景并带勾选标记，组件图标保持原样。
- **旧版智能处理**：检测到已安装的是 **365 订阅版**或 **2019 及以上年度版**等现代即点即用（C2R）产品时——
  - 已装版本与目标版本**不同**：调用 `setup.exe` 按产品 ID 精确卸载旧产品后再安装；
  - 版本**相同**：直接执行就地升级 / 修复，不卸载；
  - 切换 32/64 位等架构冲突时，按提示先卸载全部现有 C2R 产品（同机 C2R 架构必须一致）。
- **位宽自适应**：最新年度版等仅提供 64 位的产品，会在所选 Office / Visio 中存在任一“仅 64 位”产品时自动切换并锁定为 64 位、禁用 32 位勾选；当所选产品均支持 32 位时恢复可选；未安装的产品按“支持 32 位”处理。同时遵循本机已装 C2R 的架构约束。
- **安装选项**：是否创建桌面快捷方式、更新通道、安装后清理等。
- **激活模式**：提供多种激活方式选项（含合规的许可证 / 激活脚本调用），具体以你拥有的授权与当地法律法规为准。
- **确认弹窗**：安装前以居中弹窗汇总“将要执行的操作”，标题、正文、快捷方式说明等使用不同文字属性分层展示；在高 DPI 缩放下布局完整、不截断，按钮不再重叠。
- **自适应布局**：窗口高度默认完整显示全部内容；在高 DPI / 缩放等环境导致显示不完整时，内容区自动出现纵向滚动条，底部操作按钮保持固定。
- **图标与界面**：使用对应 Office 组件图标，选中项高亮并带勾选标记；自适应高 DPI。
- **单实例唤醒**：重复启动时激活已有窗口。
- **PE 兼容降级**：无 PowerShell 环境下相关脚本调用自动降级并给出提示。

## 技术栈

- .NET 10（`net10.0-windows`）、C#、Avalonia UI 12.1.x
- Microsoft Office Deployment Tool（`setup.exe` / `configuration.xml`）
- PowerShell（可选精简版 `pwsh-min` 兜底）
- 单文件自包含发布（`PublishSingleFile` + 压缩 + IL 裁剪）

## 环境要求

- Windows 10/11；在线下载安装需要网络。
- 需具备管理员权限；安装前建议保存工作，并确认旧版 Office 的卸载 / 升级方案。
- 开发构建需安装 [.NET 10 SDK](https://dotnet.microsoft.com/download)。

## 构建

```powershell
dotnet restore
dotnet build -c Release
```

```powershell
dotnet publish -c Release -r win-x64 --self-contained true `
  -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true `
  -p:PublishTrimmed=true -o publish
```

或使用工程内的 `发布.ps1`：

```powershell
pwsh .\发布.ps1 -Publish -Version 1.0.2
pwsh .\发布.ps1 -Compress
```

## 目录结构

```
Avalonia-OfficeInstaller/
├─ Assets/
│  └─ icon/       # Word/Excel/PPT/Visio 等组件图标
├─ Core/          # ODT 配置生成、下载与安装、旧版检测/卸载决策、激活、PwshHost、设置等
├─ Views/         # 主窗口、确认弹窗等 AXAML
├─ App.axaml(.cs)
├─ Program.cs
├─ app.manifest
├─ OfficeInstaller.csproj
├─ settings.json  # 出厂默认配置（默认 Word/Excel/PowerPoint）
├─ ci/            # GitHub Actions 构建打包脚本
└─ .github/workflows/
```

## 配置与数据

- `settings.json`：版本、架构、语言、组件勾选、快捷方式与激活模式等默认选项；出厂默认 `SelectedApps` 为 `Word`、`Excel`、`PowerPoint`。
- ODT 配置与下载的安装文件通常生成在程序工作目录，可在安装完成后清理。

## 免责声明

- 本项目仅供学习与技术交流，按“现状”提供。
- Microsoft Office / Visio 为微软公司产品，版权与许可归微软所有；请使用你合法拥有的许可证进行部署与激活，严禁用于盗版、破解或侵权用途。
- 在线安装、卸载与激活会修改系统，操作前请保存工作并确认配置；因网络、授权或误操作造成的问题由使用者承担。

<!-- SCREENSHOTS:START -->
## 界面预览

![Office 组件与安装选项](docs/screenshots/01-main.png)

<!-- SCREENSHOTS:END -->

## 许可

本项目基于 [MIT License](LICENSE) 开源，版权所有 © 2026 RiceFlyme。

> 第三方组件（如 Avalonia 等 NuGet 依赖）遵循其各自许可证，具体以各依赖包内的 LICENSE 为准。
