using Microsoft.Win32;

namespace OfficeInstaller.Core;

/// <summary>本机已安装的一个 Click-to-Run 产品（ProductReleaseIds 中的一项）。</summary>
public sealed class InstalledProduct
{
    /// <summary>ODT Product ID，如 O365ProPlusRetail / ProPlus2024Volume / VisioPro2024Volume。</summary>
    public string ProductId { get; init; } = "";

    /// <summary>产品家族：Office / Visio / Project / Other。</summary>
    public string Family { get; init; } = "Other";

    /// <summary>世代：365 / 2019 / 2021 / 2024 / 2016 / 空（未知）。</summary>
    public string Generation { get; init; } = "";

    /// <summary>是否属于“365 订阅或 2019 及以上年度版”等可智能卸载/升级的现代 C2R 产品。</summary>
    public bool ModernManaged { get; init; }

    /// <summary>中文展示名。</summary>
    public string DisplayName { get; init; } = "";
}

/// <summary>本机 Click-to-Run Office 安装信息（注册表只读检测）。</summary>
public sealed class InstalledOfficeInfo
{
    /// <summary>是否读到有效的 ProductReleaseIds。</summary>
    public bool Found;

    /// <summary>平台架构：x64 / x86 / 空。</summary>
    public string Platform = "";

    /// <summary>版本号（VersionToReport），如 16.0.20625.20254。</summary>
    public string Version = "";

    /// <summary>更新通道（UpdateChannel，可能是 CDN URL 或 GUID）。</summary>
    public string UpdateChannel = "";

    /// <summary>客户端语言（ClientCulture），如 zh-cn。</summary>
    public string ClientCulture = "";

    /// <summary>已安装的 C2R 产品列表。</summary>
    public List<InstalledProduct> Products = new();
}

/// <summary>安装前的卸载/升级决策，UI 确认摘要与服务层执行共用同一结果，避免两处口径不一致。</summary>
public sealed class InstallPlan
{
    /// <summary>是否强制 <c>setup /uninstall All</c>（用户勾选强制全卸，或切换位宽必须全卸）。</summary>
    public bool ForceRemoveAll;

    /// <summary>架构一致但版本不同、需按 Product ID 精确卸载的旧产品。</summary>
    public List<string> RemoveProductIds = new();

    /// <summary>与目标 Product ID 相同、将就地升级/修复的产品。</summary>
    public List<string> UpgradeProductIds = new();

    /// <summary>本次保留不动的已装产品（如目标选“不安装”的 Visio、无法识别的产品）。</summary>
    public List<string> KeepProductIds = new();

    /// <summary>给用户的逐行中文说明。</summary>
    public List<string> Messages = new();

    /// <summary>拼接为确认弹窗中的“旧版处理”多行文本。</summary>
    public string Summary => string.Join("\r\n", Messages);
}

/// <summary>
/// 检测本机 Click-to-Run Office/Visio，并按“365/2019+ 已装版本与目标是否相同”生成卸载或升级计划。
/// 仅读取注册表，不执行任何卸载/安装。
/// </summary>
public static class OfficeDetection
{
    /// <summary>可智能管理的现代 C2R 产品：365 订阅 + 2019/2021/2024 年度批量版（含 Visio/Project）。</summary>
    private static readonly HashSet<string> ModernPids = new(StringComparer.OrdinalIgnoreCase)
    {
        "O365ProPlusRetail", "O365BusinessRetail", "O365HomePremRetail", "O365SmallBusPremRetail",
        "ProPlus2019Volume", "Standard2019Volume",
        "ProPlus2021Volume", "Standard2021Volume",
        "ProPlus2024Volume", "Standard2024Volume",
        "VisioPro2019Volume", "VisioStd2019Volume",
        "VisioPro2021Volume", "VisioStd2021Volume",
        "VisioPro2024Volume", "VisioStd2024Volume",
        "VisioPlan1Retail", "VisioPlan2Retail",
        "ProjectPro2019Volume", "ProjectStd2019Volume",
        "ProjectPro2021Volume", "ProjectStd2021Volume",
        "ProjectPro2024Volume", "ProjectStd2024Volume"
    };

    /// <summary>从 64 位与 32 位（WOW6432Node）两个注册表视图读取 ClickToRun 配置并合并产品列表。</summary>
    public static InstalledOfficeInfo Detect()
    {
        var info = new InstalledOfficeInfo();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
        {
            try
            {
                using var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view);
                using var sub = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration");
                if (sub == null) continue;

                if (sub.GetValue("ProductReleaseIds") is string ids && !string.IsNullOrWhiteSpace(ids))
                {
                    info.Found = true;
                    foreach (var raw in ids.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                    {
                        if (seen.Add(raw))
                            info.Products.Add(ParseProduct(raw));
                    }
                }

                if (string.IsNullOrWhiteSpace(info.Platform) && sub.GetValue("Platform") is string plat)
                    info.Platform = plat.Trim();
                if (string.IsNullOrWhiteSpace(info.Version) && sub.GetValue("VersionToReport") is string ver)
                    info.Version = ver.Trim();
                if (string.IsNullOrWhiteSpace(info.UpdateChannel) && sub.GetValue("UpdateChannel") is string ch)
                    info.UpdateChannel = ch.Trim();
                if (string.IsNullOrWhiteSpace(info.ClientCulture) && sub.GetValue("ClientCulture") is string cul)
                    info.ClientCulture = cul.Trim();
            }
            catch { /* 该注册表视图不可读则跳过 */ }
        }

        return info;
    }

    /// <summary>解析单个 Product ID 的家族、世代与展示名。</summary>
    public static InstalledProduct ParseProduct(string pid)
    {
        string family = "Other";
        if (pid.StartsWith("Visio", StringComparison.OrdinalIgnoreCase)) family = "Visio";
        else if (pid.StartsWith("Project", StringComparison.OrdinalIgnoreCase) ||
                 pid.StartsWith("Prj", StringComparison.OrdinalIgnoreCase)) family = "Project";
        else if (pid.StartsWith("O365", StringComparison.OrdinalIgnoreCase) ||
                 pid.StartsWith("ProPlus", StringComparison.OrdinalIgnoreCase) ||
                 pid.StartsWith("Standard", StringComparison.OrdinalIgnoreCase) ||
                 pid.StartsWith("Home", StringComparison.OrdinalIgnoreCase) ||
                 pid.StartsWith("Business", StringComparison.OrdinalIgnoreCase)) family = "Office";

        return new InstalledProduct
        {
            ProductId = pid,
            Family = family,
            Generation = GenerationOf(pid),
            ModernManaged = ModernPids.Contains(pid),
            DisplayName = DisplayName(pid, family, GenerationOf(pid))
        };
    }

    /// <summary>从 Product ID 提取世代：2024/2021/2019/2016，或 365 订阅。</summary>
    public static string GenerationOf(string pid)
    {
        if (pid.Contains("2024", StringComparison.OrdinalIgnoreCase)) return "2024";
        if (pid.Contains("2021", StringComparison.OrdinalIgnoreCase)) return "2021";
        if (pid.Contains("2019", StringComparison.OrdinalIgnoreCase)) return "2019";
        if (pid.Contains("2016", StringComparison.OrdinalIgnoreCase)) return "2016";
        if (pid.StartsWith("O365", StringComparison.OrdinalIgnoreCase) ||
            pid.StartsWith("VisioPlan", StringComparison.OrdinalIgnoreCase)) return "365";
        return "";
    }

    /// <summary>Product ID → 中文展示名（未知 ID 回退显示原值）。</summary>
    public static string DisplayName(string pid, string family, string generation)
    {
        if (pid.Equals("O365ProPlusRetail", StringComparison.OrdinalIgnoreCase))
            return "Microsoft 365 企业应用版";
        if (pid.StartsWith("O365", StringComparison.OrdinalIgnoreCase))
            return "Microsoft 365 应用（" + pid + "）";
        if (pid.StartsWith("VisioPro", StringComparison.OrdinalIgnoreCase))
            return generation == "365" ? "Visio 计划版" : "Visio LTSC 专业版 " + generation;
        if (pid.StartsWith("VisioStd", StringComparison.OrdinalIgnoreCase))
            return generation == "365" ? "Visio 标准版" : "Visio LTSC 标准版 " + generation;
        if (pid.StartsWith("VisioPlan", StringComparison.OrdinalIgnoreCase))
            return "Visio 计划版（订阅）";
        if (pid.StartsWith("ProjectPro", StringComparison.OrdinalIgnoreCase))
            return "Project LTSC 专业版 " + generation;
        if (pid.StartsWith("ProjectStd", StringComparison.OrdinalIgnoreCase))
            return "Project LTSC 标准版 " + generation;
        if (pid.StartsWith("ProPlus", StringComparison.OrdinalIgnoreCase))
            return "Office LTSC 专业增强版 " + generation;
        if (pid.StartsWith("Standard", StringComparison.OrdinalIgnoreCase))
            return "Office LTSC 标准版 " + generation;
        return pid;
    }

    /// <summary>
    /// 依据当前配置与本机已装信息生成安装前计划：
    /// 1) 勾选强制全卸 → All；
    /// 2) 已装架构与目标不一致 → 必须 All（C2R 同机同架构）；
    /// 3) 架构一致：同 Product ID 升级，同家族不同 PID 精确卸载，目标未选家族的产品保留。
    /// </summary>
    public static InstallPlan BuildPlan(OfficeConfig cfg, InstalledOfficeInfo? info)
    {
        var plan = new InstallPlan();
        string targetOfficePid = OfficeCatalog.OfficePid(cfg.OfficeVersion);
        string targetVisioPid = OfficeCatalog.VisioPid(cfg.VisioVersion);
        string targetArch = string.Equals(cfg.Arch, "32", StringComparison.OrdinalIgnoreCase) ? "x86" : "x64";

        // 1) 用户显式强制全卸，最高优先，不再做版本比对。
        if (cfg.UninstallFirst)
        {
            plan.ForceRemoveAll = true;
            plan.Messages.Add("已勾选“强制卸载所有旧版 Office”：安装前将调用 setup.exe /uninstall 移除本机全部 Office/Visio/Project 产品，再安装所选版本。");
            return plan;
        }

        if (info is null || !info.Found || info.Products.Count == 0)
        {
            plan.Messages.Add("未检测到即点即用（Click-to-Run）版 Office，将直接全新安装；旧的 MSI 版（2016 及更早）会由配置中的 RemoveMSI 自动清理。");
            return plan;
        }

        string NameOf(string id) =>
            info.Products.FirstOrDefault(p => p.ProductId.Equals(id, StringComparison.OrdinalIgnoreCase))?.DisplayName ?? id;

        // 2) 架构冲突：C2R 同机必须同架构，切换位宽的唯一办法是先卸载全部 C2R 产品。
        if (!string.IsNullOrWhiteSpace(info.Platform) &&
            !string.Equals(info.Platform, targetArch, StringComparison.OrdinalIgnoreCase))
        {
            plan.ForceRemoveAll = true;
            string oldArch = info.Platform.Equals("x86", StringComparison.OrdinalIgnoreCase) ? "32 位" : "64 位";
            string newArch = targetArch == "x86" ? "32 位" : "64 位";
            plan.Messages.Add($"检测到本机已安装 {oldArch} Office/Visio（{string.Join("、", info.Products.Select(p => p.DisplayName))}），本次选择的是 {newArch}。");
            plan.Messages.Add("即点即用（Click-to-Run）要求同一台电脑上所有 Office/Visio 产品架构一致，切换 32/64 位必须先卸载全部现有产品。");
            plan.Messages.Add($"将先调用 setup.exe 卸载全部现有 Office/Visio，再以 {newArch} 安装；若想保留旧版，请取消并选择与已装一致的位宽。");
            return plan;
        }

        var targetPids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!string.IsNullOrEmpty(targetOfficePid)) targetPids.Add(targetOfficePid);
        if (!string.IsNullOrEmpty(targetVisioPid)) targetPids.Add(targetVisioPid);

        // 3) 架构一致：逐个已装产品比对。
        foreach (var p in info.Products)
        {
            if (!p.ModernManaged)
            {
                plan.KeepProductIds.Add(p.ProductId);
                continue;
            }

            if (targetPids.Contains(p.ProductId))
            {
                plan.UpgradeProductIds.Add(p.ProductId);
                continue;
            }

            // 同一家族且本次明确选择了该家族的新版本：版本不同，精确卸载旧产品。
            bool familyTargeted =
                (p.Family == "Office" && !string.IsNullOrEmpty(targetOfficePid)) ||
                (p.Family == "Visio" && !string.IsNullOrEmpty(targetVisioPid));

            if (familyTargeted)
                plan.RemoveProductIds.Add(p.ProductId);
            else
                plan.KeepProductIds.Add(p.ProductId);
        }

        if (plan.RemoveProductIds.Count > 0)
        {
            plan.Messages.Add("检测到已安装版本与所选版本不同，将先调用 setup.exe 卸载：" +
                string.Join("、", plan.RemoveProductIds.Select(NameOf)) + "，然后安装所选版本。");
        }

        if (plan.UpgradeProductIds.Count > 0)
        {
            plan.Messages.Add("检测到相同版本产品（" +
                string.Join("、", plan.UpgradeProductIds.Select(NameOf)) +
                "），将直接执行升级/修复安装，不卸载。");
        }

        if (plan.KeepProductIds.Count > 0)
        {
            plan.Messages.Add("以下产品本次保留不动：" +
                string.Join("、", plan.KeepProductIds.Select(NameOf)) +
                "；若安装时提示版本/通道冲突，可勾选“安装前强制卸载所有旧版 Office”后重试。");
        }

        if (plan.Messages.Count == 0)
            plan.Messages.Add("将直接安装所选版本。");

        return plan;
    }
}
