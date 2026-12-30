namespace OfficeInstaller.Core;

/// <summary>
/// Office/Visio 版本 → ODT Product ID、通道、语言码的静态映射，
/// 复刻 AU3 <c>uOffice.au3</c> 的 Switch 口径；组件清单与可见性规则同基准。
/// </summary>
public static class OfficeCatalog
{
    // ---- Office 版本下拉 ----
    public const string NoInstall = "不安装";
    public static readonly string[] OfficeVersions =
        { "2019专业增强版", "2021专业增强版", "2024专业增强版", "365企业应用版", NoInstall };

    // ---- Visio 版本下拉 ----
    public static readonly string[] VisioVersions =
        { NoInstall, "2019专业版", "2021专业版", "2024专业版", "计划2" };

    // ---- 语言下拉 ----
    public static readonly string[] Languages = { "中文简体", "中文繁体", "英文" };

    /// <summary>config.xml 可排除的全量组件候选。</summary>
    public static readonly string[] AllExcludeApps =
    {
        "Word", "Excel", "PowerPoint", "Access", "Groove", "Lync", "M365Companion",
        "OneDrive", "OneNote", "Outlook", "OutlookForWindows", "Publisher", "Teams"
    };

    /// <summary>固定组件卡片顺序（含 Visio），与 AU3 $AFIXED 对齐。</summary>
    public static readonly string[] FixedApps =
    {
        "Word", "Excel", "PowerPoint", "Outlook", "OneNote", "Access",
        "Publisher", "OneDrive", "Teams", "OutlookForWindows", "Visio"
    };

    /// <summary>默认点亮的组件（与 AU3 初始化一致）。</summary>
    public static readonly HashSet<string> DefaultSelected =
        new() { "Word", "Excel", "PowerPoint" };

    /// <summary>Office 版本 → Product ID。</summary>
    public static string OfficePid(string version) => version switch
    {
        "2019专业增强版" => "ProPlus2019Volume",
        "2021专业增强版" => "ProPlus2021Volume",
        "2024专业增强版" => "ProPlus2024Volume",
        "365企业应用版" => "O365ProPlusRetail",
        _ => ""
    };

    /// <summary>Visio 版本 → Product ID。</summary>
    public static string VisioPid(string version) => version switch
    {
        "2019专业版" => "VisioPro2019Volume",
        "2021专业版" => "VisioPro2021Volume",
        "2024专业版" => "VisioPro2024Volume",
        "计划2" => "VisioPlan2Retail",
        _ => ""
    };

    /// <summary>语言显示名 → ODT Language ID。</summary>
    public static string LangCode(string language) => language switch
    {
        "中文繁体" => "zh-tw",
        "英文" => "en-us",
        _ => "zh-cn"
    };

    /// <summary>Product ID → 部署通道；零售/365 走 Current。</summary>
    public static string Channel(string officePid, string visioPid)
    {
        if (!string.IsNullOrEmpty(officePid))
            return officePid switch
            {
                "ProPlus2019Volume" => "PerpetualVL2019",
                "ProPlus2021Volume" => "PerpetualVL2021",
                "ProPlus2024Volume" => "PerpetualVL2024",
                _ => "Current"
            };
        return visioPid switch
        {
            "VisioPro2019Volume" => "PerpetualVL2019",
            "VisioPro2021Volume" => "PerpetualVL2021",
            "VisioPro2024Volume" => "PerpetualVL2024",
            _ => "Current"
        };
    }

    /// <summary>卡片显示名（OutlookForWindows 显示“新 Outlook”）。</summary>
    public static string DisplayName(string id) => id == "OutlookForWindows" ? "新 Outlook" : id;

    /// <summary>图标资源名（小写）；新 Outlook 复用 outlook 图标。</summary>
    public static string IconName(string id) =>
        id == "OutlookForWindows" ? "outlook" : id.ToLowerInvariant();

    /// <summary>
    /// 某组件在当前 Office/Visio 版本下是否可见。
    /// Teams 仅 2021/2024/365；新 Outlook 仅 365；Visio 随 Visio 版本；其余随 Office 版本。
    /// </summary>
    public static bool IsVisible(string id, string officeVersion, string visioVersion)
    {
        bool showOffice = officeVersion != NoInstall;
        bool showTeams = officeVersion is "2021专业增强版" or "2024专业增强版" or "365企业应用版";
        bool showOutlookFw = officeVersion == "365企业应用版";

        return id switch
        {
            "Teams" => showOffice && showTeams,
            "OutlookForWindows" => showOffice && showOutlookFw,
            "Visio" => visioVersion != NoInstall,
            _ => showOffice
        };
    }

    /// <summary>是否属于 365 / 计划2（激活走 Ohook 而非 KMS）。</summary>
    public static bool IsRetail365(string officeVersion, string visioVersion) =>
        officeVersion == "365企业应用版" || visioVersion == "计划2";

    /// <summary>
    /// 仅提供 64 位的 Product ID 集合。
    /// 经微软官方核实：Office LTSC 2024 / Visio LTSC 2024 仍同时提供 32/64 位，
    /// 因此当前工程支持的版本均不在此集合；若将来某年度版/独立产品取消 32 位，把其 PID 加入即可自动联动禁用 32 位。
    /// </summary>
    private static readonly HashSet<string> X64OnlyPids = new(StringComparer.OrdinalIgnoreCase)
    {
        // 预留：例如未来仅 64 位的新版本 PID。
    };

    /// <summary>所选 Office/Visio 中是否存在“仅 64 位”产品；Visio 选“不安装”视为存在 32 位（不限制）。</summary>
    public static bool IsX64OnlyVersion(string officeVersion, string visioVersion)
    {
        string officePid = OfficePid(officeVersion);
        string visioPid = VisioPid(visioVersion);
        return (!string.IsNullOrEmpty(officePid) && X64OnlyPids.Contains(officePid))
            || (!string.IsNullOrEmpty(visioPid) && X64OnlyPids.Contains(visioPid));
    }

    /// <summary>
    /// 组件 ID → 实际可执行文件名（不含 .exe，大写比较）。
    /// 注意 Word/PowerPoint/Access/Publisher 的 exe 名与组件 ID 不同，直接用 ID 会匹配不到开始菜单快捷方式。
    /// </summary>
    public static string ExeBaseName(string appId) => appId switch
    {
        "Word" => "WINWORD",
        "Excel" => "EXCEL",
        "PowerPoint" => "POWERPNT",
        "Outlook" => "OUTLOOK",
        "Access" => "MSACCESS",
        "Publisher" => "MSPUB",
        "OneNote" => "ONENOTE",
        "Visio" => "VISIO",
        _ => appId.ToUpperInvariant()
    };

    /// <summary>按系统区域（对齐 PowerShell Get-WinSystemLocale 口径）推测默认语言显示名；无法判断时回退简体中文。</summary>
    public static string DetectSystemLanguage()
    {
        string? sys = null, ui = null;
        try { sys = System.Globalization.CultureInfo.CurrentCulture.Name; } catch { /* 忽略 */ }
        try { ui = System.Globalization.CultureInfo.InstalledUICulture.Name; } catch { /* 忽略 */ }

        foreach (var name in new[] { sys, ui })
        {
            if (string.IsNullOrWhiteSpace(name)) continue;
            if (name.StartsWith("zh-TW", StringComparison.OrdinalIgnoreCase) ||
                name.Contains("Hant", StringComparison.OrdinalIgnoreCase))
                return "中文繁体";
            if (name.StartsWith("en", StringComparison.OrdinalIgnoreCase))
                return "英文";
        }
        return "中文简体";
    }
}
