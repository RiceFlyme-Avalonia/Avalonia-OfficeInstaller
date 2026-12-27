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
}
