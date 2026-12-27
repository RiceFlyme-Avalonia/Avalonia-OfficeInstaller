using System.Text;

namespace OfficeInstaller.Core;

/// <summary>
/// 生成 ODT <c>config.xml</c>，复刻 AU3 <c>_OFFICEBUILDCONFIG</c>：
/// 产品/语言/位宽/通道 + 组件排除（未点亮的排除）+ 卸载旧 MSI + 默认保存格式 + 显示级别。
/// </summary>
public static class ConfigBuilder
{
    /// <summary>
    /// 构建安装配置 XML。
    /// </summary>
    /// <param name="officePid">Office Product ID（空表示不装 Office）。</param>
    /// <param name="visioPid">Visio Product ID（空表示不装 Visio）。</param>
    /// <param name="edition">64 / 32 位。</param>
    /// <param name="langCode">语言码（zh-cn / zh-tw / en-us）。</param>
    /// <param name="includeApps">选中的 Office 组件 ID（不含 Visio）；其余从 AALL 排除。</param>
    public static string Build(string officePid, string visioPid, string edition, string langCode, IReadOnlyCollection<string> includeApps)
    {
        string channel = OfficeCatalog.Channel(officePid, visioPid);
        var inc = new HashSet<string>(includeApps, StringComparer.OrdinalIgnoreCase);

        var sb = new StringBuilder();
        sb.AppendLine("<Configuration ID=\"70853cee-9c91-4d45-83e1-b2bd0b5890f6\">");
        sb.AppendLine($"  <Add OfficeClientEdition=\"{edition}\" Channel=\"{channel}\">");

        if (!string.IsNullOrEmpty(officePid))
        {
            sb.AppendLine($"    <Product ID=\"{officePid}\">");
            sb.AppendLine($"      <Language ID=\"{langCode}\" />");
            sb.AppendLine();
            foreach (var app in OfficeCatalog.AllExcludeApps)
            {
                if (!inc.Contains(app))
                    sb.AppendLine($"      <ExcludeApp ID=\"{app}\" />");
            }
            sb.AppendLine("    </Product>");
        }

        if (!string.IsNullOrEmpty(visioPid))
        {
            sb.AppendLine($"    <Product ID=\"{visioPid}\">");
            sb.AppendLine($"      <Language ID=\"{langCode}\" />");
            sb.AppendLine();
            // Visio 产品内附属组件（Groove/Lync/...）按基准全部排除
            foreach (var app in OfficeCatalog.AllExcludeApps)
                sb.AppendLine($"      <ExcludeApp ID=\"{app}\" />");
            sb.AppendLine("    </Product>");
        }

        sb.AppendLine("  </Add>");
        sb.AppendLine("  <Property Name=\"SharedComputerLicensing\" Value=\"0\" />");
        sb.AppendLine("  <Property Name=\"FORCEAPPSHUTDOWN\" Value=\"TRUE\" />");
        sb.AppendLine("  <Property Name=\"DeviceBasedLicensing\" Value=\"0\" />");
        sb.AppendLine("  <Property Name=\"SCLCacheOverride\" Value=\"0\" />");
        sb.AppendLine("  <Updates Enabled=\"TRUE\" />");
        sb.AppendLine("  <RemoveMSI />");
        sb.AppendLine("  <AppSettings>");
        sb.AppendLine("    <User Key=\"software\\microsoft\\office\\16.0\\excel\\options\" Name=\"defaultformat\" Value=\"51\" Type=\"REG_DWORD\" App=\"excel16\" Id=\"L_SaveExcelfilesas\" />");
        sb.AppendLine("    <User Key=\"software\\microsoft\\office\\16.0\\powerpoint\\options\" Name=\"defaultformat\" Value=\"27\" Type=\"REG_DWORD\" App=\"ppt16\" Id=\"L_SavePowerPointfilesas\" />");
        sb.AppendLine("    <User Key=\"software\\microsoft\\office\\16.0\\word\\options\" Name=\"defaultformat\" Value=\"\" Type=\"REG_SZ\" App=\"word16\" Id=\"L_SaveWordfilesas\" />");
        sb.AppendLine("  </AppSettings>");
        sb.AppendLine("  <Display Level=\"Full\" AcceptEULA=\"TRUE\" />");
        sb.AppendLine("</Configuration>");
        return sb.ToString();
    }
}
