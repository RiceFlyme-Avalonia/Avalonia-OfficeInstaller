using System.Diagnostics;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace OfficeInstaller.Core;

/// <summary>
/// ODT 在线安装主流程，复刻 AU3 <c>_OFFICEWORKERMAIN</c>：
/// 下载 setup.exe → 关闭 Office 进程 → 卸载旧版 → 生成 config.xml → /configure 安装并轮询进度 →
/// 校验安装 → 可选桌面快捷方式 → 可选 MAS 激活。进度/状态经回调回填 UI。
/// </summary>
public class OfficeInstallService
{
    private const string OdtUrl = "https://officecdn.microsoft.com/pr/wsus/setup.exe";

    private static readonly string[] KillProcesses =
    {
        "OfficeClickToRun.exe", "OfficeC2RClient.exe", "winword.exe", "excel.exe",
        "powerpnt.exe", "outlook.exe", "msaccess.exe", "mspub.exe", "onenote.exe",
        "visio.exe", "lync.exe", "groove.exe", "teams.exe", "msosync.exe",
        "splwow64.exe", "winproj.exe", "msoffice.exe"
    };

    private readonly Action<double, string> _report;
    private readonly Action<string> _log;

    public OfficeInstallService(Action<double, string> report, Action<string> log)
    {
        _report = report;
        _log = log;
    }

    /// <summary>临时部署目录：%TEMP%\OfficeSetup。</summary>
    private static string SetupDir => Path.Combine(Path.GetTempPath(), "OfficeSetup");

    /// <summary>检测本机是否已安装 Office（WINWORD.EXE 两路径 + 注册表 ProductReleaseIds）。</summary>
    public static bool HasOffice()
    {
        string pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        string pfX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        if (File.Exists(Path.Combine(pf, "Microsoft Office", "root", "Office16", "WINWORD.EXE"))) return true;
        if (File.Exists(Path.Combine(pfX86, "Microsoft Office", "root", "Office16", "WINWORD.EXE"))) return true;

        foreach (var root in new[] { Registry.LocalMachine, RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64) })
        {
            try
            {
                using var sub = root.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration");
                if (sub?.GetValue("ProductReleaseIds") is string ids && !string.IsNullOrWhiteSpace(ids))
                    return true;
            }
            catch { /* 注册表不可读则跳过 */ }
        }
        return false;
    }

    /// <summary>执行在线安装全流程。<paramref name="plan"/> 为安装前由 OfficeDetection 生成的卸载/升级决策。返回 true=安装成功。</summary>
    public async Task<bool> InstallAsync(OfficeConfig cfg, InstallPlan plan, CancellationToken ct)
    {
        Directory.CreateDirectory(SetupDir);
        string setup = Path.Combine(SetupDir, "setup.exe");

        // 1) 下载部署工具
        _log("当前任务：正在下载 Office 部署工具…");
        if (!File.Exists(setup))
        {
            try
            {
                using var http = new HttpClient();
                http.Timeout = TimeSpan.FromMinutes(10);
                var bytes = await http.GetByteArrayAsync(OdtUrl, ct);
                File.WriteAllBytes(setup, bytes);
            }
            catch (Exception ex)
            {
                _log($"Office 部署工具下载失败：{ex.Message}，请检查网络后重试。");
                return false;
            }
        }
        if (!File.Exists(setup))
        {
            _log("Office 部署工具下载失败，请检查网络后重试。");
            return false;
        }
        _report(10, "部署工具已就绪");

        // 2) 关闭 Office 进程
        CloseOfficeProcesses();

        // 3) 按安装前决策执行卸载：强制全卸 / 精确卸载版本不同的旧产品；相同版本则直接升级。
        if (plan.ForceRemoveAll)
        {
            _log("当前任务：正在卸载所有旧版 Office/Visio（setup /uninstall All）…");
            bool uninstallOk = await UninstallAll(setup, SetupDir, ct);
            if (!uninstallOk)
            {
                _log("旧版卸载未成功（setup.exe 返回非 0），已中止安装；请重启电脑后重试，或先在“控制面板-程序和功能”卸载 Office/Visio。");
                return false;
            }
            Thread.Sleep(2000);
        }
        else if (plan.RemoveProductIds.Count > 0)
        {
            _log("当前任务：正在卸载版本不同的旧产品：" + string.Join("、", plan.RemoveProductIds) + " …");
            bool uninstallOk = await UninstallProducts(setup, SetupDir, plan.RemoveProductIds, ct);
            if (!uninstallOk)
            {
                _log("旧产品卸载未成功（setup.exe 返回非 0），已中止安装；请重启电脑后重试，或勾选“安装前强制卸载所有旧版 Office”。");
                return false;
            }
            Thread.Sleep(2000);
        }
        else
        {
            _log("未发现需要卸载的冲突版本，直接安装/升级。");
        }
        _report(18, "安装准备完成");

        // 4) 生成安装配置
        _log("当前任务：正在生成安装配置…");
        string officePid = OfficeCatalog.OfficePid(cfg.OfficeVersion);
        string visioPid = OfficeCatalog.VisioPid(cfg.VisioVersion);
        string langCode = OfficeCatalog.LangCode(cfg.Language);
        var include = cfg.SelectedApps.Where(a => !string.Equals(a, "Visio", StringComparison.OrdinalIgnoreCase)).ToList();

        string xml = ConfigBuilder.Build(officePid, visioPid, cfg.Arch, langCode, include);
        string configXml = Path.Combine(SetupDir, "config.xml");
        File.WriteAllText(configXml, xml, new UTF8Encoding(false));
        _report(20, "安装配置已生成");

        // 5) 执行安装并轮询进度（以 setup.exe 退出码为准）
        _log("当前任务：正在安装 Office…");
        var (installed, exitCode) = await ConfigureAndWait(setup, configXml, ct);

        if (!installed)
        {
            string tail = ExtractLogTail();
            _log($"安装未成功（setup.exe 退出码 {exitCode}：{ExplainExitCode(exitCode)}）。日志：{SetupDir}\\SetupExe*.log");
            if (!string.IsNullOrWhiteSpace(tail)) _log("日志末尾：" + tail);
            return false;
        }

        _report(95, "安装完成");

        // 6) 可选桌面快捷方式
        if (cfg.CreateShortcut)
        {
            _log("当前任务：正在创建桌面快捷方式…");
            var shortcutApps = include.ToList();
            if (!string.IsNullOrEmpty(visioPid)) shortcutApps.Add("Visio");
            CreateShortcuts(shortcutApps);
        }

        // 7) 可选激活
        if (cfg.ActivateMode > 0)
        {
            _log("当前任务：正在激活…");
            bool b365 = OfficeCatalog.IsRetail365(cfg.OfficeVersion, cfg.VisioVersion);
            MasActivator.Run(cfg.ActivateMode, b365, _log);
        }

        _report(100, "全部完成");
        _log("当前任务：全部完成");
        return true;
    }

    /// <summary>关闭 Office 相关进程。</summary>
    private void CloseOfficeProcesses()
    {
        foreach (var name in KillProcesses)
        {
            try
            {
                foreach (var p in Process.GetProcessesByName(Path.GetFileNameWithoutExtension(name)))
                    p.Kill();
            }
            catch { /* 进程不存在或已退出则忽略 */ }
        }
        Thread.Sleep(800);
    }

    /// <summary>卸载本机全部旧版 Office（uninstall.xml + All）。返回 setup.exe 退出码是否为 0。</summary>
    private async Task<bool> UninstallAll(string setup, string dir, CancellationToken ct)
    {
        string uninstallXml = Path.Combine(dir, "uninstall.xml");
        string xml = "<Configuration>\r\n  <Remove>\r\n    <All/>\r\n  </Remove>\r\n</Configuration>";
        File.WriteAllText(uninstallXml, xml, new UTF8Encoding(false));
        int? code = await RunSetup(setup, $"/uninstall \"{uninstallXml}\"", dir, ct);
        Thread.Sleep(1000);
        return code == 0;
    }

    /// <summary>按 Product ID 精确卸载指定的 C2R 产品（uninstall-products.xml + 多个 Product）。返回退出码是否为 0。</summary>
    private async Task<bool> UninstallProducts(string setup, string dir, IReadOnlyList<string> productIds, CancellationToken ct)
    {
        string uninstallXml = Path.Combine(dir, "uninstall-products.xml");
        var sb = new StringBuilder();
        sb.AppendLine("<Configuration>");
        sb.AppendLine("  <Remove>");
        foreach (var pid in productIds)
            sb.AppendLine($"    <Product ID=\"{pid}\" />");
        sb.AppendLine("  </Remove>");
        sb.AppendLine("</Configuration>");
        File.WriteAllText(uninstallXml, sb.ToString(), new UTF8Encoding(false));
        int? code = await RunSetup(setup, $"/uninstall \"{uninstallXml}\"", dir, ct);
        Thread.Sleep(1000);
        return code == 0;
    }

    /// <summary>
    /// /configure 安装：启动 setup.exe 后不阻塞，循环轮询最新 SetupExe 日志的 Progress 百分比直到进程退出；
    /// 以退出码判定成败（0 成功）。取消仅停止 UI 等待，不强制结束已提权的安装进程（避免中途强杀损坏 Office）。
    /// </summary>
    private async Task<(bool Ok, int ExitCode)> ConfigureAndWait(string setup, string configXml, CancellationToken ct)
    {
        var psi = new ProcessStartInfo
        {
            FileName = setup,
            Arguments = $"/configure \"{configXml}\"",
            WorkingDirectory = SetupDir,
            UseShellExecute = true,
            Verb = "runas",
        };

        Process? p;
        try
        {
            p = Process.Start(psi);
        }
        catch (System.ComponentModel.Win32Exception ex) when (ex.NativeErrorCode == 1223)
        {
            _log("已取消管理员授权（UAC），安装未开始。");
            return (false, -1223);
        }
        if (p == null) return (false, -1);

        int last = -1;
        try
        {
            while (!p.HasExited)
            {
                ct.ThrowIfCancellationRequested();

                int progress = ReadLatestProgress();
                if (progress >= 0 && progress != last)
                {
                    last = progress;
                    int capped = Math.Min(progress, 95);
                    _report(20 + capped * 0.75, $"正在安装… {progress}%");
                }
                else if (progress < 0)
                {
                    _report(20, "正在初始化安装环境…");
                }

                await Task.Delay(500, ct);
            }
        }
        catch (OperationCanceledException)
        {
            // 不 Kill：ODT 安装中途强杀可能导致 Office 损坏；进程仍可能在后台继续。
            _log("已停止等待安装进度；Office 部署进程可能仍在后台继续，请勿强制结束，完成后可在开始菜单查看。");
            throw;
        }

        await p.WaitForExitAsync(CancellationToken.None);
        int code = p.ExitCode;

        int finalProgress = ReadLatestProgress();
        if (finalProgress >= 0)
            _report(Math.Min(95, 20 + Math.Min(finalProgress, 95) * 0.75), $"安装进度 {finalProgress}%");

        return (code == 0, code);
    }

    /// <summary>常见 ODT/MSI 退出码中文说明；未知码返回通用提示。</summary>
    private static string ExplainExitCode(int code) => code switch
    {
        0 => "成功",
        1602 => "用户取消了安装",
        1603 => "安装过程中发生致命错误（常见于版本/通道冲突、权限不足、磁盘空间不足或网络中断）",
        1618 => "另一个安装正在进行，请稍后重试或重启电脑",
        1625 => "安装被系统策略阻止（可能是组策略或安全软件拦截）",
        30088 => "网络下载失败或安装源不可用，请检查网络后重试",
        30183 => "无法连接到 Office 下载服务器，请检查网络/代理后重试",
        _ => "请查看 SetupExe 日志获取详细原因"
    };

    /// <summary>读取最新 SetupExe 日志末尾含错误/失败关键字的若干行，供失败提示使用。</summary>
    private string ExtractLogTail(int maxLines = 3)
    {
        string latest = LatestLogFile();
        if (string.IsNullOrEmpty(latest)) return "";
        try
        {
            var lines = File.ReadAllLines(latest, Encoding.UTF8);
            var hits = lines
                .Where(l => Regex.IsMatch(l, "(?i)error|failed|failure|错误|失败"))
                .Select(l => l.Trim())
                .Where(l => l.Length > 0)
                .TakeLast(maxLines)
                .ToList();
            if (hits.Count > 0) return string.Join(" | ", hits);

            var tail = lines.Skip(Math.Max(0, lines.Length - 3)).Select(l => l.Trim()).Where(l => l.Length > 0);
            return string.Join(" | ", tail);
        }
        catch { return ""; }
    }

    /// <summary>以提权子进程运行 setup.exe 并等待退出，返回退出码（启动失败返回 null）。</summary>
    private async Task<int?> RunSetup(string setup, string arguments, string workingDir, CancellationToken ct)
    {
        var psi = new ProcessStartInfo
        {
            FileName = setup,
            Arguments = arguments,
            WorkingDirectory = workingDir,
            UseShellExecute = true,
            Verb = "runas",
            CreateNoWindow = true,
        };
        using var p = Process.Start(psi);
        if (p == null) return null;
        await p.WaitForExitAsync(ct);
        return p.ExitCode;
    }

    /// <summary>读取最新 SetupExe*.log 的最后一个 Progress: N%。</summary>
    private int ReadLatestProgress()
    {
        string latest = LatestLogFile();
        if (string.IsNullOrEmpty(latest)) return -1;
        try
        {
            string data = File.ReadAllText(latest, Encoding.UTF8);
            var matches = Regex.Matches(data, "Progress: (\\d+)%");
            if (matches.Count == 0) return -1;
            return int.Parse(matches[^1].Groups[1].Value);
        }
        catch { return -1; }
    }

    /// <summary>取目录下最新修改的 SetupExe*.log。</summary>
    private string LatestLogFile()
    {
        try
        {
            return Directory.GetFiles(SetupDir, "SetupExe*.log")
                .OrderByDescending(f => File.GetLastWriteTime(f))
                .FirstOrDefault() ?? "";
        }
        catch { return ""; }
    }

    /// <summary>扫描开始菜单快捷方式，为选中组件在桌面创建同名快捷方式。</summary>
    private void CreateShortcuts(List<string> shortcutApps)
    {
        // 组件 ID 先映射为真实 exe 基名（Word→WINWORD、PowerPoint→POWERPNT、Access→MSACCESS、Publisher→MSPUB 等），
        // 再与开始菜单快捷方式的目标 exe 比对；直接用组件 ID 会导致这几个组件永远匹配不到。
        var appExe = shortcutApps
            .Select(a => OfficeCatalog.ExeBaseName(a).ToUpperInvariant())
            .ToHashSet();

        string commonStart = Environment.GetFolderPath(Environment.SpecialFolder.CommonStartMenu);
        string userStart = Environment.GetFolderPath(Environment.SpecialFolder.StartMenu);
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

        Type? shellType = Type.GetTypeFromProgID("WScript.Shell");
        if (shellType == null) return;
        dynamic shell = Activator.CreateInstance(shellType)!;

        ScanDirectory(commonStart, appExe, desktop, shell);
        if (!string.Equals(userStart, commonStart, StringComparison.OrdinalIgnoreCase))
            ScanDirectory(userStart, appExe, desktop, shell);
    }

    /// <summary>递归扫描开始菜单 .lnk，按目标 exe 名匹配后复制到桌面。</summary>
    private void ScanDirectory(string dir, HashSet<string> appExe, string desktop, dynamic shell)
    {
        if (!Directory.Exists(dir)) return;
        try
        {
            foreach (var lnk in Directory.GetFiles(dir, "*.lnk"))
            {
                try
                {
                    dynamic sc = shell.CreateShortcut(lnk);
                    string target = sc.TargetPath ?? "";
                    string exe = Path.GetFileNameWithoutExtension(target).ToUpperInvariant();
                    if (appExe.Contains(exe))
                    {
                        string name = Path.GetFileNameWithoutExtension(lnk);
                        string desktopLnk = Path.Combine(desktop, name + ".lnk");
                        if (!File.Exists(desktopLnk))
                        {
                            dynamic sc2 = shell.CreateShortcut(desktopLnk);
                            sc2.TargetPath = target;
                            sc2.WorkingDirectory = Path.GetDirectoryName(target) ?? "";
                            sc2.Description = "Microsoft " + name;
                            sc2.Save();
                        }
                    }
                }
                catch { /* 单个快捷方式解析失败跳过 */ }
            }
            foreach (var sub in Directory.GetDirectories(dir))
                ScanDirectory(sub, appExe, desktop, shell);
        }
        catch { /* 目录不可读则跳过 */ }
    }
}
