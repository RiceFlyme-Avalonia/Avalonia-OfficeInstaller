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
        "powerpnt.exe", "outlook.exe", "msaccess.exe", "ONENOTE.exe", "MSOSYNC.exe",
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

    /// <summary>执行在线安装全流程。返回 true=安装成功。</summary>
    public async Task<bool> InstallAsync(OfficeConfig cfg, CancellationToken ct)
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

        // 3) 已装旧版则先卸载
        if (HasOffice())
        {
            _log("当前任务：正在卸载旧版 Office…");
            await UninstallAll(setup, SetupDir, ct);
        }
        _report(18, "旧版清理完成");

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

        // 5) 执行安装并轮询进度
        _log("当前任务：正在安装 Office…");
        bool installed = await ConfigureAndWait(setup, configXml, ct);

        if (!installed)
        {
            installed = HasOffice();
            if (!installed)
                _log($"安装未成功，请查看日志：{SetupDir}\\SetupExe*.log");
        }

        if (!installed) return false;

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

    /// <summary>卸载本机全部旧版 Office（uninstall.xml + All）。</summary>
    private async Task UninstallAll(string setup, string dir, CancellationToken ct)
    {
        string uninstallXml = Path.Combine(dir, "uninstall.xml");
        string xml = "<Configuration>\r\n  <Remove>\r\n    <All/>\r\n  </Remove>\r\n</Configuration>";
        File.WriteAllText(uninstallXml, xml, new UTF8Encoding(false));
        await RunSetup(setup, $"/uninstall \"{uninstallXml}\"", dir, ct);
        Thread.Sleep(1000);
    }

    /// <summary>/configure 安装并轮询最新 SetupExe 日志里的 Progress 百分比。</summary>
    private async Task<bool> ConfigureAndWait(string setup, string configXml, CancellationToken ct)
    {
        int last = -1;
        await RunSetup(setup, $"/configure \"{configXml}\"", SetupDir, ct);

        // 轮询日志直到不再有进度（进程退出后再读一轮）
        int deadline = 0;
        while (deadline < 240)
        {
            ct.ThrowIfCancellationRequested();
            int progress = ReadLatestProgress();
            if (progress >= 0 && progress != last)
            {
                last = progress;
                int capped = Math.Min(progress, 95);
                _report(20 + capped * 0.75, $"正在安装… {progress}%");
            }
            await Task.Delay(500, ct);
            deadline++;
            if (!Process.GetProcessesByName("setup").Any()) break;
        }

        // 校验：最新日志无 error/failed 且进度≥99 或含 completed/successful
        string latest = LatestLogFile();
        if (!string.IsNullOrEmpty(latest))
        {
            string data = File.ReadAllText(latest, Encoding.UTF8);
            bool hasError = Regex.IsMatch(data, "(?i)error|failed");
            int p = ReadLatestProgress();
            if (!hasError && (p >= 99 || Regex.IsMatch(data, "(?i)completed|successful")))
                return true;
        }
        return false;
    }

    /// <summary>以提权子进程运行 setup.exe 并等待退出。</summary>
    private async Task RunSetup(string setup, string arguments, string workingDir, CancellationToken ct)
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
        if (p == null) return;
        await p.WaitForExitAsync(ct);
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
        var appExe = shortcutApps
            .Select(a => a.Equals("Visio", StringComparison.OrdinalIgnoreCase) ? "VISIO" : a.ToUpperInvariant())
            .ToHashSet();

        string commonStart = Environment.GetFolderPath(Environment.SpecialFolder.CommonStartMenu);
        string userStart = Environment.GetFolderPath(Environment.SpecialFolder.StartMenu);
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

        ScanDirectory(commonStart, appExe, desktop);
        if (!string.Equals(userStart, commonStart, StringComparison.OrdinalIgnoreCase))
            ScanDirectory(userStart, appExe, desktop);
    }

    /// <summary>递归扫描开始菜单 .lnk，按目标 exe 名匹配后复制到桌面。</summary>
    private void ScanDirectory(string dir, HashSet<string> appExe, string desktop)
    {
        if (!Directory.Exists(dir)) return;
        try
        {
            foreach (var lnk in Directory.GetFiles(dir, "*.lnk"))
            {
                try
                {
                    // 用 WScript.Shell 解析目标路径（COM 延迟创建）
                    Type? shellType = Type.GetTypeFromProgID("WScript.Shell");
                    if (shellType == null) continue;
                    dynamic shell = Activator.CreateInstance(shellType)!;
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
                ScanDirectory(sub, appExe, desktop);
        }
        catch { /* 目录不可读则跳过 */ }
    }
}
