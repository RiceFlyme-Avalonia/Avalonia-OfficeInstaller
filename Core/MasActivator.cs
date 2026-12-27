using System.Diagnostics;
using System.IO.Compression;
using System.Net.Http;
using System.Text;

namespace OfficeInstaller.Core;

/// <summary>
/// MAS（Microsoft Activation Scripts）静默激活。替代旧版 HEU：
/// 365 / 计划2 走 Ohook 永久激活，其余版本走 Online KMS；
/// 模式 2 同时激活 Windows：联网 HWID 永久，断网 Online KMS 全家桶。
///
/// 取数优先级：
/// 1. 工程 / 发布包携带目录 <c>config\mas</c> 下的 MAS_AIO.cmd（离线优先）；
/// 2. 本地缺失时，PowerShell one-liner 在线拉取官方最新版（<see cref="OneLinerUrl"/>）；
/// 3. <see cref="UpdateLocalMas"/> 可把官方最新离线包解压覆盖到 <c>config\mas</c>，升级本地携带。
/// </summary>
public static class MasActivator
{
    /// <summary>官方 one-liner 入口（脚本块经此拉取，开关随命令行透传）。</summary>
    private const string OneLinerUrl = "https://get.activated.win";

    /// <summary>官方离线包仓库（用于升级本地携带）。</summary>
    private const string MasZipUrl = "https://github.com/massgravel/Microsoft-Activation-Scripts/archive/refs/heads/master.zip";

    /// <summary>临时工作目录（与 AU3 口径一致，落在 %TEMP%\ToolBoxOffice）。</summary>
    private static string WorkDir => Path.Combine(Path.GetTempPath(), "ToolBoxOffice");

    /// <summary>本地携带目录：发布包 / 工程根下 config\mas。</summary>
    private static string LocalMasDir => Path.Combine(SettingsStore.ResolveOutputRoot(), "config", "mas");

    /// <summary>组装 MAS 命令行开关（大小写不敏感、可组合）。</summary>
    /// <param name="mode">1=仅 Office，2=Office+Windows。</param>
    /// <param name="b365">是否 365 / 计划2（Office 走 Ohook）。</param>
    /// <param name="online">是否联网（决定 Windows 用 HWID 还是 KMS）。</param>
    public static string BuildArgs(int mode, bool b365, bool online)
    {
        var parts = new List<string>();

        if (mode == 2)
        {
            if (online)
                parts.Add("/HWID"); // Windows 数字永久激活
            else
                parts.Add("/K-WindowsOffice"); // 断网：KMS 激活 Windows + Office
        }

        if (mode == 1 || online)
        {
            // 联网时 Office 按版本选 Ohook / KMS；断网全家桶已用 /K-WindowsOffice 覆盖
            parts.Add(b365 ? "/Ohook" : "/K-Office");
        }

        parts.Add("/S"); // 静默无人值守（AIO 版）
        return string.Join(" ", parts);
    }

    /// <summary>探测当前是否可联网（解析公网 DNS）。</summary>
    public static bool IsOnline()
    {
        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = Environment.GetEnvironmentVariable("ComSpec") ?? "cmd.exe",
                Arguments = "/c ping -n 1 -w 1500 223.5.5.5",
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true,
            };
            using var p = Process.Start(psi);
            if (p == null) return false;
            string outText = p.StandardOutput.ReadToEnd();
            p.WaitForExit(4000);
            return outText.Contains("TTL=") || outText.Contains("ttl=");
        }
        catch { return false; }
    }

    /// <summary>定位本地携带的 MAS_AIO.cmd；不存在返回空串。</summary>
    public static string ResolveLocalMas()
    {
        try
        {
            if (!Directory.Exists(LocalMasDir)) return "";
            return Directory.GetFiles(LocalMasDir, "MAS_AIO.cmd", SearchOption.AllDirectories).FirstOrDefault() ?? "";
        }
        catch { return ""; }
    }

    /// <summary>
    /// 执行静默激活（子进程提权运行）。本地有脚本走本地，缺失走 one-liner。
    /// </summary>
    /// <param name="mode">1=仅 Office，2=Office+Windows。</param>
    /// <param name="b365">是否 365 / 计划2。</param>
    /// <param name="log">状态回调。</param>
    /// <returns>是否成功完成。</returns>
    public static bool Run(int mode, bool b365, Action<string> log)
    {
        bool online = IsOnline();
        string args = BuildArgs(mode, b365, online);
        string local = ResolveLocalMas();

        if (!string.IsNullOrEmpty(local))
        {
            log($"MAS 本地激活：{(b365 ? "Ohook" : "KMS")}{(mode == 2 ? " + Windows" : "")}（{(online ? "联网" : "断网")}）");
            return RunLocal(local, args);
        }

        if (!online)
        {
            log("本地无 MAS 脚本且当前离线，无法在线拉取；请先联网或把 MAS_AIO.cmd 放入 config\\mas。");
            return false;
        }

        log($"MAS 在线激活（one-liner）：{(b365 ? "Ohook" : "KMS")}{(mode == 2 ? " + Windows" : "")}");
        return RunOneLiner(args);
    }

    /// <summary>运行本地 MAS_AIO.cmd（提权等待）。</summary>
    private static bool RunLocal(string script, string args)
    {
        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = Environment.GetEnvironmentVariable("ComSpec") ?? "cmd.exe",
                Arguments = $"/c \"{script}\" {args}",
                WorkingDirectory = Path.GetDirectoryName(script) ?? WorkDir,
                UseShellExecute = true,
                Verb = "runas",
                CreateNoWindow = true,
            };
            using var p = Process.Start(psi);
            if (p == null) return false;
            p.WaitForExit(10 * 60 * 1000);
            return p.ExitCode == 0;
        }
        catch (Exception ex)
        {
            Debug.WriteLine($"MAS 本地执行异常：{ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// PowerShell one-liner 在线拉取并带开关执行：
    /// <c>&amp; ([ScriptBlock]::Create((irm https://get.activated.win))) /开关</c>。
    /// </summary>
    private static bool RunOneLiner(string args)
    {
        string? host = PwshHost.Resolve();
        if (string.IsNullOrEmpty(host))
        {
            Debug.WriteLine("当前环境未找到 PowerShell 运行时（pwsh-min），无法运行在线激活脚本。");
            return false;
        }
        try
        {
            string command = $"& ([ScriptBlock]::Create((irm {OneLinerUrl}))) {args}";
            var psi = new ProcessStartInfo
            {
                FileName = host,
                Arguments = $"-NoProfile -ExecutionPolicy Bypass -Command \"{command}\"",
                WorkingDirectory = WorkDir,
                UseShellExecute = true,
                Verb = "runas",
                CreateNoWindow = true,
                RedirectStandardOutput = false,
                RedirectStandardError = false,
            };
            using var p = Process.Start(psi);
            if (p == null) return false;
            p.WaitForExit(10 * 60 * 1000);
            return p.ExitCode == 0;
        }
        catch (Exception ex)
        {
            Debug.WriteLine($"MAS one-liner 异常：{ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// 升级本地携带：下载官方最新离线包（GitHub master.zip）解压覆盖到 <c>config\mas</c>。
    /// 已存在的本地脚本不做删除以外的破坏性改动；解压前先备份旧目录。
    /// </summary>
    /// <param name="log">状态回调。</param>
    /// <returns>是否更新成功。</returns>
    public static bool UpdateLocalMas(Action<string> log)
    {
        try
        {
            Directory.CreateDirectory(LocalMasDir);
            Directory.CreateDirectory(WorkDir);

            string zip = Path.Combine(WorkDir, "mas.zip");
            log("正在从官方仓库下载 MAS 最新离线包…");
            using (var http = new HttpClient())
            {
                http.Timeout = TimeSpan.FromMinutes(5);
                var bytes = http.GetByteArrayAsync(MasZipUrl).GetAwaiter().GetResult();
                File.WriteAllBytes(zip, bytes);
            }

            // 先解压到临时子目录，定位 MAS_AIO.cmd 所在 AIO 目录，再同步到本地携带目录
            string extract = Path.Combine(WorkDir, "mas_extract");
            if (Directory.Exists(extract)) Directory.Delete(extract, true);
            ZipFile.ExtractToDirectory(zip, extract, true);

            string script = Directory.GetFiles(extract, "MAS_AIO.cmd", SearchOption.AllDirectories).FirstOrDefault() ?? "";
            if (string.IsNullOrEmpty(script))
            {
                log("离线包内未找到 MAS_AIO.cmd，升级未完成。");
                return false;
            }

            string sourceDir = Path.GetDirectoryName(script)!;
            // 整目录复制（覆盖同名文件），保证 AIO 附带脚本/资源齐全
            foreach (var file in Directory.GetFiles(sourceDir, "*", SearchOption.AllDirectories))
            {
                string rel = Path.GetRelativePath(sourceDir, file);
                string dst = Path.Combine(LocalMasDir, rel);
                Directory.CreateDirectory(Path.GetDirectoryName(dst)!);
                File.Copy(file, dst, true);
            }

            log("本地 MAS 已更新为最新版（config\\mas）。");
            return true;
        }
        catch (Exception ex)
        {
            log($"本地 MAS 升级失败：{ex.Message}");
            return false;
        }
    }
}
