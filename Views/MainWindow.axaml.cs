using System.Collections.ObjectModel;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Avalonia.Threading;
using OfficeInstaller.Core;

namespace OfficeInstaller.Views;

public partial class MainWindow : Window
{
    private readonly OfficeConfig _config = new();
    private readonly ObservableCollection<OfficeApp> _apps = new();

    /// <summary>是否正在后台执行任务（执行期间禁用操作按钮）。</summary>
    private bool _busy;
    private CancellationTokenSource? _cts;

    /// <summary>启动时检测到的本机 Click-to-Run Office 信息（用于版本/架构智能决策）。</summary>
    private InstalledOfficeInfo? _installed;

    /// <summary>程序化设置位宽单选项时屏蔽 CheckedChanged，避免误回写。</summary>
    private bool _suppressArchEvent;

    /// <summary>因“所选产品仅 64 位”被从 32 位强制切到 64 位前的架构，约束解除后尝试恢复。</summary>
    private string? _archBeforeProductForce;

    public MainWindow()
    {
        InitializeComponent();
        ctlApps.ItemsSource = _apps;

        LoadPersistedConfig();
        try { _installed = OfficeDetection.Detect(); } catch { _installed = null; }
        FillDropdowns();
        BuildApps();
        ApplyVersion(resetSelection: false);
        WireEvents();

        Opened += OnWindowOpened;
        ScalingChanged += (_, _) => FitMaxHeight();
    }

    // ===================== 配置持久化 =====================

    private void LoadPersistedConfig()
    {
        var saved = SettingsStore.Load();
        if (saved == null)
        {
            // 首次运行：按系统区域预选语言、按 OS 位宽预选架构（32 位系统只能安装 32 位 Office）。
            _config.Language = OfficeCatalog.DetectSystemLanguage();
            _config.Arch = Environment.Is64BitOperatingSystem ? "64" : "32";
            return;
        }
        _config.OfficeVersion = saved.OfficeVersion;
        _config.VisioVersion = saved.VisioVersion;
        _config.Arch = saved.Arch;
        _config.Language = saved.Language;
        _config.CreateShortcut = saved.CreateShortcut;
        _config.UninstallFirst = saved.UninstallFirst;
        _config.ActivateMode = saved.ActivateMode;
        _config.SelectedApps = saved.SelectedApps ?? new();
    }

    private void SaveConfig()
    {
        _config.SelectedApps = _apps.Where(a => a.Selected).Select(a => a.Id).ToList();
        SettingsStore.Save(_config);
    }

    // ===================== 初始化 =====================

    private void FillDropdowns()
    {
        cboOffice.ItemsSource = OfficeCatalog.OfficeVersions;
        cboVisio.ItemsSource = OfficeCatalog.VisioVersions;
        cboLang.ItemsSource = OfficeCatalog.Languages;

        cboOffice.SelectedItem = _config.OfficeVersion;
        cboVisio.SelectedItem = _config.VisioVersion;
        cboLang.SelectedItem = _config.Language;
        chkShortcut.IsChecked = _config.CreateShortcut;
        chkUninstall.IsChecked = _config.UninstallFirst;
        UpdateArchAvailability(save: false);

        switch (_config.ActivateMode)
        {
            case 1: radActOffice.IsChecked = true; break;
            case 2: radActOfficeWin.IsChecked = true; break;
            default: radNoAct.IsChecked = true; break;
        }
    }

    private void BuildApps()
    {
        _apps.Clear();
        // 首次启动（配置未存过选择）套用默认勾选 Word/Excel/PPT；已有选择按配置恢复。
        bool firstRun = _config.SelectedApps.Count == 0;
        foreach (var id in OfficeCatalog.FixedApps)
        {
            var app = new OfficeApp
            {
                Id = id,
                DisplayName = OfficeCatalog.DisplayName(id),
                Selected = firstRun ? OfficeCatalog.DefaultSelected.Contains(id) : _config.SelectedApps.Contains(id),
                Icon = LoadIcon(id),
            };
            _apps.Add(app);
        }
    }

    private static Bitmap? LoadIcon(string id)
    {
        try
        {
            string name = OfficeCatalog.IconName(id);
            var uri = new Uri($"avares://OfficeInstaller/Assets/icon/{name}.ico");
            using var stream = AssetLoader.Open(uri);
            return new Bitmap(stream);
        }
        catch { return null; }
    }

    // ===================== 事件接线 =====================

    private void WireEvents()
    {
        btnInstall.Click += OnInstallClick;
        btnActivate.Click += OnActivateClick;
        btnUpdateMas.Click += OnUpdateMasClick;
        btnCancel.Click += OnCancelClick;
        radNoAct.IsCheckedChanged += OnActivateChanged;
        radActOffice.IsCheckedChanged += OnActivateChanged;
        radActOfficeWin.IsCheckedChanged += OnActivateChanged;
        chkShortcut.IsCheckedChanged += (_, _) => { _config.CreateShortcut = chkShortcut.IsChecked == true; SaveConfig(); };
        chkUninstall.IsCheckedChanged += (_, _) =>
        {
            _config.UninstallFirst = chkUninstall.IsChecked == true;
            SaveConfig();
            UpdateArchAvailability(save: false);
        };
        rad64.IsCheckedChanged += (_, _) =>
        {
            if (_suppressArchEvent) return;
            if (rad64.IsChecked == true) { _config.Arch = "64"; SaveConfig(); }
        };
        rad32.IsCheckedChanged += (_, _) =>
        {
            if (_suppressArchEvent) return;
            if (rad32.IsChecked == true) { _config.Arch = "32"; SaveConfig(); }
        };
    }

    private void OnVersionChanged(object? sender, SelectionChangedEventArgs e)
    {
        _config.OfficeVersion = (cboOffice.SelectedItem as string) ?? OfficeCatalog.OfficeVersions[^1];
        _config.VisioVersion = (cboVisio.SelectedItem as string) ?? OfficeCatalog.NoInstall;
        ApplyVersion(resetSelection: true);
        UpdateArchAvailability(save: false);
        SaveConfig();
    }

    /// <summary>按当前版本刷新卡片可见性；可选重置为默认勾选。</summary>
    private void ApplyVersion(bool resetSelection)
    {
        string office = _config.OfficeVersion;
        string visio = _config.VisioVersion;
        foreach (var app in _apps)
        {
            app.Visible = OfficeCatalog.IsVisible(app.Id, office, visio);
            if (resetSelection)
                app.Selected = OfficeCatalog.DefaultSelected.Contains(app.Id);
        }
    }

    private void OnAppClick(object? sender, RoutedEventArgs e)
    {
        if (sender is Button { DataContext: OfficeApp app })
        {
            if (!app.Visible) return;
            app.Selected = !app.Selected;
            SaveConfig();
        }
    }

    private void OnActivateChanged(object? sender, EventArgs e)
    {
        _config.ActivateMode = radActOffice.IsChecked == true ? 1
            : radActOfficeWin.IsChecked == true ? 2 : 0;
        btnActivate.IsEnabled = _config.ActivateMode > 0;
        SaveConfig();
    }

    // ===================== 校验 =====================

    private (bool ok, string message) Validate(bool requireApp)
    {
        string officePid = OfficeCatalog.OfficePid(_config.OfficeVersion);
        string visioPid = OfficeCatalog.VisioPid(_config.VisioVersion);
        if (string.IsNullOrEmpty(officePid) && string.IsNullOrEmpty(visioPid))
            return (false, "请至少选择 Office 或 Visio 中的一个版本。");

        var picked = _apps.Where(a => a.Selected).ToList();
        if (requireApp && !string.IsNullOrEmpty(officePid))
        {
            bool hasOfficeApp = picked.Any(a => !string.Equals(a.Id, "Visio", StringComparison.OrdinalIgnoreCase));
            if (!hasOfficeApp)
                return (false, "请至少点亮一个 Office 组件（如 Word / Excel / PowerPoint）。");
        }
        if (picked.Count == 0)
            return (false, "请至少点亮一个组件（如 Word / Excel / PowerPoint / Visio）。");

        if (_config.Arch == "32" && OfficeCatalog.IsX64OnlyVersion(_config.OfficeVersion, _config.VisioVersion))
            return (false, "所选 Office/Visio 版本仅支持 64 位，请选择 64 位。");

        // 防御：未勾选强制全卸时，架构必须与已装 C2R 一致（界面已锁定，此处兜底）。
        if (!_config.UninstallFirst && _installed is { Found: true } && !string.IsNullOrWhiteSpace(_installed.Platform))
        {
            string currentArch = _config.Arch == "32" ? "x86" : "x64";
            if (!string.Equals(_installed.Platform, currentArch, StringComparison.OrdinalIgnoreCase))
                return (false, "安装位宽与本机已装 Office 不一致（即点即用产品必须同架构）。请选择与已装一致的位宽，或勾选“安装前强制卸载所有旧版 Office”后再切换。");
        }

        return (true, "");
    }

    // ===================== 安装 =====================

    private async void OnInstallClick(object? sender, RoutedEventArgs e)
    {
        if (_busy) return;

        var (ok, message) = Validate(requireApp: true);
        if (!ok)
        {
            await ShowConfirm(message, title: "Office 在线安装");
            return;
        }

        string pickedText = string.Join("、", _apps.Where(a => a.Selected).Select(a => a.DisplayName));
        var plan = OfficeDetection.BuildPlan(_config, _installed);
        string summary =
            $"Office：「{_config.OfficeVersion}」  Visio：「{_config.VisioVersion}」\r\n" +
            $"位宽：{_config.Arch} 位，语言：{_config.Language}，快捷方式：{(chkShortcut.IsChecked == true ? "创建" : "不创建")}\r\n" +
            $"组件：{pickedText}\r\n" +
            $"旧版处理：\r\n{plan.Summary}\r\n" +
            $"激活：{_config.ActivateMode switch { 1 => "仅 Office", 2 => "Office + Windows", _ => "不激活" }}";

        string action = plan.ForceRemoveAll
            ? "将先调用 setup.exe 卸载全部现有 Office/Visio（或切换位宽所需产品），再在线安装所选版本（需管理员权限，耗时较长）。"
            : plan.RemoveProductIds.Count > 0
                ? "将先卸载版本不同的旧产品，再在线安装所选版本（需管理员权限）。"
                : plan.UpgradeProductIds.Count > 0
                    ? "检测到相同版本，将直接执行升级/修复安装（需管理员权限）。"
                    : "将自动下载部署工具并在线安装（需管理员权限）。";

        bool confirm = await ShowConfirm(
            summary,
            title: "Office 在线安装",
            heading: "确认开始在线安装？",
            action: action);
        if (!confirm) return;

        _busy = true;
        SetBusy(true);
        _cts = new CancellationTokenSource();
        prog.Value = 0;
        lblTask.Text = "当前任务：正在准备安装（后台任务）…";

        var service = new OfficeInstallService(ReportProgress, ReportStatus);
        bool success = false;
        try
        {
            success = await service.InstallAsync(_config, plan, _cts.Token);
        }
        catch (OperationCanceledException)
        {
            lblTask.Text = "当前任务：已停止等待；ODT 安装可能仍在后台继续，请勿强制结束，完成后可在开始菜单查看。";
        }
        catch (Exception ex)
        {
            lblTask.Text = $"当前任务：异常 — {ex.Message}";
        }

        _busy = false;
        SetBusy(false);
        if (success)
        {
            prog.Value = 100;
            lblTask.Text = "当前任务：Office 安装完成！";
        }
    }

    // ===================== 仅激活 =====================

    private async void OnActivateClick(object? sender, RoutedEventArgs e)
    {
        if (_busy) return;
        if (_config.ActivateMode == 0)
        {
            await ShowConfirm("请先在上方“激活选项”中选择激活方式（仅 Office 或 Office + Windows）。", title: "Office 在线安装");
            return;
        }

        bool b365 = OfficeCatalog.IsRetail365(_config.OfficeVersion, _config.VisioVersion);
        string actText = (_config.ActivateMode == 1 ? "仅激活 Office" : "激活 Office + Windows") +
            $"\r\n{(b365 ? "Office 365 / Visio 计划2 → Ohook 激活" : "Office 其它版本 → KMS 激活")}";
        if (_config.ActivateMode == 2) actText += "\r\nWindows：联网 → HWID 永久激活，断网 → KMS 激活";

        bool confirm = await ShowConfirm(
            "将使用 MAS 执行：\r\n\r\n" + actText + "\r\n\r\n确定开始吗？",
            title: "开始激活");
        if (!confirm) return;

        _busy = true;
        SetBusy(true);
        lblTask.Text = "当前任务：正在激活…";

        bool ok = await Task.Run(() => MasActivator.Run(_config.ActivateMode, b365, ReportStatus));

        _busy = false;
        SetBusy(false);
        lblTask.Text = ok ? "当前任务：激活完成。" : "当前任务：激活未完成，请查看提示。";
    }

    private void OnCancelClick(object? sender, RoutedEventArgs e)
    {
        _cts?.Cancel();
    }

    /// <summary>从官方仓库更新本地携带的 MAS 离线包。</summary>
    private async void OnUpdateMasClick(object? sender, RoutedEventArgs e)
    {
        if (_busy) return;
        bool confirm = await ShowConfirm(
            "将从官方仓库下载最新 MAS 离线包并覆盖本地 config\\mas（旧版被替换）。确定更新吗？",
            title: "更新本地 MAS");
        if (!confirm) return;

        _busy = true;
        SetBusy(true);
        lblTask.Text = "当前任务：正在更新本地 MAS…";

        bool ok = await Task.Run(() => MasActivator.UpdateLocalMas(ReportStatus));

        _busy = false;
        SetBusy(false);
        lblTask.Text = ok ? "当前任务：本地 MAS 已更新。" : "当前任务：更新未完成，请查看提示。";
    }

    // ===================== 进度回填 =====================

    private void ReportProgress(double percent, string status)
    {
        Dispatcher.UIThread.Post(() =>
        {
            prog.Value = Math.Clamp(percent, 0, 100);
            if (!string.IsNullOrEmpty(status)) lblTask.Text = "当前任务：" + status;
        });
    }

    private void ReportStatus(string message)
    {
        Dispatcher.UIThread.Post(() => lblTask.Text = "当前任务：" + message);
    }

    private void SetBusy(bool busy)
    {
        btnInstall.IsEnabled = !busy;
        btnActivate.IsEnabled = !busy && _config.ActivateMode > 0;
        btnUpdateMas.IsEnabled = !busy;
        btnCancel.IsEnabled = busy;
        cboOffice.IsEnabled = !busy;
        cboVisio.IsEnabled = !busy;
        cboLang.IsEnabled = !busy;
        chkShortcut.IsEnabled = !busy;
        chkUninstall.IsEnabled = !busy;
        if (busy)
        {
            rad64.IsEnabled = false;
            rad32.IsEnabled = false;
        }
        else
        {
            // 恢复时按 OS/产品能力/已装架构锁重新计算，不能简单全部启用。
            UpdateArchAvailability(save: false);
        }
    }

    // ===================== 位宽联动 / 窗口高度 =====================

    /// <summary>
    /// 综合 OS 位宽、所选产品是否仅 64 位、已装 C2R 架构锁、是否强制全卸，
    /// 计算 32/64 单选项可用性并校正当前选择。
    /// </summary>
    private void UpdateArchAvailability(bool save = true)
    {
        bool os64 = Environment.Is64BitOperatingSystem;
        bool productAllows32 = !OfficeCatalog.IsX64OnlyVersion(_config.OfficeVersion, _config.VisioVersion);
        bool forceAll = _config.UninstallFirst;

        // 未勾选强制全卸时，已装 C2R 的架构会锁定本次位宽（同机必须一致）；强制全卸会先清空，故不锁。
        string? lockArch = null;
        if (!forceAll && _installed is { Found: true } && !string.IsNullOrWhiteSpace(_installed.Platform))
            lockArch = _installed.Platform.Equals("x86", StringComparison.OrdinalIgnoreCase) ? "32" : "64";

        bool can32 = os64 && productAllows32 && (lockArch == null || lockArch == "32");
        bool can64 = os64 && (lockArch == null || lockArch == "64");

        // 因“产品仅 64 位”把 32 位强制为 64 前记住原值；约束解除且无架构锁时恢复。
        bool productForce64 = !productAllows32;
        if (productForce64 && _config.Arch == "32")
            _archBeforeProductForce = "32";
        if (!productForce64 && lockArch == null && _archBeforeProductForce == "32")
        {
            _config.Arch = "32";
            _archBeforeProductForce = null;
        }

        if (_config.Arch == "32" && !can32) _config.Arch = "64";
        if (_config.Arch == "64" && !can64) _config.Arch = "32";

        _suppressArchEvent = true;
        rad32.IsEnabled = can32;
        rad64.IsEnabled = can64;
        rad32.IsChecked = _config.Arch == "32";
        rad64.IsChecked = _config.Arch == "64";
        _suppressArchEvent = false;

        string hint = BuildArchHint(os64, productAllows32, lockArch, forceAll);
        txtArchHint.Text = hint;
        txtArchHint.IsVisible = hint.Length > 0;

        if (save) SaveConfig();
    }

    private string BuildArchHint(bool os64, bool productAllows32, string? lockArch, bool forceAll)
    {
        if (!os64)
            return "当前系统为 32 位 Windows，只能安装 32 位 Office/Visio。";
        if (!productAllows32)
            return "所选 Office/Visio 版本仅提供 64 位，已自动选择 64 位。";

        string ver = string.IsNullOrWhiteSpace(_installed?.Version) ? "" : $"（{_installed!.Version}）";
        if (lockArch == "64" && !forceAll)
            return $"检测到本机已安装 64 位 Office/Visio{ver}。即点即用要求同机架构一致，已锁定 64 位；若要改装 32 位，请勾选下方“强制卸载所有旧版 Office”，安装时会先全部卸载。";
        if (lockArch == "32" && !forceAll)
            return $"检测到本机已安装 32 位 Office/Visio{ver}。即点即用要求同机架构一致，已锁定 32 位；若要改装 64 位，请勾选下方“强制卸载所有旧版 Office”，安装时会先全部卸载。";
        if (forceAll && lockArch != null)
            return "已勾选强制卸载所有旧版，卸载后即可自由选择 32/64 位。";
        return "";
    }

    /// <summary>按当前屏幕工作区（DIP）限制窗口最大高度，高 DPI/小屏内容超高时由内部 ScrollViewer 自动出滚动条。</summary>
    private void FitMaxHeight()
    {
        try
        {
            var screen = Screens.ScreenFromWindow(this) ?? Screens.Primary;
            if (screen == null) return;
            double scale = screen.Scaling <= 0 ? 1.0 : screen.Scaling;
            double workHeightDip = screen.WorkingArea.Height / scale;
            MaxHeight = Math.Max(420, workHeightDip - 12);
        }
        catch { /* 取不到屏幕信息时不限制高度 */ }
    }

    private void OnWindowOpened(object? sender, EventArgs e) => FitMaxHeight();

    // ===================== 确认对话框 =====================

    private async Task<bool> ShowConfirm(string message, string title,
        string confirmText = "是", string cancelText = "否",
        string? heading = null, string? action = null)
    {
        var dlg = new ConfirmDialog
        {
            Message = message,
            Title = title,
            Heading = heading ?? "",
            Action = action ?? ""
        };
        dlg.FindControl<Button>("btnYes")!.Content = confirmText;
        dlg.FindControl<Button>("btnNo")!.Content = cancelText;
        return await dlg.ShowDialog<bool>(this);
    }
}
