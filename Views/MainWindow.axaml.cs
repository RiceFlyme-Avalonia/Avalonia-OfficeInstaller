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

    public MainWindow()
    {
        InitializeComponent();
        ctlApps.ItemsSource = _apps;

        LoadPersistedConfig();
        FillDropdowns();
        BuildApps();
        ApplyVersion(resetSelection: false);
        WireEvents();
    }

    // ===================== 配置持久化 =====================

    private void LoadPersistedConfig()
    {
        var saved = SettingsStore.Load();
        if (saved == null) return;
        _config.OfficeVersion = saved.OfficeVersion;
        _config.VisioVersion = saved.VisioVersion;
        _config.Arch = saved.Arch;
        _config.Language = saved.Language;
        _config.CreateShortcut = saved.CreateShortcut;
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
        if (string.Equals(_config.Arch, "32", StringComparison.OrdinalIgnoreCase))
            rad32.IsChecked = true;
        else
            rad64.IsChecked = true;
        chkShortcut.IsChecked = _config.CreateShortcut;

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
    }

    private void OnVersionChanged(object? sender, SelectionChangedEventArgs e)
    {
        _config.OfficeVersion = (cboOffice.SelectedItem as string) ?? OfficeCatalog.OfficeVersions[^1];
        _config.VisioVersion = (cboVisio.SelectedItem as string) ?? OfficeCatalog.NoInstall;
        ApplyVersion(resetSelection: true);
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
        string summary =
            $"Office：「{_config.OfficeVersion}」  Visio：「{_config.VisioVersion}」\r\n" +
            $"位宽：{_config.Arch} 位，语言：{_config.Language}，快捷方式：{(chkShortcut.IsChecked == true ? "创建" : "不创建")}\r\n" +
            $"组件：{pickedText}\r\n" +
            $"激活：{_config.ActivateMode switch { 1 => "仅 Office", 2 => "Office + Windows", _ => "不激活" }}";

        bool confirm = await ShowConfirm(
            summary,
            title: "Office 在线安装",
            heading: "确认开始在线安装？",
            action: "将自动下载部署工具、卸载旧版 Office 后安装新版（需管理员权限）。");
        if (!confirm) return;

        if (OfficeInstallService.HasOffice())
        {
            bool warn = await ShowConfirm(
                "检测到本机已安装 Office。",
                title: "Office 在线安装", confirmText: "继续", cancelText: "取消",
                action: "安装前将自动卸载旧版并清理残留（约数分钟），是否继续？");
            if (!warn) return;
        }

        _busy = true;
        SetBusy(true);
        _cts = new CancellationTokenSource();
        prog.Value = 0;
        lblTask.Text = "当前任务：正在准备安装（后台任务）…";

        var service = new OfficeInstallService(ReportProgress, ReportStatus);
        bool success = false;
        try
        {
            success = await service.InstallAsync(_config, _cts.Token);
        }
        catch (OperationCanceledException)
        {
            lblTask.Text = "当前任务：已取消";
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
    }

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
