using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Text.Json.Serialization;
using Avalonia.Media.Imaging;
using Avalonia.Media;

namespace OfficeInstaller.Core;

/// <summary>单个 Office 组件卡片（Word/Excel/.../Visio）。
/// 选中态 <see cref="Selected"/> 持久化；可见性 <see cref="Visible"/> 随版本联动，不持久化。</summary>
public class OfficeApp : INotifyPropertyChanged
{
    /// <summary>ODT 组件 ID（与 config.xml ExcludeApp/Include 对应）。</summary>
    public string Id { get; set; } = "";

    /// <summary>卡片展示名。</summary>
    public string DisplayName { get; set; } = "";

    private bool _selected;
    private bool _visible = true;

    /// <summary>是否点亮安装该组件。</summary>
    public bool Selected
    {
        get => _selected;
        set { _selected = value; OnPropertyChanged(); OnPropertyChanged(nameof(CardBrush)); OnPropertyChanged(nameof(CardText)); OnPropertyChanged(nameof(CardBorderBrush)); OnPropertyChanged(nameof(CardBorderThickness)); OnPropertyChanged(nameof(CheckVisible)); }
    }

    /// <summary>是否随当前版本可见（Teams / 新 Outlook / Visio 受版本控制）。</summary>
    [JsonIgnore]
    public bool Visible
    {
        get => _visible;
        set { _visible = value; OnPropertyChanged(); OnPropertyChanged(nameof(CardOpacity)); OnPropertyChanged(nameof(CardBrush)); OnPropertyChanged(nameof(CardText)); OnPropertyChanged(nameof(CardBorderBrush)); OnPropertyChanged(nameof(CardBorderThickness)); OnPropertyChanged(nameof(CheckVisible)); }
    }

    /// <summary>不可见卡片透明度（界面占位，不参与选中）。</summary>
    [JsonIgnore]
    public double CardOpacity => Visible ? 1.0 : 0.35;

    /// <summary>组件图标（界面加载后赋值，不持久化）。</summary>
    [JsonIgnore]
    public Bitmap? Icon { get; set; }

    /// <summary>勾选角标可见：可见且已勾选时显示 ✔。</summary>
    [JsonIgnore]
    public bool CheckVisible => Visible && Selected;

    private static readonly SolidColorBrush BrushSelected = new(Color.Parse("#C7E7FB"));
    private static readonly SolidColorBrush BrushIdle = new(Color.Parse("#F2F4F7"));
    private static readonly SolidColorBrush BrushHidden = new(Color.Parse("#EDEFF2"));
    private static readonly SolidColorBrush BorderSelected = new(Color.Parse("#1E78C8"));
    private static readonly SolidColorBrush BorderIdle = new(Color.Parse("#D5DAE1"));
    private static readonly SolidColorBrush BorderHidden = new(Color.Parse("#E2E5EA"));

    /// <summary>卡片背景：选中浅蓝 / 未选灰 / 隐藏占位更浅灰。</summary>
    [JsonIgnore]
    public IBrush CardBrush => !Visible ? BrushHidden : Selected ? BrushSelected : BrushIdle;

    /// <summary>卡片边框：选中蓝边突出，未选浅灰边。</summary>
    [JsonIgnore]
    public IBrush CardBorderBrush => !Visible ? BorderHidden : Selected ? BorderSelected : BorderIdle;

    /// <summary>选中态边框加粗，强化对比。</summary>
    [JsonIgnore]
    public double CardBorderThickness => Selected ? 2.0 : 1.0;

    /// <summary>卡片文字颜色：选中深蓝，其余深灰。</summary>
    [JsonIgnore]
    public IBrush CardText => Selected ? new SolidColorBrush(Color.Parse("#0B4F63")) : new SolidColorBrush(Color.Parse("#28303C"));

    public event PropertyChangedEventHandler? PropertyChanged;

    private void OnPropertyChanged([CallerMemberName] string? name = null) =>
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
}

/// <summary>Office 在线安装配置。</summary>
public class OfficeConfig
{
    /// <summary>Office 版本（2019/2021/2024 专业增强版 / 365 企业应用版 / 不安装）。</summary>
    public string OfficeVersion { get; set; } = "2024专业增强版";

    /// <summary>Visio 版本（不安装 / 2019/2021/2024 专业版 / 计划2）。</summary>
    public string VisioVersion { get; set; } = "不安装";

    /// <summary>安装位宽：64 / 32。</summary>
    public string Arch { get; set; } = "64";

    /// <summary>安装语言显示名（中文简体 / 中文繁体 / 英文）。</summary>
    public string Language { get; set; } = "中文简体";

    /// <summary>安装完成后是否创建桌面快捷方式。</summary>
    public bool CreateShortcut { get; set; }

    /// <summary>安装前是否先卸载本机所有旧版 Office。默认 false：直接 /configure 加装/升级，仅靠 RemoveMSI 清理旧 MSI 版。</summary>
    public bool UninstallFirst { get; set; }

    /// <summary>激活方式：0 不激活 / 1 仅 Office / 2 Office + Windows。</summary>
    public int ActivateMode { get; set; }

    /// <summary>选中的组件 ID 列表（持久化）。</summary>
    public List<string> SelectedApps { get; set; } = new();
}
