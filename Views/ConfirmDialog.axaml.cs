using Avalonia.Controls;

namespace OfficeInstaller.Views;

/// <summary>通用确认对话框：是 / 否。ShowDialog<bool> 返回 true=是，false=否。
/// 文字分三层：Heading（顶部问句，加粗）、Message（配置摘要，普通）、Action（行动提示，加粗蓝色）。</summary>
public partial class ConfirmDialog : Window
{
    public string Heading
    {
        set { lblHeading.Text = value; lblHeading.IsVisible = !string.IsNullOrWhiteSpace(value); }
    }

    public string Message
    {
        get => lblMessage.Text ?? "";
        set => lblMessage.Text = value;
    }

    public string Action
    {
        set { lblAction.Text = value; lblAction.IsVisible = !string.IsNullOrWhiteSpace(value); }
    }

    public ConfirmDialog()
    {
        InitializeComponent();
        btnYes.Click += (_, _) => Close(true);
        btnNo.Click += (_, _) => Close(false);
    }
}
