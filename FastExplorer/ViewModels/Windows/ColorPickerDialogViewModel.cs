using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;

namespace FastExplorer.ViewModels.Windows;

/// <summary>
/// カラーピッカーダイアログのViewModel
/// </summary>
public partial class ColorPickerDialogViewModel : ObservableObject
{
    private bool isUpdatingFromRgb = false;
    private bool isUpdatingFromHex = false;

    [ObservableProperty]
    private Color selectedColor = Colors.White;

    [ObservableProperty]
    private int red = 255;

    [ObservableProperty]
    private int green = 255;

    [ObservableProperty]
    private int blue = 255;

    [ObservableProperty]
    private string hexColor = "#FFFFFF";

    partial void OnSelectedColorChanged(Color value)
    {
        if (isUpdatingFromRgb || isUpdatingFromHex)
        {
            return;
        }

        isUpdatingFromRgb = true;
        try
        {
            Red = value.R;
            Green = value.G;
            Blue = value.B;
            HexColor = value.ToHex();
        }
        finally { isUpdatingFromRgb = false; }
    }

    partial void OnRedChanged(int value)
    {
        if (!isUpdatingFromRgb && !isUpdatingFromHex)
        {
            UpdateColorFromRgb();
        }
    }

    partial void OnGreenChanged(int value)
    {
        if (!isUpdatingFromRgb && !isUpdatingFromHex)
        {
            UpdateColorFromRgb();
        }
    }

    partial void OnBlueChanged(int value)
    {
        if (!isUpdatingFromRgb && !isUpdatingFromHex)
        {
            UpdateColorFromRgb();
        }
    }

    partial void OnHexColorChanged(string value)
    {
        if (isUpdatingFromRgb || isUpdatingFromHex)
        {
            return;
        }

        if (!string.IsNullOrEmpty(value) && FastColorConverter.TryParseHexColor(value, out var color))
        {
            // 無限ループを避けるため、現在の色と異なる場合のみ更新
            if (SelectedColor != color)
            {
                isUpdatingFromHex = true;
                try
                {
                    SelectedColor = color;
                    Red = color.R;
                    Green = color.G;
                    Blue = color.B;
                }
                finally
                {
                    isUpdatingFromHex = false;
                }
            }
        }
    }

    private void UpdateColorFromRgb()
    {
        isUpdatingFromRgb = true;
        try
        {
            Red = Math.Clamp(Red, 0, 255);
            Green = Math.Clamp(Green, 0, 255);
            Blue = Math.Clamp(Blue, 0, 255);
            SelectedColor = Color.FromArgb(SelectedColor.A,
                (byte)Math.Clamp(Red, 0, 255),
                (byte)Math.Clamp(Green, 0, 255),
                (byte)Math.Clamp(Blue, 0, 255));
            HexColor = SelectedColor.ToHex();
        }
        finally
        {
            isUpdatingFromRgb = false;
        }
    }

    /// <summary>
    /// 初期色を設定します
    /// </summary>
    public void SetInitialColor(string hexColor)
    {
        if (FastColorConverter.TryParseHexColor(hexColor, out var color))
        {
            SelectedColor = color;
        }
    }
}
