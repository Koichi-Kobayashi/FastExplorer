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

        // 無限ループを避けるため、値が実際に変更された場合のみ更新
        if (Red != value.R) Red = value.R;
        if (Green != value.G) Green = value.G;
        if (Blue != value.B) Blue = value.B;
        
        var newHex = value.ToHex();
        if (HexColor != newHex) HexColor = newHex;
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
            SelectedColor = Color.FromRgb(
                (byte)Math.Clamp(Red, 0, 255),
                (byte)Math.Clamp(Green, 0, 255),
                (byte)Math.Clamp(Blue, 0, 255));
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
