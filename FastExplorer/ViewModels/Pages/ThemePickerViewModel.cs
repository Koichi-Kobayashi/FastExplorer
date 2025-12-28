using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace FastExplorer.ViewModels.Pages;

public sealed class ThemePickerViewModel : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;

    // ---- UI collections ----
    public ObservableCollection<ColorSwatch> AllSwatches { get; } = new();
    public ICollectionView AllSwatchesView { get; }

    public ObservableCollection<ColorSwatch> RecentSwatches { get; } = new();
    public ObservableCollection<ColorSwatch> FavoriteSwatches { get; } = new();

    // ---- Commands ----
    public ICommand SelectSwatchCommand { get; }
    public ICommand ToggleFavoriteCommand { get; }
    public ICommand SaveCustomThemeCommand { get; }

    // ---- Filters ----
    private string _searchText = "";
    public string SearchText
    {
        get => _searchText;
        set
        {
            if (Set(ref _searchText, value))
            {
                AllSwatchesView.Refresh();
            }
        }
    }

    private bool _showDeeperShades;
    public bool ShowDeeperShades
    {
        get => _showDeeperShades;
        set
        {
            if (Set(ref _showDeeperShades, value))
            {
                AllSwatchesView.Refresh();
            }
        }
    }

    // ---- Selected / Generated theme ----
    private ColorSwatch? _selectedMain;
    public ColorSwatch? SelectedMain
    {
        get => _selectedMain;
        private set
        {
            if (Set(ref _selectedMain, value))
            {
                UpdateSelectionFlags();
                RecomputeThemeColors();
            }
        }
    }

    private string _mainHex = "#F5F5F5";
    public string MainHex { get => _mainHex; private set => Set(ref _mainHex, value); }

    private string _secondaryHex = "#FCFCFC";
    public string SecondaryHex { get => _secondaryHex; private set => Set(ref _secondaryHex, value); }

    private string _thirdHex = "#F5F5F5";
    public string ThirdHex { get => _thirdHex; private set => Set(ref _thirdHex, value); }

    private Brush _mainBrush = Brushes.White;
    public Brush MainBrush { get => _mainBrush; private set => Set(ref _mainBrush, value); }

    private Brush _secondaryBrush = Brushes.White;
    public Brush SecondaryBrush { get => _secondaryBrush; private set => Set(ref _secondaryBrush, value); }

    private Brush _thirdBrush = Brushes.White;
    public Brush ThirdBrush { get => _thirdBrush; private set => Set(ref _thirdBrush, value); }

    // ---- Save ----
    private string _customNameJa = "";
    public string CustomNameJa { get => _customNameJa; set => Set(ref _customNameJa, value); }

    private string _customNameEn = "";
    public string CustomNameEn { get => _customNameEn; set => Set(ref _customNameEn, value); }

    private string _statusMessage = "";
    public string StatusMessage { get => _statusMessage; private set => Set(ref _statusMessage, value); }

    public ThemePickerViewModel()
    {
        AllSwatchesView = CollectionViewSource.GetDefaultView(AllSwatches);
        AllSwatchesView.Filter = FilterSwatches;

        SelectSwatchCommand = new RelayCommand<ColorSwatch>(SelectSwatch);
        ToggleFavoriteCommand = new RelayCommand<ColorSwatch>(ToggleFavorite);
        SaveCustomThemeCommand = new RelayCommand(SaveCustomTheme);

        // 全データ読み込み
        TailwindPalette.Load(AllSwatches);

        // default select first
        if (AllSwatches.Count > 0)
        {
            SelectSwatch(AllSwatches[0]);
        }
    }

    private bool FilterSwatches(object obj)
    {
        if (obj is not ColorSwatch s) return false;

        // Shade restriction: show 50/100/200 always, and 300/400 only if enabled
        if (!ShowDeeperShades && (s.Shade is 300 or 400)) return false;

        if (string.IsNullOrWhiteSpace(SearchText)) return true;

        var q = SearchText.Trim().ToLowerInvariant();
        return s.DisplayName.ToLowerInvariant().Contains(q)
               || s.Hex.ToLowerInvariant().Contains(q)
               || s.Family.ToLowerInvariant().Contains(q)
               || s.Shade.ToString(CultureInfo.InvariantCulture).Contains(q);
    }

    private void SelectSwatch(ColorSwatch? swatch)
    {
        if (swatch is null) return;

        SelectedMain = swatch;

        // 最近使った色（先頭に追加、最大10）
        AddRecent(swatch);
    }

    private void ToggleFavorite(ColorSwatch? swatch)
    {
        if (swatch is null) return;

        var existing = FavoriteSwatches.FirstOrDefault(x => x.Key == swatch.Key);
        if (existing is not null)
        {
            FavoriteSwatches.Remove(existing);
            StatusMessage = $"お気に入りから削除: {swatch.DisplayName}";
        }
        else
        {
            FavoriteSwatches.Insert(0, swatch);
            TrimToMax(FavoriteSwatches, 24);
            StatusMessage = $"お気に入りに追加: {swatch.DisplayName}";
        }
    }

    private void AddRecent(ColorSwatch swatch)
    {
        var existing = RecentSwatches.FirstOrDefault(x => x.Key == swatch.Key);
        if (existing is not null) RecentSwatches.Remove(existing);

        RecentSwatches.Insert(0, swatch);
        TrimToMax(RecentSwatches, 10);
    }

    private static void TrimToMax(ObservableCollection<ColorSwatch> list, int max)
    {
        while (list.Count > max) list.RemoveAt(list.Count - 1);
    }

    private void UpdateSelectionFlags()
    {
        foreach (var s in AllSwatches) s.IsSelected = (SelectedMain?.Key == s.Key);
        foreach (var s in RecentSwatches) s.IsSelected = (SelectedMain?.Key == s.Key);
        foreach (var s in FavoriteSwatches) s.IsSelected = (SelectedMain?.Key == s.Key);
    }

    private void RecomputeThemeColors()
    {
        if (SelectedMain is null) return;

        // Main
        MainHex = SelectedMain.Hex;
        var main = ParseColor(MainHex);
        MainBrush = new SolidColorBrush(main);

        // Secondary/Third 自動生成（背景用途に寄せる）
        // Secondary: かなり白寄り
        // Third: Secondaryより少し濃い（非フォーカス側）
        var secondary = BlendTowardWhite(main, 0.72); // 0.0=元, 1.0=白
        var third = BlendTowardWhite(main, 0.62);

        SecondaryHex = ToHex(secondary);
        ThirdHex = ToHex(third);
        SecondaryBrush = new SolidColorBrush(secondary);
        ThirdBrush = new SolidColorBrush(third);

        StatusMessage = $"Main を選択: {SelectedMain.DisplayName}";
    }

    private void SaveCustomTheme()
    {
        if (SelectedMain is null)
        {
            StatusMessage = "Main を選択してください。";
            return;
        }

        var nameJa = string.IsNullOrWhiteSpace(CustomNameJa) ? "カスタム" : CustomNameJa.Trim();
        var nameEn = string.IsNullOrWhiteSpace(CustomNameEn) ? "Custom" : CustomNameEn.Trim();

        // ここで、あなたの CreateThemeColor(nameJa, nameEn, MainHex, SecondaryHex, ThirdHex) を呼ぶ想定
        // 例: ThemeRepository.Add(CreateThemeColor(nameJa, nameEn, MainHex, SecondaryHex, ThirdHex));

        StatusMessage = $"追加しました: {nameJa} / {nameEn}  (Main={MainHex})";
    }

    // ---- Tailwind palette sample (expandable) ----
    private void LoadTailwindSample()
    {
        // まずは “明るい階調”中心：50/100/200（＋オプションで300/400）
        AddFamily("Slate", new[]
        {
            (50,  "#F8FAFC"), (100, "#F1F5F9"), (200, "#E2E8F0"), (300, "#CBD5E1"), (400, "#94A3B8")
        });
        AddFamily("Gray", new[]
        {
            (50,  "#F9FAFB"), (100, "#F3F4F6"), (200, "#E5E7EB"), (300, "#D1D5DB"), (400, "#9CA3AF")
        });
        AddFamily("Red", new[]
        {
            (50,  "#FEF2F2"), (100, "#FEE2E2"), (200, "#FECACA"), (300, "#FCA5A5"), (400, "#F87171")
        });
        AddFamily("Amber", new[]
        {
            (50,  "#FFFBEB"), (100, "#FEF3C7"), (200, "#FDE68A"), (300, "#FCD34D"), (400, "#FBBF24")
        });
        AddFamily("Green", new[]
        {
            (50,  "#F0FDF4"), (100, "#DCFCE7"), (200, "#BBF7D0"), (300, "#86EFAC"), (400, "#4ADE80")
        });
        AddFamily("Sky", new[]
        {
            (50,  "#F0F9FF"), (100, "#E0F2FE"), (200, "#BAE6FD"), (300, "#7DD3FC"), (400, "#38BDF8")
        });
        AddFamily("Blue", new[]
        {
            (50,  "#EFF6FF"), (100, "#DBEAFE"), (200, "#BFDBFE"), (300, "#93C5FD"), (400, "#60A5FA")
        });
        AddFamily("Violet", new[]
        {
            (50,  "#F5F3FF"), (100, "#EDE9FE"), (200, "#DDD6FE"), (300, "#C4B5FD"), (400, "#A78BFA")
        });
        AddFamily("Pink", new[]
        {
            (50,  "#FDF2F8"), (100, "#FCE7F3"), (200, "#FBCFE8"), (300, "#F9A8D4"), (400, "#F472B6")
        });
        AddFamily("Rose", new[]
        {
            (50,  "#FFF1F2"), (100, "#FFE4E6"), (200, "#FECDD3"), (300, "#FDA4AF"), (400, "#FB7185")
        });
    }

    private void AddFamily(string family, (int shade, string hex)[] shades)
    {
        foreach (var (shade, hex) in shades)
        {
            var sw = new ColorSwatch(family, shade, hex);
            AllSwatches.Add(sw);
        }
    }

    // ---- Color helpers ----
    private static Color ParseColor(string hex)
    {
        // #RRGGBB or #AARRGGBB
        hex = hex.Trim();
        if (hex.StartsWith("#")) hex = hex[1..];

        byte a = 255, r, g, b;
        if (hex.Length == 8)
        {
            a = byte.Parse(hex.Substring(0, 2), NumberStyles.HexNumber);
            r = byte.Parse(hex.Substring(2, 2), NumberStyles.HexNumber);
            g = byte.Parse(hex.Substring(4, 2), NumberStyles.HexNumber);
            b = byte.Parse(hex.Substring(6, 2), NumberStyles.HexNumber);
        }
        else if (hex.Length == 6)
        {
            r = byte.Parse(hex.Substring(0, 2), NumberStyles.HexNumber);
            g = byte.Parse(hex.Substring(2, 2), NumberStyles.HexNumber);
            b = byte.Parse(hex.Substring(4, 2), NumberStyles.HexNumber);
        }
        else
        {
            throw new FormatException($"Invalid hex: {hex}");
        }

        return Color.FromArgb(a, r, g, b);
    }

    private static string ToHex(Color c) => $"#{c.R:X2}{c.G:X2}{c.B:X2}";

    private static Color BlendTowardWhite(Color baseColor, double t)
    {
        // t: 0..1, larger => whiter
        t = Math.Clamp(t, 0, 1);
        byte Blend(byte v) => (byte)Math.Clamp((int)Math.Round(v + (255 - v) * t), 0, 255);

        return Color.FromRgb(
            Blend(baseColor.R),
            Blend(baseColor.G),
            Blend(baseColor.B));
    }

    // ---- INotifyPropertyChanged helper ----
    private bool Set<T>(ref T field, T value, [CallerMemberName] string? name = null)
    {
        if (Equals(field, value)) return false;
        field = value;
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        return true;
    }
}

// ---- Models ----
public sealed class ColorSwatch : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;

    public string Family { get; }
    public int Shade { get; }
    public string Hex { get; }
    public string DisplayName => $"{Family} {Shade}";
    public string Key => $"{Family}-{Shade}";
    public Brush Brush { get; }

    private bool _isSelected;
    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            if (_isSelected == value) return;
            _isSelected = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsSelected)));
        }
    }

    public ColorSwatch(string family, int shade, string hex)
    {
        Family = family;
        Shade = shade;
        Hex = hex;
        Brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
        Brush.Freeze();
    }
}

// ---- Simple RelayCommand ----
public sealed class RelayCommand : ICommand
{
    private readonly Action _execute;
    private readonly Func<bool>? _canExecute;

    public event EventHandler? CanExecuteChanged;
    public RelayCommand(Action execute, Func<bool>? canExecute = null)
    {
        _execute = execute;
        _canExecute = canExecute;
    }
    public bool CanExecute(object? parameter) => _canExecute?.Invoke() ?? true;
    public void Execute(object? parameter) => _execute();
    public void RaiseCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
}

public sealed class RelayCommand<T> : ICommand where T : class
{
    private readonly Action<T?> _execute;
    private readonly Func<T?, bool>? _canExecute;

    public event EventHandler? CanExecuteChanged;
    public RelayCommand(Action<T?> execute, Func<T?, bool>? canExecute = null)
    {
        _execute = execute;
        _canExecute = canExecute;
    }
    public bool CanExecute(object? parameter) => _canExecute?.Invoke(parameter as T) ?? true;
    public void Execute(object? parameter) => _execute(parameter as T);
    public void RaiseCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
}
