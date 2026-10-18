// v2.3.2
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using Windows.Foundation;

namespace LeftHandDevice.Views;

/// <summary>
/// ComboBox の左右余白と幅。テーマ等は選択文言に追従、種別等は最長ラベルで外枠を固定する。
/// </summary>
internal static class CompactComboBoxHelper
{
    private const double GlyphColumnWidth = 20;
    private const double BorderThicknessTotal = 2;
    /// <summary>左右余白はスタイル未適用時も 12px で測る。</summary>
    private const double SidePadding = 12;
    private static readonly Thickness GlyphMargin = new(0, 0, 6, 0);
    private static readonly HashSet<ComboBox> FitToTextBoxes = [];
    private static readonly HashSet<ComboBox> FixedToLongestBoxes = [];
    private static readonly Dictionary<ComboBox, IReadOnlyList<string>> SharedLabelBoxes = [];
    private static readonly Dictionary<string, double> SharedWidthCache = [];
    private static readonly HashSet<ComboBox> Applying = [];

    // 閉じているときの実幅（選択文言追従の ComboBox 用）。ドロップダウンを開くと選択文字が
    // ポップアップ側へ移って自動幅の ComboBox が縮み、ポップアップ位置がずれるため、開いている間だけこの幅で固定する。
    private static readonly Dictionary<ComboBox, double> ClosedWidths = [];

    public static readonly string[] StepTypeLabels =
    [
        "キーボード",
        "マウス座標",
        "アプリ起動",
        "待機",
        "無効",
        "シャットダウン",
        "再起動",
        "スリープ"
    ];

    public static void Attach(params ComboBox[] boxes)
    {
        foreach (ComboBox box in boxes)
        {
            if (box.IsLoaded)
                ApplyCompactInner(box);
            box.Loaded += OnCompactLoaded;
            box.SizeChanged += OnCompactSizeChanged;
            box.SelectionChanged += OnCompactSelectionChanged;
        }
    }

    /// <summary>
    /// 選択中の文言に合わせて ComboBox 幅を伸縮させる（テーマ ComboBox 用）。
    /// </summary>
    public static void AttachFitToSelectedText(ComboBox box)
    {
        FitToTextBoxes.Add(box);
        box.Loaded += OnFitLoaded;
        box.SizeChanged += OnFitSizeChanged;
        box.SelectionChanged += OnFitSelectionChanged;
        box.ActualThemeChanged += OnFitActualThemeChanged;
        box.DropDownOpened += OnFitDropDownOpened;
        box.DropDownClosed += OnFitDropDownClosed;
        if (box.IsLoaded)
            FitWidthToSelectedText(box);
    }

    public static void RefreshFitToSelectedText(ComboBox box)
    {
        if (FitToTextBoxes.Contains(box))
            FitWidthToSelectedText(box);
    }

    /// <summary>
    /// 指定ラベル集合の最長幅で外枠を固定する。選択中の文字では縮めない。
    /// </summary>
    public static void AttachFixedToSharedLabels(ComboBox box, IReadOnlyList<string> labels)
    {
        SharedLabelBoxes[box] = labels;
        FixedToLongestBoxes.Add(box);
        LockSharedOuterWidth(box, labels);
        box.Loaded += OnSharedLoaded;
        box.SizeChanged += OnSharedSizeChanged;
        box.SelectionChanged += OnSharedSelectionChanged;
        box.ActualThemeChanged += OnSharedActualThemeChanged;
    }

    /// <summary>
    /// 項目のうち最も長い文字列で幅を固定する。選択変更では縮めない。
    /// </summary>
    public static void AttachFixedToLongestItem(ComboBox box)
    {
        FixedToLongestBoxes.Add(box);
        LockLongestItemOuterWidth(box);
        box.Loaded += OnFixedLoaded;
        box.SizeChanged += OnFixedSizeChanged;
        box.SelectionChanged += OnFixedSelectionChanged;
        box.ActualThemeChanged += OnFixedActualThemeChanged;
    }

    public static void RefreshFixedWidth(ComboBox box)
    {
        if (FixedToLongestBoxes.Contains(box))
            LockLongestItemOuterWidth(box);
    }

    private static void OnCompactLoaded(object sender, RoutedEventArgs e)
    {
        if (sender is ComboBox box)
            ApplyCompactInner(box);
    }

    private static void OnCompactSizeChanged(object sender, SizeChangedEventArgs e)
    {
        if (sender is ComboBox box)
            ApplyCompactInner(box);
    }

    private static void OnCompactSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (sender is ComboBox box)
            ApplyCompactInner(box);
    }

    private static void OnFitLoaded(object sender, RoutedEventArgs e)
    {
        if (sender is ComboBox box)
            FitWidthToSelectedText(box);
    }

    private static void OnFitSizeChanged(object sender, SizeChangedEventArgs e)
    {
        if (sender is ComboBox box)
        {
            // 開いている間の縮んだ幅は記録しない（閉じた状態の幅だけを固定用に覚える）
            if (!box.IsDropDownOpen)
                ClosedWidths[box] = e.NewSize.Width;
            ApplyCompactInner(box);
        }
    }

    private static void OnFitDropDownOpened(object? sender, object e)
    {
        if (sender is ComboBox box && ClosedWidths.TryGetValue(box, out double width) && width > 0)
            box.Width = width;
    }

    private static void OnFitDropDownClosed(object? sender, object e)
    {
        // 閉じたら固定を解除し、新しい選択文字の自然な幅に戻す
        if (sender is ComboBox box)
            FitWidthToSelectedText(box);
    }

    private static void OnFitSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (sender is ComboBox box)
            FitWidthToSelectedText(box);
    }

    private static void OnFitActualThemeChanged(FrameworkElement sender, object args)
    {
        if (sender is ComboBox box)
            FitWidthToSelectedText(box);
    }

    private static void OnSharedLoaded(object sender, RoutedEventArgs e)
    {
        if (sender is ComboBox box && SharedLabelBoxes.TryGetValue(box, out var labels))
            LockSharedOuterWidth(box, labels);
    }

    private static void OnSharedSizeChanged(object sender, SizeChangedEventArgs e)
    {
        if (sender is ComboBox box && SharedLabelBoxes.TryGetValue(box, out var labels))
            LockSharedOuterWidth(box, labels);
    }

    private static void OnSharedSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (sender is ComboBox box && SharedLabelBoxes.TryGetValue(box, out var labels))
            LockSharedOuterWidth(box, labels);
    }

    private static void OnSharedActualThemeChanged(FrameworkElement sender, object args)
    {
        if (sender is ComboBox box && SharedLabelBoxes.TryGetValue(box, out var labels))
        {
            SharedWidthCache.Remove(SharedKey(labels));
            LockSharedOuterWidth(box, labels);
        }
    }

    private static string SharedKey(IReadOnlyList<string> labels)
        => string.Join("\u001f", labels);

    private static void LockSharedOuterWidth(ComboBox box, IReadOnlyList<string> labels)
    {
        string key = SharedKey(labels);
        if (!SharedWidthCache.TryGetValue(key, out double width))
        {
            double maxContent = MeasureMaxLabelWidth(box, labels);
            if (maxContent <= 0)
                return;

            width = ComputeLockedWidth(maxContent);
            SharedWidthCache[key] = width;
        }

        ApplyLockedOuterWidth(box, width);
    }

    private static void OnFixedLoaded(object sender, RoutedEventArgs e)
    {
        if (sender is ComboBox box)
            LockLongestItemOuterWidth(box);
    }

    private static void OnFixedSizeChanged(object sender, SizeChangedEventArgs e)
    {
        if (sender is ComboBox box)
            LockLongestItemOuterWidth(box);
    }

    private static void OnFixedSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (sender is ComboBox box)
            LockLongestItemOuterWidth(box);
    }

    private static void OnFixedActualThemeChanged(FrameworkElement sender, object args)
    {
        if (sender is ComboBox box)
            LockLongestItemOuterWidth(box);
    }

    private static string GetItemDisplayText(object? item)
    {
        if (item is ComboBoxItem cbi)
            return cbi.Content?.ToString() ?? "";
        return item?.ToString() ?? "";
    }

    private static double MeasureTextWidth(ComboBox box, string text)
    {
        var measureBlock = new TextBlock
        {
            Text = text,
            FontSize = box.FontSize,
            FontFamily = box.FontFamily,
            FontWeight = box.FontWeight,
            FontStyle = box.FontStyle,
            FontStretch = box.FontStretch
        };
        measureBlock.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        return measureBlock.DesiredSize.Width;
    }

    private static double MeasureMaxLabelWidth(ComboBox box, IEnumerable<string> labels)
    {
        double maxContent = 0;
        foreach (string label in labels)
        {
            if (string.IsNullOrEmpty(label))
                continue;
            maxContent = Math.Max(maxContent, MeasureTextWidth(box, label));
        }

        return maxContent;
    }

    private static double ComputeLockedWidth(double contentWidth)
    {
        return Math.Ceiling(
            contentWidth
            + SidePadding
            + SidePadding
            + GlyphColumnWidth
            + GlyphMargin.Right
            + BorderThicknessTotal);
    }

    private static void ApplyLockedOuterWidth(ComboBox box, double newWidth)
    {
        if (double.IsNaN(box.Width) || Math.Abs(box.Width - newWidth) > 0.5)
            box.Width = newWidth;
        if (Math.Abs(box.MinWidth - newWidth) > 0.5)
            box.MinWidth = newWidth;
        if (Math.Abs(box.MaxWidth - newWidth) > 0.5)
            box.MaxWidth = newWidth;

        ApplyFixedInnerLayout(box);
    }

    private static void FitWidthToSelectedText(ComboBox box)
    {
        // 開いている間は幅固定中。選択変更はここで処理せず、DropDownClosed で合わせ直す
        if (box.IsDropDownOpen)
            return;

        // 幅は固定しない（Width を解除 = 自動）。ApplyCompactInner で内容列を Auto にしているため、
        // ComboBox は「選択中テキスト + 左右余白 + 矢印列」の自然な幅になる。
        // ツリー外の TextBlock で文字幅を測って Width を固定すると、
        // テーマ切替後の実寸とずれて「システムの設定に従う」が見切れることがあった。
        box.ClearValue(FrameworkElement.WidthProperty);
        box.MinWidth = 0;
        box.ClearValue(FrameworkElement.MaxWidthProperty);
        ApplyCompactInner(box);
        box.InvalidateMeasure();
    }

    private static void LockLongestItemOuterWidth(ComboBox box)
    {
        double maxContent = 0;
        foreach (object item in box.Items)
        {
            string text = GetItemDisplayText(item);
            if (string.IsNullOrEmpty(text))
                continue;
            maxContent = Math.Max(maxContent, MeasureTextWidth(box, text));
        }

        if (maxContent <= 0)
            return;

        ApplyLockedOuterWidth(box, ComputeLockedWidth(maxContent));
    }

    /// <summary>
    /// 選択文言に追従する Combo。内容列 Auto で文字の直後に矢印を置く。
    /// </summary>
    private static void ApplyCompactInner(ComboBox box)
    {
        if (FixedToLongestBoxes.Contains(box))
        {
            ApplyFixedInnerLayout(box);
            return;
        }

        if (!Applying.Add(box))
            return;

        try
        {
            EnsureTemplate(box);

            if (FindDescendant(box, "DropDownGlyph") is FrameworkElement glyph)
                glyph.Margin = GlyphMargin;

            if (FitToTextBoxes.Contains(box)
                && FindDescendant(box, "ContentPresenter") is FrameworkElement content)
            {
                content.HorizontalAlignment = HorizontalAlignment.Left;
                content.Margin = new Thickness(
                    SidePadding,
                    box.Padding.Top,
                    SidePadding,
                    box.Padding.Bottom);
            }

            if (FindDescendant(box, "LayoutRoot") is Grid { ColumnDefinitions.Count: >= 2 } layoutRoot)
            {
                if (layoutRoot.ColumnDefinitions[0].Width != GridLength.Auto)
                    layoutRoot.ColumnDefinitions[0].Width = GridLength.Auto;
                GridLength glyphCol = new(GlyphColumnWidth);
                if (layoutRoot.ColumnDefinitions[1].Width != glyphCol)
                    layoutRoot.ColumnDefinitions[1].Width = glyphCol;
            }
        }
        finally
        {
            Applying.Remove(box);
        }
    }

    /// <summary>
    /// 外枠は固定幅。内側の文字列列は * にして、短い選択でも枠が縮まない。
    /// </summary>
    private static void ApplyFixedInnerLayout(ComboBox box)
    {
        if (!Applying.Add(box))
            return;

        try
        {
            EnsureTemplate(box);

            if (FindDescendant(box, "DropDownGlyph") is FrameworkElement glyph)
                glyph.Margin = GlyphMargin;

            if (FindDescendant(box, "ContentPresenter") is FrameworkElement content)
            {
                content.HorizontalAlignment = HorizontalAlignment.Left;
                content.Margin = new Thickness(
                    SidePadding,
                    box.Padding.Top,
                    SidePadding,
                    box.Padding.Bottom);
            }

            if (FindDescendant(box, "LayoutRoot") is Grid { ColumnDefinitions.Count: >= 2 } layoutRoot)
            {
                GridLength star = new(1, GridUnitType.Star);
                if (layoutRoot.ColumnDefinitions[0].Width != star)
                    layoutRoot.ColumnDefinitions[0].Width = star;
                GridLength glyphCol = new(GlyphColumnWidth);
                if (layoutRoot.ColumnDefinitions[1].Width != glyphCol)
                    layoutRoot.ColumnDefinitions[1].Width = glyphCol;
            }
        }
        finally
        {
            Applying.Remove(box);
        }
    }

    private static void EnsureTemplate(ComboBox box)
    {
        if (FindDescendant(box, "LayoutRoot") == null)
            box.ApplyTemplate();
    }

    private static FrameworkElement? FindDescendant(DependencyObject parent, string name)
    {
        int count = VisualTreeHelper.GetChildrenCount(parent);
        for (int i = 0; i < count; i++)
        {
            DependencyObject child = VisualTreeHelper.GetChild(parent, i);
            if (child is FrameworkElement { Name: { } childName } fe && childName == name)
                return fe;

            FrameworkElement? nested = FindDescendant(child, name);
            if (nested != null)
                return nested;
        }

        return null;
    }
}
