using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Shapes;
using System.Windows.Threading;

namespace WordCraft
{
    public class CoverRulerWindow : Window
    {
        private readonly Func<double> _getPageWidthCm;
        private double _pageWidthCm;
        private readonly CoverBlockSpec _baseCoverSpec;
        private readonly Action<CoverBlockSpec, bool> _onApplyCover; // bool: true=insert new, false=update current
        private readonly Action<double, List<InlineTabSegment>, bool> _onApplyInlineTabs; // leftCm, segs, insertNew
        private readonly DispatcherTimer _widthSyncTimer;

        private int _mode; // 0=cover block, 1=inline tab stops
        private double _x1;
        private double _x2;
        private double _x3;
        private int _dragHandle; // -1=none, 0=x1, 1=x2, 2=x3, 99=tabLeft, >=100=tab index (idx=_dragHandle-100)
        private bool _updatingUi;

        private double _tabLeftCm;
        private List<InlineTabSegment> _tabSegments;

        // Visual palette
        private static readonly Brush BgBrush = new SolidColorBrush(Color.FromRgb(241, 245, 249));
        private static readonly Brush CardBrush = Brushes.White;
        private static readonly Brush BorderBrushSoft = new SolidColorBrush(Color.FromRgb(203, 213, 225));
        private static readonly Brush AccentBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush AccentDarkBrush = new SolidColorBrush(Color.FromRgb(30, 64, 175));
        private static readonly Brush AccentLightBrush = new SolidColorBrush(Color.FromRgb(219, 234, 254));
        private static readonly Brush TextBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
        private static readonly Brush MutedBrush = new SolidColorBrush(Color.FromRgb(100, 116, 139));
        private static readonly Brush TickBrush = new SolidColorBrush(Color.FromRgb(148, 163, 184));

        private const double RulerPadLeft = 24.0;
        private const double RulerPadRight = 24.0;

        // Controls
        private TextBlock _lblPageWidthBadge;
        private Button _btnModeCover;
        private Button _btnModeTabs;
        private CheckBox _chkTopmost;
        private Canvas _rulerCanvas;
        private UIElement _coverControlsPanel;
        private UIElement _tabsControlsPanel;

        // Cover mode controls
        private TextBox _tbX1;
        private TextBox _tbLabelW;
        private TextBox _tbLineW;
        private TextBox _tbRowH;
        private ComboBox _cbLabelAlign;
        private Canvas _previewCanvas;
        private TextBlock _lblStatus;

        // Inline tab mode controls
        private TextBox _tbTabLeftCm;
        private StackPanel _tabRowsPanel;

        public CoverRulerWindow(
            double pageWidthCm,
            int initialMode,
            CoverBlockSpec initialCover,
            Action<CoverBlockSpec, bool> onApplyCover,
            Action<double, List<InlineTabSegment>, bool> onApplyInlineTabs)
            : this(delegate() { return pageWidthCm; }, initialMode, initialCover, onApplyCover, onApplyInlineTabs)
        {
        }

        public CoverRulerWindow(
            Func<double> getPageWidthCm,
            int initialMode,
            CoverBlockSpec initialCover,
            Action<CoverBlockSpec, bool> onApplyCover,
            Action<double, List<InlineTabSegment>, bool> onApplyInlineTabs)
        {
            _getPageWidthCm = getPageWidthCm;
            double initW = 14.65;
            if (_getPageWidthCm != null)
            {
                try
                {
                    double probed = _getPageWidthCm();
                    if (probed >= 4.0 && probed <= 50.0) initW = probed;
                }
                catch { }
            }
            _pageWidthCm = initW;
            _baseCoverSpec = initialCover != null ? CloneCoverSpec(initialCover) : new CoverBlockSpec();
            _onApplyCover = onApplyCover;
            _onApplyInlineTabs = onApplyInlineTabs;
            _mode = initialMode == 1 ? 1 : 0;
            _dragHandle = -1;

            double initLabelW = _baseCoverSpec.LabelWidthCm > 0.5 ? _baseCoverSpec.LabelWidthCm : 3.6;
            double initLineW = _baseCoverSpec.UnderlineWidthCm > 0.5 ? _baseCoverSpec.UnderlineWidthCm : 6.5;
            double totalW = initLabelW + initLineW;
            double initX1 = _baseCoverSpec.LeftOffsetCm >= 0.0
                ? _baseCoverSpec.LeftOffsetCm
                : Math.Max(0.0, (_pageWidthCm - totalW) / 2.0);
            _x1 = initX1;
            _x2 = initX1 + initLabelW;
            _x3 = initX1 + totalW;
            ClampCoverRuler(ref _x1, ref _x2, ref _x3, _pageWidthCm);

            _tabLeftCm = 0.0;
            _tabSegments = new List<InlineTabSegment>();
            _tabSegments.Add(new InlineTabSegment("姓名：", Math.Min(_pageWidthCm * 0.45, 6.5), "   "));
            _tabSegments.Add(new InlineTabSegment("学号：", Math.Min(_pageWidthCm * 0.92, 13.5), ""));
            ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);

            Title = "WordCraft 可视化制表与封面标尺";
            Width = 720;
            Height = 470;
            MinWidth = 600;
            MinHeight = 420;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = BgBrush;
            Topmost = true;
            FontFamily = new FontFamily("Microsoft YaHei UI, Microsoft YaHei, Segoe UI");
            Resources.MergedDictionaries.Add(ThemeResources.GetThemeDictionary());

            BuildUi();
            SyncModeUi();
            RedrawRuler();

            _widthSyncTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(800) };
            _widthSyncTimer.Tick += delegate { RefreshPageWidthNow(); };
            _widthSyncTimer.Start();
            Activated += delegate { RefreshPageWidthNow(); };
            Closed += delegate { _widthSyncTimer.Stop(); };
        }

        public void RefreshPageWidthNow()
        {
            if (_getPageWidthCm == null || _dragHandle >= 0) return;
            double newW = _pageWidthCm;
            try
            {
                double probed = _getPageWidthCm();
                if (probed >= 4.0 && probed <= 50.0) newW = probed;
            }
            catch { return; }

            if (Math.Abs(newW - _pageWidthCm) > 0.02)
            {
                _pageWidthCm = newW;
                if (_lblPageWidthBadge != null)
                {
                    _lblPageWidthBadge.Text = string.Format("当前版心宽度：{0:0.00} cm", _pageWidthCm);
                }
                ClampCoverRuler(ref _x1, ref _x2, ref _x3, _pageWidthCm);
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncCoverNumbersToUi();
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
            }
        }

        public static void MoveTabGroupLeft(ref double leftCm, List<InlineTabSegment> segs, double newLeftCm, double pageW)
        {
            if (segs == null || segs.Count == 0) return;
            double pw = Math.Max(3.0, pageW);
            double totalSpan = Math.Max(1.0, segs[segs.Count - 1].EndCm - leftCm);
            double maxLeft = Math.Max(0.0, pw - totalSpan);
            double clampedLeft = Math.Max(0.0, Math.Min(maxLeft, newLeftCm));
            double delta = clampedLeft - leftCm;
            leftCm = Math.Round(clampedLeft, 2);
            for (int i = 0; i < segs.Count; i++)
            {
                segs[i].EndCm = Math.Round(segs[i].EndCm + delta, 2);
            }
            ClampTabStops(ref leftCm, segs, pw);
        }

        public static void ClampCoverRuler(ref double x1, ref double x2, ref double x3, double pageW)
        {
            double pw = Math.Max(5.0, pageW);
            double minLabel = 1.5;
            double minLine = 2.0;

            if (double.IsNaN(x1) || double.IsInfinity(x1)) x1 = 0.0;
            if (double.IsNaN(x2) || double.IsInfinity(x2)) x2 = x1 + 3.5;
            if (double.IsNaN(x3) || double.IsInfinity(x3)) x3 = x2 + 6.0;

            if (x1 < 0.0) x1 = 0.0;
            if (x1 > pw - minLabel - minLine) x1 = pw - minLabel - minLine;

            if (x2 < x1 + minLabel) x2 = x1 + minLabel;
            if (x2 > pw - minLine) x2 = pw - minLine;

            if (x3 < x2 + minLine) x3 = x2 + minLine;
            if (x3 > pw) x3 = pw;

            x1 = Math.Round(x1, 2);
            x2 = Math.Round(x2, 2);
            x3 = Math.Round(x3, 2);
        }

        public static void ClampTabStops(List<InlineTabSegment> segs, double pageW)
        {
            double zero = 0.0;
            ClampTabStops(ref zero, segs, pageW);
        }

        public static void ClampTabStops(ref double leftCm, List<InlineTabSegment> segs, double pageW)
        {
            if (segs == null || segs.Count == 0) return;
            double pw = Math.Max(3.0, pageW);
            double minFirstSpan = 1.0;
            double minGap = 0.8;

            if (double.IsNaN(leftCm) || double.IsInfinity(leftCm)) leftCm = 0.0;
            double maxLeft = Math.Max(0.0, pw - minFirstSpan - Math.Max(0, segs.Count - 1) * minGap);
            if (leftCm < 0.0) leftCm = 0.0;
            if (leftCm > maxLeft) leftCm = maxLeft;
            leftCm = Math.Round(leftCm, 2);

            for (int i = 0; i < segs.Count; i++)
            {
                if (segs[i] == null) segs[i] = new InlineTabSegment("", leftCm + 2.0, "");
                if (double.IsNaN(segs[i].EndCm) || double.IsInfinity(segs[i].EndCm)) segs[i].EndCm = leftCm + 2.0 + i * 2.0;
            }

            // Forward pass: enforce minimum first span & ascending gaps
            if (segs[0].EndCm < leftCm + minFirstSpan) segs[0].EndCm = leftCm + minFirstSpan;
            for (int i = 1; i < segs.Count; i++)
            {
                if (segs[i].EndCm < segs[i - 1].EndCm + minGap)
                {
                    segs[i].EndCm = segs[i - 1].EndCm + minGap;
                }
            }

            // Backward pass: enforce page width ceiling
            if (segs[segs.Count - 1].EndCm > pw) segs[segs.Count - 1].EndCm = pw;
            for (int i = segs.Count - 2; i >= 0; i--)
            {
                if (segs[i].EndCm > segs[i + 1].EndCm - minGap)
                {
                    segs[i].EndCm = segs[i + 1].EndCm - minGap;
                }
            }

            // Final floor & rounding
            for (int i = 0; i < segs.Count; i++)
            {
                double floor = leftCm + minFirstSpan + i * minGap;
                if (segs[i].EndCm < floor) segs[i].EndCm = Math.Min(pw, floor);
                if (segs[i].EndCm > pw) segs[i].EndCm = pw;
                segs[i].EndCm = Math.Round(segs[i].EndCm, 2);
            }
        }

        private static CoverBlockSpec CloneCoverSpec(CoverBlockSpec src)
        {
            CoverBlockSpec c = new CoverBlockSpec();
            c.Fields = new List<KeyValuePair<string, string>>();
            if (src.Fields != null)
            {
                for (int i = 0; i < src.Fields.Count; i++) c.Fields.Add(src.Fields[i]);
            }
            c.LabelAlign = src.LabelAlign;
            c.UnderlineWidthCm = src.UnderlineWidthCm;
            c.RowHeightCm = src.RowHeightCm;
            c.FontEa = src.FontEa;
            c.FontAscii = src.FontAscii;
            c.FontSizePt = src.FontSizePt;
            c.ValueCentered = src.ValueCentered;
            c.WithColon = src.WithColon;
            c.LeftOffsetCm = src.LeftOffsetCm;
            c.LabelWidthCm = src.LabelWidthCm;
            return c;
        }

        private double CmToCanvasX(double cm)
        {
            double w = _rulerCanvas.ActualWidth - RulerPadLeft - RulerPadRight;
            if (w <= 10.0) w = 640.0;
            return RulerPadLeft + (cm / _pageWidthCm) * w;
        }

        private double CanvasXToCm(double px)
        {
            double w = _rulerCanvas.ActualWidth - RulerPadLeft - RulerPadRight;
            if (w <= 10.0) w = 640.0;
            return ((px - RulerPadLeft) / w) * _pageWidthCm;
        }

        private void BuildUi()
        {
            Grid root = new Grid { Margin = new Thickness(12) };
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Top bar
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Ruler card
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) }); // Mode panel
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Status bar

            // Row 0: Mode switcher + page width badge + topmost toggle
            DockPanel topBar = new DockPanel { Margin = new Thickness(0, 0, 0, 8) };
            StackPanel rightInfo = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Border badge = new Border
            {
                Background = AccentLightBrush,
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(8, 3, 8, 3),
                Margin = new Thickness(0, 0, 10, 0)
            };
            _lblPageWidthBadge = new TextBlock
            {
                Text = string.Format("当前版心宽度：{0:0.00} cm", _pageWidthCm),
                FontSize = 11,
                Foreground = AccentDarkBrush,
                FontWeight = FontWeights.SemiBold
            };
            badge.Child = _lblPageWidthBadge;
            rightInfo.Children.Add(badge);

            _chkTopmost = new CheckBox
            {
                Content = "窗口置顶",
                IsChecked = true,
                FontSize = 11,
                Foreground = MutedBrush,
                VerticalAlignment = VerticalAlignment.Center
            };
            _chkTopmost.Checked += delegate { Topmost = true; };
            _chkTopmost.Unchecked += delegate { Topmost = false; };
            rightInfo.Children.Add(_chkTopmost);
            DockPanel.SetDock(rightInfo, Dock.Right);
            topBar.Children.Add(rightInfo);

            Border modeBg = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(3),
                HorizontalAlignment = HorizontalAlignment.Left
            };
            StackPanel modeBtns = new StackPanel { Orientation = Orientation.Horizontal };
            _btnModeCover = MakeModeButton("封面信息栏标尺", delegate { _mode = 0; SyncModeUi(); RedrawRuler(); });
            _btnModeTabs = MakeModeButton("行内下划线 / 制表标尺", delegate { _mode = 1; SyncModeUi(); RedrawRuler(); });
            modeBtns.Children.Add(_btnModeCover);
            modeBtns.Children.Add(_btnModeTabs);
            modeBg.Child = modeBtns;
            topBar.Children.Add(modeBg);
            Grid.SetRow(topBar, 0);
            root.Children.Add(topBar);

            // Row 1: Interactive Ruler Card
            Border rulerCard = MakeCard();
            rulerCard.Margin = new Thickness(0, 0, 0, 8);
            StackPanel rcInner = new StackPanel();
            rcInner.Children.Add(new TextBlock
            {
                Text = "拖动标尺上的蓝色滑块调整位置与线长（刻度单位：厘米 cm，0 = 左页边距）",
                FontSize = 11,
                Foreground = MutedBrush,
                Margin = new Thickness(2, 0, 0, 4)
            });

            _rulerCanvas = new Canvas
            {
                Height = 108,
                Background = new SolidColorBrush(Color.FromRgb(248, 250, 252)),
                ClipToBounds = true,
                Cursor = Cursors.Arrow
            };
            _rulerCanvas.SizeChanged += delegate { RedrawRuler(); };
            _rulerCanvas.MouseMove += OnRulerMouseMove;
            _rulerCanvas.MouseLeftButtonUp += OnRulerMouseUp;
            _rulerCanvas.LostMouseCapture += delegate { _dragHandle = -1; };

            Border canvasFrame = new Border
            {
                BorderBrush = BorderBrushSoft,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Child = _rulerCanvas
            };
            rcInner.Children.Add(canvasFrame);
            rulerCard.Child = rcInner;
            Grid.SetRow(rulerCard, 1);
            root.Children.Add(rulerCard);

            // Row 2: Mode-specific panels
            Grid modeHost = new Grid();
            _coverControlsPanel = BuildCoverControlsPanel();
            _tabsControlsPanel = BuildTabsControlsPanel();
            modeHost.Children.Add(_coverControlsPanel);
            modeHost.Children.Add(_tabsControlsPanel);
            Grid.SetRow(modeHost, 2);
            root.Children.Add(modeHost);

            // Row 3: Status bar
            _lblStatus = new TextBlock
            {
                Text = "提示：拖拽上方滑块可实时调整；点击「应用到当前封面栏」可直接修改光标所在的已有封面表。",
                FontSize = 11,
                Foreground = MutedBrush,
                Margin = new Thickness(2, 6, 0, 0)
            };
            Grid.SetRow(_lblStatus, 3);
            root.Children.Add(_lblStatus);

            Content = root;
        }

        private UIElement BuildCoverControlsPanel()
        {
            StackPanel sp = new StackPanel();

            // Live mini preview card
            Border prevCard = MakeCard();
            prevCard.Margin = new Thickness(0, 0, 0, 8);
            StackPanel pInner = new StackPanel();
            pInner.Children.Add(new TextBlock { Text = "实时排版预览（相对左/右页边距比例）", FontSize = 11, FontWeight = FontWeights.SemiBold, Foreground = TextBrush, Margin = new Thickness(0, 0, 0, 6) });
            _previewCanvas = new Canvas
            {
                Height = 68,
                Background = new SolidColorBrush(Color.FromRgb(255, 255, 255)),
                ClipToBounds = true
            };
            _previewCanvas.SizeChanged += delegate { RedrawCoverPreview(); };
            Border prevFrame = new Border
            {
                BorderBrush = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(5),
                Child = _previewCanvas
            };
            pInner.Children.Add(prevFrame);
            prevCard.Child = pInner;
            sp.Children.Add(prevCard);

            // Numeric & Action card
            Border ctrlCard = MakeCard();
            StackPanel cInner = new StackPanel();

            Grid ng = new Grid { Margin = new Thickness(0, 0, 0, 10) };
            for (int i = 0; i < 6; i++) ng.ColumnDefinitions.Add(new ColumnDefinition { Width = i == 5 ? GridLength.Auto : new GridLength(1, GridUnitType.Star) });

            _tbX1 = AddLabeledBox(ng, 0, "左偏移 X1 (cm)", _x1.ToString("0.00"), OnCoverNumericEdited);
            _tbLabelW = AddLabeledBox(ng, 1, "标签宽 X2-X1 (cm)", (_x2 - _x1).ToString("0.00"), OnCoverNumericEdited);
            _tbLineW = AddLabeledBox(ng, 2, "线长 X3-X2 (cm)", (_x3 - _x2).ToString("0.00"), OnCoverNumericEdited);
            _tbRowH = AddLabeledBox(ng, 3, "行高 (cm)", _baseCoverSpec.RowHeightCm.ToString("0.0"), null);

            StackPanel alW = new StackPanel { Margin = new Thickness(0, 0, 8, 0) };
            alW.Children.Add(new TextBlock { Text = "标签对齐", FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 0, 2) });
            _cbLabelAlign = new ComboBox { Height = 26 };
            _cbLabelAlign.Items.Add("分散对齐");
            _cbLabelAlign.Items.Add("右对齐");
            _cbLabelAlign.Items.Add("左对齐");
            _cbLabelAlign.SelectedIndex = _baseCoverSpec.LabelAlign == 2 ? 1 : (_baseCoverSpec.LabelAlign == 0 ? 2 : 0);
            _cbLabelAlign.SelectionChanged += delegate { if (!_updatingUi) RedrawCoverPreview(); };
            alW.Children.Add(_cbLabelAlign);
            Grid.SetColumn(alW, 4);
            ng.Children.Add(alW);

            Button btnCenter = MakeSecondaryButton("水平居中", delegate
            {
                double lw = _x2 - _x1;
                double uw = _x3 - _x2;
                double newX1 = Math.Max(0.0, (_pageWidthCm - (lw + uw)) / 2.0);
                _x1 = newX1;
                _x2 = newX1 + lw;
                _x3 = newX1 + lw + uw;
                ClampCoverRuler(ref _x1, ref _x2, ref _x3, _pageWidthCm);
                SyncCoverNumbersToUi();
                RedrawRuler();
                SetStatus(string.Format("已自动居中：左偏移 {0:0.00} cm", _x1));
            });
            btnCenter.VerticalAlignment = VerticalAlignment.Bottom;
            Grid.SetColumn(btnCenter, 5);
            ng.Children.Add(btnCenter);
            cInner.Children.Add(ng);

            WrapPanel btnRow = new WrapPanel();
            Button btnApplyCur = MakePrimaryButton("应用到当前封面栏", delegate
            {
                if (_onApplyCover == null) return;
                CoverBlockSpec spec = BuildCoverSpecFromRuler();
                _onApplyCover(spec, false);
                SetStatus(string.Format("已应用到当前封面栏（左偏移 {0:0.00} / 标签 {1:0.00} / 线长 {2:0.00} cm）", spec.LeftOffsetCm, spec.LabelWidthCm, spec.UnderlineWidthCm));
            });
            btnApplyCur.Margin = new Thickness(0, 0, 8, 0);
            btnRow.Children.Add(btnApplyCur);

            Button btnInsertNew = MakeSecondaryButton("按标尺插入新封面栏", delegate
            {
                if (_onApplyCover == null) return;
                CoverBlockSpec spec = BuildCoverSpecFromRuler();
                _onApplyCover(spec, true);
                SetStatus("已按当前标尺尺寸在光标处插入新封面信息栏");
            });
            btnRow.Children.Add(btnInsertNew);
            cInner.Children.Add(btnRow);

            ctrlCard.Child = cInner;
            sp.Children.Add(ctrlCard);
            return sp;
        }

        private UIElement BuildTabsControlsPanel()
        {
            Border card = MakeCard();
            StackPanel inner = new StackPanel();

            WrapPanel presets = new WrapPanel { Margin = new Thickness(0, 0, 0, 8) };
            presets.Children.Add(MakeChipButton("姓名：___ 学号：___", delegate
            {
                _tabLeftCm = 0.0;
                _tabSegments = new List<InlineTabSegment>();
                _tabSegments.Add(new InlineTabSegment("姓名：", Math.Min(_pageWidthCm * 0.45, 6.5), "   "));
                _tabSegments.Add(new InlineTabSegment("学号：", Math.Min(_pageWidthCm * 0.92, 13.5), ""));
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
            }));
            presets.Children.Add(MakeChipButton("____年__月__日", delegate
            {
                _tabLeftCm = 0.0;
                _tabSegments = new List<InlineTabSegment>();
                _tabSegments.Add(new InlineTabSegment("", 3.2, "年"));
                _tabSegments.Add(new InlineTabSegment("", 5.2, "月"));
                _tabSegments.Add(new InlineTabSegment("", 7.2, "日"));
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
            }));
            presets.Children.Add(MakeChipButton("单条下划线", delegate
            {
                _tabLeftCm = 0.0;
                _tabSegments = new List<InlineTabSegment>();
                _tabSegments.Add(new InlineTabSegment("", Math.Min(_pageWidthCm, 8.0), ""));
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
            }));
            presets.Children.Add(MakeChipButton("+ 添加区间", delegate
            {
                if (_tabSegments.Count >= 4) { SetStatus("最多支持 4 段行内下划线制表位"); return; }
                double last = _tabSegments.Count > 0 ? _tabSegments[_tabSegments.Count - 1].EndCm : _tabLeftCm + 2.0;
                _tabSegments.Add(new InlineTabSegment(" ", Math.Min(_pageWidthCm, last + 2.5), ""));
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
            }));
            presets.Children.Add(MakeChipButton("删末段", delegate
            {
                if (_tabSegments.Count <= 1) { SetStatus("至少需保留 1 段下划线"); return; }
                _tabSegments.RemoveAt(_tabSegments.Count - 1);
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
            }));
            inner.Children.Add(presets);

            StackPanel leftRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
            leftRow.Children.Add(new TextBlock { Text = "左起点 L (cm)：", FontSize = 11, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _tbTabLeftCm = new TextBox { Text = _tabLeftCm.ToString("0.00"), Width = 54, Height = 24, VerticalContentAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 10, 0) };
            _tbTabLeftCm.LostFocus += delegate
            {
                double v;
                if (double.TryParse(_tbTabLeftCm.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out v))
                {
                    MoveTabGroupLeft(ref _tabLeftCm, _tabSegments, v, _pageWidthCm);
                    SyncTabLeftToUi();
                    RebuildTabRowsUi();
                    RedrawRuler();
                }
            };
            leftRow.Children.Add(_tbTabLeftCm);
            leftRow.Children.Add(MakeSecondaryButton("水平居中", delegate
            {
                if (_tabSegments.Count == 0) return;
                double span = _tabSegments[_tabSegments.Count - 1].EndCm - _tabLeftCm;
                double newLeft = Math.Max(0.0, (_pageWidthCm - span) / 2.0);
                double delta = newLeft - _tabLeftCm;
                _tabLeftCm = newLeft;
                for (int i = 0; i < _tabSegments.Count; i++) _tabSegments[i].EndCm += delta;
                ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                SyncTabLeftToUi();
                RebuildTabRowsUi();
                RedrawRuler();
                SetStatus(string.Format("已自动居中：左起点 L = {0:0.00} cm", _tabLeftCm));
            }));
            inner.Children.Add(leftRow);

            _tabRowsPanel = new StackPanel { Margin = new Thickness(0, 0, 0, 10) };
            inner.Children.Add(_tabRowsPanel);
            RebuildTabRowsUi();

            WrapPanel actions = new WrapPanel();
            Button btnInsert = MakePrimaryButton("按标尺插入到光标处", delegate
            {
                if (_onApplyInlineTabs == null) return;
                _onApplyInlineTabs(_tabLeftCm, CloneTabSegments(_tabSegments), true);
                SetStatus(string.Format("已按标尺插入制表下划线（左起点 {0:0.00} cm，填字不跑偏）", _tabLeftCm));
            });
            btnInsert.Margin = new Thickness(0, 0, 8, 0);
            actions.Children.Add(btnInsert);

            actions.Children.Add(MakeSecondaryButton("仅更新当前行制表位", delegate
            {
                if (_onApplyInlineTabs == null) return;
                _onApplyInlineTabs(_tabLeftCm, CloneTabSegments(_tabSegments), false);
                SetStatus(string.Format("已将左起点 {0:0.00} cm 及制表位同步到当前段落", _tabLeftCm));
            }));
            inner.Children.Add(actions);

            card.Child = inner;
            ScrollViewer sv = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = card };
            return sv;
        }

        private List<InlineTabSegment> CloneTabSegments(List<InlineTabSegment> src)
        {
            List<InlineTabSegment> copy = new List<InlineTabSegment>();
            for (int i = 0; i < src.Count; i++)
            {
                copy.Add(new InlineTabSegment(src[i].Prefix, src[i].EndCm, src[i].Suffix));
            }
            return copy;
        }

        private void RebuildTabRowsUi()
        {
            if (_tabRowsPanel == null) return;
            _tabRowsPanel.Children.Clear();
            for (int i = 0; i < _tabSegments.Count; i++)
            {
                int idx = i;
                InlineTabSegment seg = _tabSegments[i];
                Grid rg = new Grid { Margin = new Thickness(0, 0, 0, 5) };
                rg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(56) });
                rg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
                rg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(86) });
                rg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

                TextBlock lbl = new TextBlock
                {
                    Text = "第 " + (idx + 1) + " 段",
                    FontSize = 11,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = AccentDarkBrush,
                    VerticalAlignment = VerticalAlignment.Center
                };
                Grid.SetColumn(lbl, 0);
                rg.Children.Add(lbl);

                StackPanel pW = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 6, 0) };
                pW.Children.Add(new TextBlock { Text = "前文字:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 3, 0) });
                TextBox tbP = new TextBox { Text = seg.Prefix, Width = 88, Height = 24, VerticalContentAlignment = VerticalAlignment.Center };
                tbP.TextChanged += delegate { _tabSegments[idx].Prefix = tbP.Text; RedrawRuler(); };
                pW.Children.Add(tbP);
                Grid.SetColumn(pW, 1);
                rg.Children.Add(pW);

                StackPanel eW = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 6, 0) };
                eW.Children.Add(new TextBlock { Text = "终点:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 3, 0) });
                TextBox tbE = new TextBox { Text = seg.EndCm.ToString("0.00"), Width = 46, Height = 24, VerticalContentAlignment = VerticalAlignment.Center };
                tbE.LostFocus += delegate
                {
                    double v;
                    if (double.TryParse(tbE.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out v))
                    {
                        _tabSegments[idx].EndCm = v;
                        ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                        SyncTabLeftToUi();
                        RebuildTabRowsUi();
                        RedrawRuler();
                    }
                };
                eW.Children.Add(tbE);
                Grid.SetColumn(eW, 2);
                rg.Children.Add(eW);

                StackPanel sW = new StackPanel { Orientation = Orientation.Horizontal };
                sW.Children.Add(new TextBlock { Text = "后文字:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 3, 0) });
                TextBox tbS = new TextBox { Text = seg.Suffix, Width = 88, Height = 24, VerticalContentAlignment = VerticalAlignment.Center };
                tbS.TextChanged += delegate { _tabSegments[idx].Suffix = tbS.Text; RedrawRuler(); };
                sW.Children.Add(tbS);
                Grid.SetColumn(sW, 3);
                rg.Children.Add(sW);

                _tabRowsPanel.Children.Add(rg);
            }
        }

        private void OnCoverNumericEdited()
        {
            if (_updatingUi) return;
            double x1 = ParseD(_tbX1.Text, _x1);
            double lw = ParseD(_tbLabelW.Text, _x2 - _x1);
            double uw = ParseD(_tbLineW.Text, _x3 - _x2);
            _x1 = x1;
            _x2 = x1 + lw;
            _x3 = _x2 + uw;
            ClampCoverRuler(ref _x1, ref _x2, ref _x3, _pageWidthCm);
            SyncCoverNumbersToUi();
            RedrawRuler();
        }

        private void SyncTabLeftToUi()
        {
            if (_tbTabLeftCm != null) _tbTabLeftCm.Text = _tabLeftCm.ToString("0.00");
        }

        private void SyncCoverNumbersToUi()
        {
            _updatingUi = true;
            try
            {
                if (_tbX1 != null) _tbX1.Text = _x1.ToString("0.00");
                if (_tbLabelW != null) _tbLabelW.Text = (_x2 - _x1).ToString("0.00");
                if (_tbLineW != null) _tbLineW.Text = (_x3 - _x2).ToString("0.00");
            }
            finally
            {
                _updatingUi = false;
            }
        }

        private CoverBlockSpec BuildCoverSpecFromRuler()
        {
            CoverBlockSpec spec = CloneCoverSpec(_baseCoverSpec);
            spec.LeftOffsetCm = Math.Round(_x1, 2);
            spec.LabelWidthCm = Math.Round(_x2 - _x1, 2);
            spec.UnderlineWidthCm = Math.Round(_x3 - _x2, 2);
            spec.RowHeightCm = Math.Max(0.6, Math.Min(3.0, ParseD(_tbRowH.Text, spec.RowHeightCm)));
            spec.LabelAlign = _cbLabelAlign.SelectedIndex == 1 ? 2 : (_cbLabelAlign.SelectedIndex == 2 ? 0 : 4);
            return spec;
        }

        private void SyncModeUi()
        {
            _btnModeCover.Style = (Style)Resources[_mode == 0 ? "NavTabBtnActiveStyle" : "NavTabBtnStyle"];
            _btnModeTabs.Style = (Style)Resources[_mode == 1 ? "NavTabBtnActiveStyle" : "NavTabBtnStyle"];

            _coverControlsPanel.Visibility = _mode == 0 ? Visibility.Visible : Visibility.Collapsed;
            _tabsControlsPanel.Visibility = _mode == 1 ? Visibility.Visible : Visibility.Collapsed;
        }

        private void RedrawRuler()
        {
            if (_rulerCanvas == null) return;
            _rulerCanvas.Children.Clear();

            double w = _rulerCanvas.ActualWidth;
            if (w < 60) return;

            double xStart = CmToCanvasX(0.0);
            double xEnd = CmToCanvasX(_pageWidthCm);

            // Base track line
            Line axis = new Line
            {
                X1 = xStart, Y1 = 36, X2 = xEnd, Y2 = 36,
                Stroke = TickBrush, StrokeThickness = 1
            };
            _rulerCanvas.Children.Add(axis);

            // Ticks every 0.5 cm (label every 2 cm on very wide paper so numbers never overlap)
            int labelStep = _pageWidthCm > 24.0 ? 2 : 1;
            int halfSteps = (int)Math.Floor(_pageWidthCm * 2.0 + 0.001);
            for (int hs = 0; hs <= halfSteps; hs++)
            {
                double cm = hs * 0.5;
                double px = CmToCanvasX(cm);
                bool major = (hs % 2 == 0);
                Line tick = new Line
                {
                    X1 = px, X2 = px,
                    Y1 = major ? 20 : 28,
                    Y2 = 36,
                    Stroke = major ? TextBrush : TickBrush,
                    StrokeThickness = major ? 1.2 : 0.8
                };
                _rulerCanvas.Children.Add(tick);
                if (major && ((int)cm % labelStep == 0))
                {
                    TextBlock num = new TextBlock
                    {
                        Text = ((int)cm).ToString(),
                        FontSize = 10,
                        Foreground = MutedBrush
                    };
                    Canvas.SetLeft(num, px - (cm >= 10 ? 6 : 3));
                    Canvas.SetTop(num, 4);
                    _rulerCanvas.Children.Add(num);
                }
            }

            if (_mode == 0)
            {
                double px1 = CmToCanvasX(_x1);
                double px2 = CmToCanvasX(_x2);
                double px3 = CmToCanvasX(_x3);

                // Label band [X1, X2]
                Rectangle lblBand = new Rectangle
                {
                    Width = Math.Max(4, px2 - px1),
                    Height = 32,
                    Fill = AccentLightBrush,
                    Stroke = AccentBrush,
                    StrokeThickness = 1,
                    RadiusX = 3, RadiusY = 3
                };
                Canvas.SetLeft(lblBand, px1);
                Canvas.SetTop(lblBand, 50);
                _rulerCanvas.Children.Add(lblBand);

                TextBlock lblTxt = new TextBlock
                {
                    Text = string.Format("标签 {0:0.0}cm", _x2 - _x1),
                    FontSize = 10.5,
                    Foreground = AccentDarkBrush,
                    FontWeight = FontWeights.SemiBold
                };
                Canvas.SetLeft(lblTxt, px1 + Math.Max(4, (px2 - px1) / 2.0 - 28));
                Canvas.SetTop(lblTxt, 58);
                _rulerCanvas.Children.Add(lblTxt);

                // Underline band [X2, X3]
                Rectangle lineBand = new Rectangle
                {
                    Width = Math.Max(4, px3 - px2),
                    Height = 32,
                    Fill = new SolidColorBrush(Color.FromRgb(241, 245, 249)),
                    Stroke = new SolidColorBrush(Color.FromRgb(148, 163, 184)),
                    StrokeThickness = 1,
                    RadiusX = 3, RadiusY = 3
                };
                Canvas.SetLeft(lineBand, px2);
                Canvas.SetTop(lineBand, 50);
                _rulerCanvas.Children.Add(lineBand);

                Line uLine = new Line
                {
                    X1 = px2 + 3, X2 = px3 - 3, Y1 = 79, Y2 = 79,
                    Stroke = AccentDarkBrush, StrokeThickness = 2.2
                };
                _rulerCanvas.Children.Add(uLine);

                TextBlock uwTxt = new TextBlock
                {
                    Text = string.Format("下划线 {0:0.0}cm", _x3 - _x2),
                    FontSize = 10.5,
                    Foreground = TextBrush,
                    FontWeight = FontWeights.SemiBold
                };
                Canvas.SetLeft(uwTxt, px2 + Math.Max(4, (px3 - px2) / 2.0 - 34));
                Canvas.SetTop(uwTxt, 56);
                _rulerCanvas.Children.Add(uwTxt);

                // 3 Draggable handles
                AddDragThumb(px1, 0, "X1", AccentBrush, string.Format("{0:0.0}", _x1));
                AddDragThumb(px2, 1, "X2", new SolidColorBrush(Color.FromRgb(14, 116, 144)), string.Format("{0:0.0}", _x2));
                AddDragThumb(px3, 2, "X3", AccentDarkBrush, string.Format("{0:0.0}", _x3));

                RedrawCoverPreview();
            }
            else
            {
                double pxPerCm = (w - RulerPadLeft - RulerPadRight) / _pageWidthCm;
                // Proportional font size matching Word's 12pt (0.423 cm per CJK char)
                double previewFontSize = Math.Max(8.5, Math.Min(14.5, 0.423 * pxPerCm));
                double bandTop = 52.0;
                double bandHeight = 28.0;
                double lineY = bandTop + bandHeight - 2.0;
                double textTop = bandTop + (bandHeight - previewFontSize) / 2.0 - 1.0;
                Size inf = new Size(double.PositiveInfinity, double.PositiveInfinity);

                double leftPx = CmToCanvasX(_tabLeftCm);
                AddDragThumb(leftPx, 99, "L", new SolidColorBrush(Color.FromRgb(14, 116, 144)), string.Format("{0:0.0}", _tabLeftCm));

                double prevEndPx = leftPx;
                for (int i = 0; i < _tabSegments.Count; i++)
                {
                    InlineTabSegment seg = _tabSegments[i];
                    double endPx = CmToCanvasX(seg.EndCm);
                    string pText = seg.Prefix ?? "";
                    double prefixW = 0.0;

                    if (pText.Length > 0)
                    {
                        TextBlock ptb = new TextBlock
                        {
                            Text = pText,
                            FontSize = previewFontSize,
                            Foreground = TextBrush
                        };
                        ptb.Measure(inf);
                        prefixW = ptb.DesiredSize.Width;
                        Canvas.SetLeft(ptb, prevEndPx);
                        Canvas.SetTop(ptb, textTop);
                        _rulerCanvas.Children.Add(ptb);
                    }

                    double lineStartPx = prevEndPx + prefixW;
                    double lineEndPx = Math.Max(lineStartPx + 4.0, endPx);
                    double bandW = lineEndPx - lineStartPx;
                    double lineCm = Math.Max(0.0, bandW / pxPerCm);

                    Rectangle lineBand = new Rectangle
                    {
                        Width = bandW,
                        Height = bandHeight,
                        Fill = new SolidColorBrush(Color.FromRgb(241, 245, 249)),
                        Stroke = new SolidColorBrush(Color.FromRgb(148, 163, 184)),
                        StrokeThickness = 1,
                        RadiusX = 3,
                        RadiusY = 3
                    };
                    Canvas.SetLeft(lineBand, lineStartPx);
                    Canvas.SetTop(lineBand, bandTop);
                    _rulerCanvas.Children.Add(lineBand);

                    Line segLine = new Line
                    {
                        X1 = lineStartPx + 2,
                        X2 = Math.Max(lineStartPx + 3, lineEndPx - 2),
                        Y1 = lineY, Y2 = lineY,
                        Stroke = AccentDarkBrush, StrokeThickness = 2.0
                    };
                    _rulerCanvas.Children.Add(segLine);

                    string lenLabel = bandW >= 78.0 ? string.Format("下划线 {0:0.1}cm", lineCm)
                        : (bandW >= 34.0 ? string.Format("{0:0.1}cm", lineCm) : "");
                    if (lenLabel.Length > 0)
                    {
                        TextBlock ltb = new TextBlock
                        {
                            Text = lenLabel,
                            FontSize = 10,
                            FontWeight = FontWeights.SemiBold,
                            Foreground = TextBrush
                        };
                        ltb.Measure(inf);
                        Canvas.SetLeft(ltb, lineStartPx + Math.Max(2, (bandW - ltb.DesiredSize.Width) / 2.0));
                        Canvas.SetTop(ltb, bandTop + 5);
                        _rulerCanvas.Children.Add(ltb);
                    }

                    AddDragThumb(endPx, 100 + i, "T" + (i + 1), AccentBrush, string.Format("{0:0.0}", seg.EndCm));

                    string sText = seg.Suffix ?? "";
                    double suffixW = 0.0;
                    if (sText.Length > 0)
                    {
                        TextBlock stb = new TextBlock
                        {
                            Text = sText,
                            FontSize = previewFontSize,
                            Foreground = TextBrush
                        };
                        stb.Measure(inf);
                        suffixW = stb.DesiredSize.Width;
                        Canvas.SetLeft(stb, endPx);
                        Canvas.SetTop(stb, textTop);
                        _rulerCanvas.Children.Add(stb);
                    }
                    prevEndPx = endPx + suffixW;
                }
            }
        }

        private void AddDragThumb(double px, int handleId, string tipPrefix, Brush fill, string valueLabel)
        {
            Grid g = new Grid { Width = 20, Height = 64, Cursor = Cursors.SizeWE, ToolTip = tipPrefix + " = " + valueLabel + " cm（拖动调整）" };
            Line guide = new Line
            {
                X1 = 10, X2 = 10, Y1 = 0, Y2 = 46,
                Stroke = fill, StrokeThickness = 1.5, StrokeDashArray = new DoubleCollection { 2, 2 }
            };
            g.Children.Add(guide);

            Border pill = new Border
            {
                Width = 18, Height = 18,
                CornerRadius = new CornerRadius(9),
                Background = fill,
                BorderBrush = Brushes.White,
                BorderThickness = new Thickness(1.5),
                VerticalAlignment = VerticalAlignment.Bottom,
                HorizontalAlignment = HorizontalAlignment.Center
            };
            pill.Child = new TextBlock
            {
                Text = tipPrefix,
                FontSize = 8,
                Foreground = Brushes.White,
                FontWeight = FontWeights.Bold,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center
            };
            g.Children.Add(pill);

            g.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
            {
                _dragHandle = handleId;
                _rulerCanvas.CaptureMouse();
                e.Handled = true;
            };

            Canvas.SetLeft(g, px - 10);
            Canvas.SetTop(g, 38);
            _rulerCanvas.Children.Add(g);
        }

        private void OnRulerMouseMove(object sender, MouseEventArgs e)
        {
            if (_dragHandle < 0) return;
            double px = e.GetPosition(_rulerCanvas).X;
            double cm = Math.Round(CanvasXToCm(px) * 10.0) / 10.0; // snap to 0.1 cm

            if (_mode == 0)
            {
                if (_dragHandle == 0)
                {
                    double totalW = _x3 - _x1;
                    double lw = _x2 - _x1;
                    double clampedX1 = Math.Max(0.0, Math.Min(Math.Max(0.0, _pageWidthCm - totalW), cm));
                    _x1 = clampedX1;
                    _x2 = clampedX1 + lw;
                    _x3 = clampedX1 + totalW;
                }
                else if (_dragHandle == 1)
                {
                    _x2 = cm;
                }
                else if (_dragHandle == 2)
                {
                    _x3 = cm;
                }
                ClampCoverRuler(ref _x1, ref _x2, ref _x3, _pageWidthCm);
                SyncCoverNumbersToUi();
                RedrawRuler();
            }
            else if (_dragHandle == 99)
            {
                MoveTabGroupLeft(ref _tabLeftCm, _tabSegments, cm, _pageWidthCm);
                SyncTabLeftToUi();
                RedrawRuler();
            }
            else if (_dragHandle >= 100)
            {
                int idx = _dragHandle - 100;
                if (idx >= 0 && idx < _tabSegments.Count)
                {
                    _tabSegments[idx].EndCm = cm;
                    ClampTabStops(ref _tabLeftCm, _tabSegments, _pageWidthCm);
                    SyncTabLeftToUi();
                    RedrawRuler();
                }
            }
        }

        private void OnRulerMouseUp(object sender, MouseButtonEventArgs e)
        {
            if (_dragHandle < 0) return;
            _dragHandle = -1;
            _rulerCanvas.ReleaseMouseCapture();
            if (_mode == 1) RebuildTabRowsUi();
        }

        private void RedrawCoverPreview()
        {
            if (_previewCanvas == null) return;
            _previewCanvas.Children.Clear();
            double w = _previewCanvas.ActualWidth;
            if (w < 60) return;

            double scaleW = w - RulerPadLeft - RulerPadRight;
            double px1 = RulerPadLeft + (_x1 / _pageWidthCm) * scaleW;
            double px2 = RulerPadLeft + (_x2 / _pageWidthCm) * scaleW;
            double px3 = RulerPadLeft + (_x3 / _pageWidthCm) * scaleW;
            int alignIdx = _cbLabelAlign != null ? _cbLabelAlign.SelectedIndex : 0; // 0=dist, 1=right, 2=left

            DrawPreviewRow(px1, px2, px3, 14, "学院", alignIdx);
            DrawPreviewRow(px1, px2, px3, 42, "指导教师", alignIdx);
        }

        private void DrawPreviewRow(double px1, double px2, double px3, double y, string rawLbl, int alignIdx)
        {
            string displayText = rawLbl + (_baseCoverSpec.WithColon ? "：" : "");
            double labelW = Math.Max(24.0, px2 - px1 - 4.0);

            if (alignIdx == 0 && displayText.Length > 1)
            {
                // True per-character distribution across [px1, px1 + labelW]
                TextBlock[] charBlocks = new TextBlock[displayText.Length];
                double[] charWidths = new double[displayText.Length];
                double sumW = 0.0;
                Size inf = new Size(double.PositiveInfinity, double.PositiveInfinity);
                for (int i = 0; i < displayText.Length; i++)
                {
                    TextBlock cb = new TextBlock
                    {
                        Text = displayText[i].ToString(),
                        FontSize = 12,
                        Foreground = TextBrush
                    };
                    cb.Measure(inf);
                    charBlocks[i] = cb;
                    charWidths[i] = cb.DesiredSize.Width;
                    sumW += charWidths[i];
                }
                double gap = Math.Max(0.0, (labelW - sumW) / (displayText.Length - 1));
                double curX = px1;
                for (int i = 0; i < charBlocks.Length; i++)
                {
                    Canvas.SetLeft(charBlocks[i], curX);
                    Canvas.SetTop(charBlocks[i], y);
                    _previewCanvas.Children.Add(charBlocks[i]);
                    curX += charWidths[i] + gap;
                }
            }
            else
            {
                TextBlock tb = new TextBlock
                {
                    Text = displayText,
                    FontSize = 12,
                    Foreground = TextBrush,
                    Width = labelW
                };
                if (alignIdx == 1) tb.TextAlignment = TextAlignment.Right;
                else tb.TextAlignment = TextAlignment.Left;

                Canvas.SetLeft(tb, px1);
                Canvas.SetTop(tb, y);
                _previewCanvas.Children.Add(tb);
            }

            Line uLine = new Line
            {
                X1 = px2, X2 = Math.Max(px2 + 8, px3),
                Y1 = y + 17, Y2 = y + 17,
                Stroke = TextBrush, StrokeThickness = 1.1
            };
            _previewCanvas.Children.Add(uLine);
        }

        private Border MakeCard()
        {
            return new Border
            {
                Background = CardBrush,
                BorderBrush = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(12, 10, 12, 10),
                Effect = new DropShadowEffect
                {
                    Color = Color.FromRgb(15, 23, 42),
                    BlurRadius = 10,
                    ShadowDepth = 1,
                    Opacity = 0.05
                }
            };
        }

        private Button MakeModeButton(string text, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                Style = (Style)Resources["NavTabBtnStyle"],
                Padding = new Thickness(12, 5, 12, 5),
                Margin = new Thickness(1),
                VerticalAlignment = VerticalAlignment.Center
            };
            b.Click += onClick;
            return b;
        }

        private Button MakePrimaryButton(string text, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                Style = (Style)Resources["PrimaryBtnStyle"],
                Padding = new Thickness(12, 5, 12, 5),
                VerticalAlignment = VerticalAlignment.Center
            };
            b.Click += onClick;
            return b;
        }

        private Button MakeSecondaryButton(string text, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                Style = (Style)Resources["SecondaryBtnStyle"],
                Padding = new Thickness(10, 5, 10, 5),
                VerticalAlignment = VerticalAlignment.Center
            };
            b.Click += onClick;
            return b;
        }

        private Button MakeChipButton(string text, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                Style = (Style)Resources["ChipBtnStyle"],
                Margin = new Thickness(0, 0, 5, 4),
                VerticalAlignment = VerticalAlignment.Center
            };
            b.Click += onClick;
            return b;
        }

        private TextBox AddLabeledBox(Grid grid, int col, string label, string value, Action onChanged)
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 0, 8, 0) };
            sp.Children.Add(new TextBlock { Text = label, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 0, 2) });
            TextBox tb = new TextBox
            {
                Text = value,
                Height = 26,
                VerticalContentAlignment = VerticalAlignment.Center
            };
            if (onChanged != null) tb.LostFocus += delegate { onChanged(); };
            sp.Children.Add(tb);
            Grid.SetColumn(sp, col);
            grid.Children.Add(sp);
            return tb;
        }

        private void SetStatus(string msg)
        {
            if (_lblStatus != null) _lblStatus.Text = msg;
        }

        private static double ParseD(string text, double fallback)
        {
            double v;
            if (double.TryParse((text ?? "").Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
            return fallback;
        }
    }
}
