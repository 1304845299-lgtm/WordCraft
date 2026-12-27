using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace WordCraft
{
    public class CitationAuditWindow : Window
    {
        private List<CitationAuditItem> _items;
        private string _activeFilter;

        private readonly Func<List<CitationAuditItem>> _onRescan;
        private readonly Action<int, int> _onLocate;
        private readonly Action<int, int> _onLocateTarget;
        private readonly Func<List<CitationAuditItem>, int> _onApplyAll;
        private readonly Func<string, CitationAuditItem> _onCaptureNew;
        private readonly Action<CitationAuditItem> _onReplaceFromSelection;
        private readonly Func<int[]> _onPollWordSelection;

        private readonly Dictionary<CitationAuditItem, TextBlock> _targetPreviewBlocks = new Dictionary<CitationAuditItem, TextBlock>();
        private readonly Dictionary<CitationAuditItem, Button> _targetJumpButtons = new Dictionary<CitationAuditItem, Button>();
        private readonly Dictionary<CitationAuditItem, Border> _cardBorders = new Dictionary<CitationAuditItem, Border>();
        private readonly Dictionary<CitationAuditItem, Brush> _cardBaseBg = new Dictionary<CitationAuditItem, Brush>();
        private readonly Dictionary<CitationAuditItem, Brush> _cardBaseBd = new Dictionary<CitationAuditItem, Brush>();

        private DispatcherTimer _syncTimer;
        private int _lastPolledStart = -1;
        private int _lastPolledEnd = -1;
        private int _suppressSyncTicks;
        private CitationAuditItem _activeSyncedItem;

        private static readonly Brush BgBrush = new SolidColorBrush(Color.FromRgb(241, 245, 249));
        private static readonly Brush CardBrush = Brushes.White;
        private static readonly Brush WarnBgBrush = new SolidColorBrush(Color.FromRgb(255, 251, 235));
        private static readonly Brush WarnBorderBrush = new SolidColorBrush(Color.FromRgb(252, 211, 77));
        private static readonly Brush WarnTextBrush = new SolidColorBrush(Color.FromRgb(180, 83, 9));
        private static readonly Brush BorderBrushSoft = new SolidColorBrush(Color.FromRgb(226, 232, 240));
        private static readonly Brush AccentBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush HighlightBgBrush = new SolidColorBrush(Color.FromRgb(219, 234, 254));
        private static readonly Brush TextBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
        private static readonly Brush MutedBrush = new SolidColorBrush(Color.FromRgb(100, 116, 139));
        private static readonly Brush OkBgBrush = new SolidColorBrush(Color.FromRgb(240, 253, 244));
        private static readonly Brush OkBorderBrush = new SolidColorBrush(Color.FromRgb(187, 247, 208));
        private static readonly Brush OkTextBrush = new SolidColorBrush(Color.FromRgb(21, 128, 61));
        private static readonly Brush ConfirmedBgBrush = new SolidColorBrush(Color.FromRgb(239, 246, 255));
        private static readonly Brush ConfirmedBorderBrush = new SolidColorBrush(Color.FromRgb(147, 197, 253));
        private static readonly Brush DangerTextBrush = new SolidColorBrush(Color.FromRgb(185, 28, 28));

        private TextBlock _lblSummary;
        private TextBlock _lblStatus;
        private Button _btnApplyAll;
        private StackPanel _listPanel;
        private Button[] _filterBtns;
        private readonly string[] _filterKeys = new string[] { "all", "pending", "confirmed", "suspicious", "citation", "target", "bib", "figure", "table", "equation" };
        private readonly string[] _kindKeys = new string[] { "figure", "table", "equation", "bib" };

        public CitationAuditWindow(
            List<CitationAuditItem> initialItems,
            Func<List<CitationAuditItem>> onRescan,
            Action<int, int> onLocate,
            Action<int, int> onLocateTarget,
            Func<List<CitationAuditItem>, int> onApplyAll)
            : this(initialItems, onRescan, onLocate, onLocateTarget, onApplyAll, null, null, null)
        {
        }

        public CitationAuditWindow(
            List<CitationAuditItem> initialItems,
            Func<List<CitationAuditItem>> onRescan,
            Action<int, int> onLocate,
            Action<int, int> onLocateTarget,
            Func<List<CitationAuditItem>, int> onApplyAll,
            Func<string, CitationAuditItem> onCaptureNew,
            Action<CitationAuditItem> onReplaceFromSelection)
            : this(initialItems, onRescan, onLocate, onLocateTarget, onApplyAll, onCaptureNew, onReplaceFromSelection, null)
        {
        }

        public CitationAuditWindow(
            List<CitationAuditItem> initialItems,
            Func<List<CitationAuditItem>> onRescan,
            Action<int, int> onLocate,
            Action<int, int> onLocateTarget,
            Func<List<CitationAuditItem>, int> onApplyAll,
            Func<string, CitationAuditItem> onCaptureNew,
            Action<CitationAuditItem> onReplaceFromSelection,
            Func<int[]> onPollWordSelection)
        {
            _items = initialItems != null ? initialItems : new List<CitationAuditItem>();
            _activeFilter = "all";
            _onRescan = onRescan;
            _onLocate = onLocate;
            _onLocateTarget = onLocateTarget;
            _onApplyAll = onApplyAll;
            _onCaptureNew = onCaptureNew;
            _onReplaceFromSelection = onReplaceFromSelection;
            _onPollWordSelection = onPollWordSelection;

            Title = "WordCraft 编号与引用全量确认工作台 [Beta]（先确认/补充，再建立链接与改号）";
            Width = 940;
            Height = 620;
            MinWidth = 760;
            MinHeight = 480;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = BgBrush;
            Topmost = true;
            FontFamily = new FontFamily("Microsoft YaHei UI, Microsoft YaHei, Segoe UI");
            Resources.MergedDictionaries.Add(ThemeResources.GetThemeDictionary());

            BuildUi();
            RecomputeLiveMatches();
            UpdateFilterStyles();
            RebuildListUi();

            if (_onPollWordSelection != null)
            {
                _syncTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(400) };
                _syncTimer.Tick += delegate { PollWordSelectionSync(); };
                Loaded += delegate { _syncTimer.Start(); };
                Closed += delegate
                {
                    if (_syncTimer != null)
                    {
                        _syncTimer.Stop();
                        _syncTimer = null;
                    }
                };
            }
        }

        public static CitationAuditItem FindMatchingAuditItem(List<CitationAuditItem> items, int selStart, int selEnd)
        {
            if (items == null || items.Count == 0) return null;
            if (selEnd < selStart) { int tmp = selStart; selStart = selEnd; selEnd = tmp; }

            // Tier 1: Exact / overlapping span match (prefer narrowest span)
            CitationAuditItem bestExact = null;
            int bestSpanLen = int.MaxValue;
            for (int i = 0; i < items.Count; i++)
            {
                CitationAuditItem it = items[i];
                if (it == null || it.IsApplied) continue;
                bool hit = (selStart == selEnd)
                    ? (selStart >= it.RangeStart && selStart <= it.RangeEnd)
                    : (selStart <= it.RangeEnd && selEnd >= it.RangeStart);
                if (hit)
                {
                    int len = Math.Max(0, it.RangeEnd - it.RangeStart);
                    if (len < bestSpanLen)
                    {
                        bestSpanLen = len;
                        bestExact = it;
                    }
                }
            }
            if (bestExact != null) return bestExact;

            // Tier 2: Same-paragraph fallback (prefer target captions/equations over citations)
            CitationAuditItem bestTargetPara = null;
            CitationAuditItem bestCitePara = null;
            for (int i = 0; i < items.Count; i++)
            {
                CitationAuditItem it = items[i];
                if (it == null || it.IsApplied) continue;
                if (it.ParaStart < 0 || it.ParaEnd <= it.ParaStart) continue;
                if (selStart >= it.ParaStart && selStart < it.ParaEnd)
                {
                    if (it.ConfirmedRole == "target" && bestTargetPara == null) bestTargetPara = it;
                    else if (bestCitePara == null) bestCitePara = it;
                }
            }
            return bestTargetPara != null ? bestTargetPara : bestCitePara;
        }

        private void PollWordSelectionSync()
        {
            if (_onPollWordSelection == null) return;
            if (_suppressSyncTicks > 0)
            {
                _suppressSyncTicks--;
                return;
            }
            int[] bounds;
            try { bounds = _onPollWordSelection(); }
            catch { return; }
            if (bounds == null || bounds.Length < 2) return;

            int s = bounds[0];
            int e = bounds[1];
            if (s == _lastPolledStart && e == _lastPolledEnd) return;
            _lastPolledStart = s;
            _lastPolledEnd = e;

            CitationAuditItem match = FindMatchingAuditItem(_items, s, e);
            if (match == null || match == _activeSyncedItem) return;

            HighlightItemCard(match, true);
        }

        private void HighlightItemCard(CitationAuditItem target, bool announce)
        {
            // Restore previous card highlight
            if (_activeSyncedItem != null && _cardBorders.ContainsKey(_activeSyncedItem))
            {
                Border prev = _cardBorders[_activeSyncedItem];
                prev.BorderThickness = new Thickness(1);
                prev.BorderBrush = _cardBaseBd.ContainsKey(_activeSyncedItem) ? _cardBaseBd[_activeSyncedItem] : BorderBrushSoft;
                prev.Background = _cardBaseBg.ContainsKey(_activeSyncedItem) ? _cardBaseBg[_activeSyncedItem] : CardBrush;
            }

            _activeSyncedItem = target;
            if (target == null) return;

            // Ensure target is visible under active filter
            if (!MatchesFilter(target))
            {
                _activeFilter = "all";
                UpdateFilterStyles();
                RebuildListUi();
                return;
            }

            Border bd;
            if (_cardBorders.TryGetValue(target, out bd))
            {
                bd.BorderThickness = new Thickness(2);
                bd.BorderBrush = AccentBrush;
                bd.Background = HighlightBgBrush;
                try { bd.BringIntoView(); } catch { }
            }
            if (announce)
            {
                SetStatus("已自动定位到原文选区对应条目：" + (string.IsNullOrEmpty(target.RawText) ? target.ConfirmedNumber : target.RawText));
            }
        }

        private void BuildUi()
        {
            Grid root = new Grid { Margin = new Thickness(12) };
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            // Row 0: Summary + Rescan + Topmost
            DockPanel topBar = new DockPanel { Margin = new Thickness(0, 0, 0, 8) };
            StackPanel rightTop = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnRescan = MakeSecondaryButton("重新扫描", delegate { DoRescan(); });
            btnRescan.Margin = new Thickness(0, 0, 10, 0);
            rightTop.Children.Add(btnRescan);

            CheckBox chkTop = new CheckBox
            {
                Content = "窗口置顶",
                IsChecked = true,
                FontSize = 11,
                Foreground = MutedBrush,
                VerticalAlignment = VerticalAlignment.Center
            };
            chkTop.Checked += delegate { Topmost = true; };
            chkTop.Unchecked += delegate { Topmost = false; };
            rightTop.Children.Add(chkTop);
            DockPanel.SetDock(rightTop, Dock.Right);
            topBar.Children.Add(rightTop);

            Border sumBadge = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(219, 234, 254)),
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(10, 4, 10, 4),
                HorizontalAlignment = HorizontalAlignment.Left,
                VerticalAlignment = VerticalAlignment.Center
            };
            _lblSummary = new TextBlock
            {
                FontSize = 11.5,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush(Color.FromRgb(30, 64, 175))
            };
            sumBadge.Child = _lblSummary;
            topBar.Children.Add(sumBadge);
            Grid.SetRow(topBar, 0);
            root.Children.Add(topBar);

            // Row 1: Manual Word Selection Capture Bar
            Border capBar = new Border
            {
                Background = CardBrush,
                BorderBrush = BorderBrushSoft,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(10, 6, 10, 6),
                Margin = new Thickness(0, 0, 0, 8)
            };
            DockPanel capDp = new DockPanel();
            StackPanel capBtns = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnAddCite = MakePrimaryButton("+ 将光标所选区加入引用", delegate { DoCaptureNew("citation"); });
            btnAddCite.Padding = new Thickness(10, 3, 10, 3);
            btnAddCite.FontSize = 11;
            btnAddCite.Margin = new Thickness(0, 0, 6, 0);
            capBtns.Children.Add(btnAddCite);

            Button btnAddTarget = MakeSecondaryButton("+ 将光标所选区加入对象", delegate { DoCaptureNew("target"); });
            btnAddTarget.Padding = new Thickness(10, 3, 10, 3);
            btnAddTarget.FontSize = 11;
            btnAddTarget.Margin = new Thickness(0);
            capBtns.Children.Add(btnAddTarget);
            DockPanel.SetDock(capBtns, Dock.Right);
            capDp.Children.Add(capBtns);

            capDp.Children.Add(new TextBlock
            {
                Text = "漏识别或范围不准？先在 Word 中用鼠标框选对应文字，再点击加入：",
                FontSize = 11,
                Foreground = TextBrush,
                VerticalAlignment = VerticalAlignment.Center,
                TextTrimming = TextTrimming.CharacterEllipsis
            });
            capBar.Child = capDp;
            Grid.SetRow(capBar, 1);
            root.Children.Add(capBar);

            // Row 2: Filter Bar
            Border fBar = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(3),
                Margin = new Thickness(0, 0, 0, 8),
                HorizontalAlignment = HorizontalAlignment.Left
            };
            WrapPanel fRow = new WrapPanel();
            string[] fLabels = new string[] { "全部", "待确认", "已确认", "可疑", "正文引用", "被引用对象", "文献", "图", "表", "公式" };
            _filterBtns = new Button[fLabels.Length];
            for (int i = 0; i < fLabels.Length; i++)
            {
                string key = _filterKeys[i];
                Button b = new Button
                {
                    Content = fLabels[i],
                    Style = (Style)Resources["NavTabBtnStyle"],
                    Padding = new Thickness(9, 4, 9, 4),
                    Margin = new Thickness(1),
                    VerticalAlignment = VerticalAlignment.Center
                };
                b.Click += delegate
                {
                    _activeFilter = key;
                    UpdateFilterStyles();
                    RebuildListUi();
                };
                _filterBtns[i] = b;
                fRow.Children.Add(b);
            }
            fBar.Child = fRow;
            Grid.SetRow(fBar, 2);
            root.Children.Add(fBar);

            // Row 3: Scrollable List
            Border listFrame = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(248, 250, 252)),
                BorderBrush = BorderBrushSoft,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(8)
            };
            _listPanel = new StackPanel();
            ScrollViewer sv = new ScrollViewer
            {
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Content = _listPanel
            };
            listFrame.Child = sv;
            Grid.SetRow(listFrame, 3);
            root.Children.Add(listFrame);

            // Row 4: Bottom Actions
            DockPanel bottomBar = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
            StackPanel leftBtns = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnConfirmVisible = MakeSecondaryButton("全选当前项为已确认", delegate
            {
                int cnt = 0;
                for (int i = 0; i < _items.Count; i++)
                {
                    CitationAuditItem it = _items[i];
                    if (!it.IsApplied && MatchesFilter(it) && !it.IsUserConfirmed)
                    {
                        it.IsUserConfirmed = true;
                        cnt++;
                    }
                }
                RebuildListUi();
                SetStatus("已勾选 " + cnt + " 项为「已确认」");
            });
            btnConfirmVisible.Margin = new Thickness(0, 0, 6, 0);
            leftBtns.Children.Add(btnConfirmVisible);

            Button btnUnconfirmAll = MakeSecondaryButton("取消全部确认", delegate
            {
                for (int i = 0; i < _items.Count; i++)
                {
                    if (!_items[i].IsApplied) _items[i].IsUserConfirmed = false;
                }
                RebuildListUi();
                SetStatus("已取消所有未应用项的确认勾选");
            });
            btnUnconfirmAll.Margin = new Thickness(0, 0, 6, 0);
            leftBtns.Children.Add(btnUnconfirmAll);

            Button btnIgnoreMissing = MakeSecondaryButton("忽略缺失目标", delegate
            {
                int cnt = 0;
                for (int i = 0; i < _items.Count; i++)
                {
                    CitationAuditItem it = _items[i];
                    if (!it.IsApplied && it.ConfirmedRole == "citation" && !it.CanConvert)
                    {
                        it.ConfirmedRole = "ignore";
                        it.IsUserConfirmed = true;
                        cnt++;
                    }
                }
                RecomputeLiveMatches();
                RebuildListUi();
                SetStatus("已将 " + cnt + " 处缺失目标的引用标为忽略并确认");
            });
            leftBtns.Children.Add(btnIgnoreMissing);
            DockPanel.SetDock(leftBtns, Dock.Left);
            bottomBar.Children.Add(leftBtns);

            _btnApplyAll = MakePrimaryButton("应用已确认项 (0)", delegate { DoApplyAll(); });
            _btnApplyAll.HorizontalAlignment = HorizontalAlignment.Right;
            DockPanel.SetDock(_btnApplyAll, Dock.Right);
            bottomBar.Children.Add(_btnApplyAll);
            Grid.SetRow(bottomBar, 4);
            root.Children.Add(bottomBar);

            // Row 5: Status
            _lblStatus = new TextBlock
            {
                Text = "提示：在 Word 原文点击任意已识别的标号或题注段落，此处会自动跳转并高亮对应卡片。所有条目需勾选「确认」后才会修改文档。",
                FontSize = 11,
                Foreground = MutedBrush,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(2, 6, 0, 0)
            };
            Grid.SetRow(_lblStatus, 5);
            root.Children.Add(_lblStatus);

            Content = root;
        }

        private void UpdateFilterStyles()
        {
            for (int i = 0; i < _filterBtns.Length; i++)
            {
                _filterBtns[i].Style = (Style)Resources[_filterKeys[i] == _activeFilter ? "NavTabBtnActiveStyle" : "NavTabBtnStyle"];
            }
        }

        private void RecomputeLiveMatches()
        {
            Dictionary<string, Dictionary<string, CitationAuditItem>> targetMaps = new Dictionary<string, Dictionary<string, CitationAuditItem>>();
            targetMaps["figure"] = new Dictionary<string, CitationAuditItem>();
            targetMaps["table"] = new Dictionary<string, CitationAuditItem>();
            targetMaps["equation"] = new Dictionary<string, CitationAuditItem>();

            for (int i = 0; i < _items.Count; i++)
            {
                CitationAuditItem it = _items[i];
                if (it == null || it.ConfirmedRole != "target") continue;
                Dictionary<string, CitationAuditItem> km;
                if (!targetMaps.TryGetValue(it.Kind, out km)) continue;
                string key = WordService.NormalizeObjectNumberKey(string.IsNullOrEmpty(it.ConfirmedNumber) ? it.OriginalNumber : it.ConfirmedNumber);
                if (key.Length > 0 && !km.ContainsKey(key))
                {
                    km[key] = it;
                }
            }

            for (int i = 0; i < _items.Count; i++)
            {
                CitationAuditItem it = _items[i];
                if (it == null || it.IsApplied) continue;
                if (it.ConfirmedRole == "citation")
                {
                    if (it.Kind == "bib")
                    {
                        List<int> nums;
                        bool isRg;
                        if (WordService.ParseFakeBibCitationSpec(it.ConfirmedNumber, out nums, out isRg))
                        {
                            it.TargetNumbers = nums;
                            it.IsRangeGroup = isRg;
                            if (it.DetectedRole == "citation") it.CanConvert = true;
                        }
                        continue;
                    }

                    Dictionary<string, CitationAuditItem> km;
                    if (targetMaps.TryGetValue(it.Kind, out km))
                    {
                        string queryKey = WordService.NormalizeObjectNumberKey(string.IsNullOrEmpty(it.ConfirmedNumber) ? it.OriginalNumber : it.ConfirmedNumber);
                        CitationAuditItem matched;
                        string matchedKey;
                        bool viaSub;
                        if (WordService.TryResolveTargetObject(queryKey, km, out matched, out matchedKey, out viaSub))
                        {
                            it.CanConvert = true;
                            it.TargetRangeStart = matched.LabelStart >= 0 ? matched.LabelStart : matched.RangeStart;
                            it.TargetRangeEnd = matched.LabelEnd >= 0 ? matched.LabelEnd : matched.RangeEnd;
                            it.TargetPreview = string.IsNullOrEmpty(matched.FullParagraphText) ? matched.RawText : matched.FullParagraphText;
                            if (it.TargetPreview.Length > 68) it.TargetPreview = it.TargetPreview.Substring(0, 68) + "…";
                            if (viaSub) it.TargetPreview += "（按主编号匹配）";
                        }
                        else
                        {
                            it.CanConvert = false;
                            it.TargetRangeStart = -1;
                            it.TargetRangeEnd = -1;
                            it.TargetPreview = "未在当前列表中找到标号「" + queryKey + "」的被引用对象（可手动框选补充或修改标号）";
                        }
                    }
                }
                else
                {
                    it.TargetRangeStart = -1;
                    it.TargetRangeEnd = -1;
                }
            }
        }

        private void RefreshInlinePreviews()
        {
            foreach (KeyValuePair<CitationAuditItem, TextBlock> kv in _targetPreviewBlocks)
            {
                CitationAuditItem it = kv.Key;
                TextBlock tb = kv.Value;
                if (it.ConfirmedRole == "citation" && !string.IsNullOrEmpty(it.TargetPreview))
                {
                    tb.Text = "→ 将链接至：" + it.TargetPreview;
                    tb.Foreground = it.CanConvert ? AccentBrush : WarnTextBrush;
                    tb.Cursor = it.TargetRangeStart >= 0 ? Cursors.Hand : Cursors.Arrow;
                    tb.Visibility = Visibility.Visible;
                }
                else
                {
                    tb.Visibility = Visibility.Collapsed;
                }
            }
            foreach (KeyValuePair<CitationAuditItem, Button> kv in _targetJumpButtons)
            {
                CitationAuditItem it = kv.Key;
                kv.Value.Visibility = (it.ConfirmedRole == "citation" && it.TargetRangeStart >= 0) ? Visibility.Visible : Visibility.Collapsed;
            }
        }

        private void UpdateSummary()
        {
            int pending = 0;
            int confirmed = 0;
            int confCites = 0;
            int confTargets = 0;
            for (int i = 0; i < _items.Count; i++)
            {
                CitationAuditItem it = _items[i];
                if (it.IsApplied) continue;
                if (it.IsUserConfirmed)
                {
                    confirmed++;
                    if (it.ConfirmedRole == "citation") confCites++;
                    else if (it.ConfirmedRole == "target") confTargets++;
                }
                else
                {
                    pending++;
                }
            }
            if (_lblSummary != null)
            {
                _lblSummary.Text = string.Format("待确认 {0} 项 · 已确认 {1} 项（引用 {2} / 对象 {3}）", pending, confirmed, confCites, confTargets);
            }
            if (_filterBtns != null && _filterBtns.Length > 2)
            {
                _filterBtns[1].Content = pending > 0 ? string.Format("待确认 ({0})", pending) : "待确认";
                _filterBtns[2].Content = confirmed > 0 ? string.Format("已确认 ({0})", confirmed) : "已确认";
            }
            if (_btnApplyAll != null)
            {
                _btnApplyAll.Content = string.Format("应用已确认项 ({0})", confirmed);
                _btnApplyAll.IsEnabled = confirmed > 0;
            }
        }

        private void RebuildListUi()
        {
            _listPanel.Children.Clear();
            _targetPreviewBlocks.Clear();
            _targetJumpButtons.Clear();
            _cardBorders.Clear();
            _cardBaseBg.Clear();
            _cardBaseBd.Clear();
            int shown = 0;

            for (int i = 0; i < _items.Count; i++)
            {
                CitationAuditItem item = _items[i];
                if (!MatchesFilter(item)) continue;
                shown++;

                Brush baseBg = item.IsApplied ? OkBgBrush
                    : (item.IsUserConfirmed ? ConfirmedBgBrush
                    : (item.IsSuspicious ? WarnBgBrush : CardBrush));
                Brush baseBd = item.IsApplied ? OkBorderBrush
                    : (item.IsUserConfirmed ? ConfirmedBorderBrush
                    : (item.IsSuspicious ? WarnBorderBrush : BorderBrushSoft));

                bool isHighlighted = (item == _activeSyncedItem);
                Border card = new Border
                {
                    Background = isHighlighted ? HighlightBgBrush : baseBg,
                    BorderBrush = isHighlighted ? AccentBrush : baseBd,
                    BorderThickness = new Thickness(isHighlighted ? 2 : 1),
                    CornerRadius = new CornerRadius(8),
                    Padding = new Thickness(10, 8, 10, 8),
                    Margin = new Thickness(0, 0, 0, 6)
                };
                _cardBorders[item] = card;
                _cardBaseBg[item] = baseBg;
                _cardBaseBd[item] = baseBd;

                StackPanel stack = new StackPanel();
                CitationAuditItem captured = item;

                // Header Row
                DockPanel header = new DockPanel { Margin = new Thickness(0, 0, 0, 5) };
                StackPanel rightActs = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };

                Button btnRepSel = MakeSecondaryButton("将光标所选区加入", delegate { DoReplaceSelection(captured); });
                btnRepSel.ToolTip = "先在 Word 中框选正确文字，再点击将光标所选区覆盖本条位置与标号";
                btnRepSel.Padding = new Thickness(7, 2, 7, 2);
                btnRepSel.FontSize = 11;
                btnRepSel.Margin = new Thickness(0, 0, 4, 0);
                btnRepSel.IsEnabled = !item.IsApplied;
                rightActs.Children.Add(btnRepSel);

                Button btnLoc = MakeSecondaryButton("定位", delegate
                {
                    _suppressSyncTicks = 2;
                    if (_onLocate != null) _onLocate(captured.RangeStart, captured.RangeEnd);
                });
                btnLoc.Padding = new Thickness(7, 2, 7, 2);
                btnLoc.FontSize = 11;
                btnLoc.Margin = new Thickness(0, 0, 4, 0);
                rightActs.Children.Add(btnLoc);

                Button btnTgt = MakeSecondaryButton("看目标", delegate
                {
                    _suppressSyncTicks = 2;
                    if (_onLocateTarget != null && captured.TargetRangeStart >= 0)
                        _onLocateTarget(captured.TargetRangeStart, captured.TargetRangeEnd);
                });
                btnTgt.Padding = new Thickness(7, 2, 7, 2);
                btnTgt.FontSize = 11;
                btnTgt.Margin = new Thickness(0, 0, 4, 0);
                btnTgt.Visibility = (item.ConfirmedRole == "citation" && item.TargetRangeStart >= 0) ? Visibility.Visible : Visibility.Collapsed;
                _targetJumpButtons[item] = btnTgt;
                rightActs.Children.Add(btnTgt);

                Button btnDel = MakeSecondaryButton("删除", delegate { DoDeleteItem(captured); });
                btnDel.ToolTip = "从核对列表中移除此条目（不修改原文）";
                btnDel.Foreground = DangerTextBrush;
                btnDel.Padding = new Thickness(7, 2, 7, 2);
                btnDel.FontSize = 11;
                btnDel.Margin = new Thickness(0);
                rightActs.Children.Add(btnDel);

                DockPanel.SetDock(rightActs, Dock.Right);
                header.Children.Add(rightActs);

                WrapPanel leftInfo = new WrapPanel { VerticalAlignment = VerticalAlignment.Center };

                CheckBox chkConfirm = new CheckBox
                {
                    Content = "确认",
                    IsChecked = item.IsUserConfirmed,
                    IsEnabled = !item.IsApplied,
                    FontSize = 11,
                    FontWeight = item.IsUserConfirmed ? FontWeights.SemiBold : FontWeights.Normal,
                    Foreground = item.IsUserConfirmed ? AccentBrush : TextBrush,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(0, 0, 6, 0)
                };
                chkConfirm.Checked += delegate
                {
                    captured.IsUserConfirmed = true;
                    chkConfirm.FontWeight = FontWeights.SemiBold;
                    chkConfirm.Foreground = AccentBrush;
                    UpdateSummary();
                };
                chkConfirm.Unchecked += delegate
                {
                    captured.IsUserConfirmed = false;
                    chkConfirm.FontWeight = FontWeights.Normal;
                    chkConfirm.Foreground = TextBrush;
                    UpdateSummary();
                };
                leftInfo.Children.Add(chkConfirm);

                if (item.IsManual)
                {
                    leftInfo.Children.Add(new Border
                    {
                        Background = new SolidColorBrush(Color.FromRgb(219, 234, 254)),
                        CornerRadius = new CornerRadius(4),
                        Padding = new Thickness(5, 1, 5, 1),
                        Margin = new Thickness(0, 0, 5, 0),
                        VerticalAlignment = VerticalAlignment.Center,
                        Child = new TextBlock { Text = "手动", FontSize = 10, FontWeight = FontWeights.SemiBold, Foreground = AccentBrush }
                    });
                }
                else if (item.IsSuspicious && !item.IsApplied && item.ConfirmedRole != "ignore")
                {
                    leftInfo.Children.Add(new Border
                    {
                        Background = new SolidColorBrush(Color.FromRgb(254, 243, 199)),
                        BorderBrush = new SolidColorBrush(Color.FromRgb(245, 158, 11)),
                        BorderThickness = new Thickness(1),
                        CornerRadius = new CornerRadius(4),
                        Padding = new Thickness(5, 1, 5, 1),
                        Margin = new Thickness(0, 0, 5, 0),
                        VerticalAlignment = VerticalAlignment.Center,
                        Child = new TextBlock { Text = "可疑", FontSize = 10, FontWeight = FontWeights.SemiBold, Foreground = WarnTextBrush }
                    });
                }

                ComboBox cbKind = new ComboBox
                {
                    Width = 58,
                    FontSize = 11,
                    Margin = new Thickness(0, 0, 5, 0),
                    VerticalAlignment = VerticalAlignment.Center,
                    IsEnabled = !item.IsApplied
                };
                cbKind.Items.Add("图");
                cbKind.Items.Add("表");
                cbKind.Items.Add("公式");
                cbKind.Items.Add("文献");
                int kIdx = Array.IndexOf(_kindKeys, item.Kind);
                cbKind.SelectedIndex = kIdx >= 0 ? kIdx : 0;
                cbKind.SelectionChanged += delegate
                {
                    if (cbKind.SelectedIndex >= 0 && cbKind.SelectedIndex < _kindKeys.Length)
                    {
                        captured.Kind = _kindKeys[cbKind.SelectedIndex];
                        captured.IsUserConfirmed = true;
                        chkConfirm.IsChecked = true;
                        RecomputeLiveMatches();
                        RefreshInlinePreviews();
                        UpdateSummary();
                    }
                };
                leftInfo.Children.Add(cbKind);

                ComboBox cbRole = new ComboBox
                {
                    Width = 148,
                    FontSize = 11,
                    Margin = new Thickness(0, 0, 6, 0),
                    VerticalAlignment = VerticalAlignment.Center,
                    IsEnabled = !item.IsApplied
                };
                cbRole.Items.Add("正文引用（转交叉引用）");
                cbRole.Items.Add("被引用对象（题注/公式）");
                cbRole.Items.Add("忽略（不处理）");
                cbRole.SelectedIndex = item.ConfirmedRole == "target" ? 1 : (item.ConfirmedRole == "ignore" ? 2 : 0);
                cbRole.SelectionChanged += delegate
                {
                    captured.ConfirmedRole = cbRole.SelectedIndex == 1 ? "target" : (cbRole.SelectedIndex == 2 ? "ignore" : "citation");
                    captured.IsUserConfirmed = true;
                    chkConfirm.IsChecked = true;
                    RecomputeLiveMatches();
                    RefreshInlinePreviews();
                    UpdateSummary();
                };
                leftInfo.Children.Add(cbRole);

                leftInfo.Children.Add(new TextBlock { Text = "标号:", FontSize = 11, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 3, 0) });
                TextBox tbNum = new TextBox
                {
                    Text = item.ConfirmedNumber ?? "",
                    Width = 68,
                    FontSize = 11,
                    VerticalContentAlignment = VerticalAlignment.Center,
                    IsEnabled = !item.IsApplied,
                    Margin = new Thickness(0, 0, 6, 0)
                };
                tbNum.TextChanged += delegate
                {
                    captured.ConfirmedNumber = tbNum.Text.Trim();
                    captured.IsUserConfirmed = true;
                    chkConfirm.IsChecked = true;
                    RecomputeLiveMatches();
                    RefreshInlinePreviews();
                    UpdateSummary();
                };
                leftInfo.Children.Add(tbNum);

                if (item.IsApplied)
                {
                    leftInfo.Children.Add(new TextBlock { Text = "已应用", FontSize = 10.5, FontWeight = FontWeights.SemiBold, Foreground = OkTextBrush, VerticalAlignment = VerticalAlignment.Center });
                }
                header.Children.Add(leftInfo);
                stack.Children.Add(header);

                // Context text
                stack.Children.Add(new TextBlock
                {
                    Text = string.IsNullOrEmpty(item.ContextPreview) ? item.RawText : item.ContextPreview,
                    FontSize = 11,
                    Foreground = TextBrush,
                    TextWrapping = TextWrapping.Wrap,
                    Margin = new Thickness(2, 0, 2, 2)
                });

                if (!string.IsNullOrEmpty(item.SuspiciousReason) && !item.IsApplied)
                {
                    stack.Children.Add(new TextBlock
                    {
                        Text = "提示：" + item.SuspiciousReason,
                        FontSize = 10.5,
                        Foreground = WarnTextBrush,
                        TextWrapping = TextWrapping.Wrap,
                        Margin = new Thickness(2, 1, 2, 0)
                    });
                }

                TextBlock tp = new TextBlock
                {
                    Text = (item.ConfirmedRole == "citation" && !string.IsNullOrEmpty(item.TargetPreview)) ? ("→ 将链接至：" + item.TargetPreview) : "",
                    FontSize = 10.5,
                    Foreground = item.CanConvert ? AccentBrush : WarnTextBrush,
                    TextWrapping = TextWrapping.Wrap,
                    Cursor = item.TargetRangeStart >= 0 ? Cursors.Hand : Cursors.Arrow,
                    Margin = new Thickness(2, 1, 2, 0),
                    Visibility = (item.ConfirmedRole == "citation" && !string.IsNullOrEmpty(item.TargetPreview)) ? Visibility.Visible : Visibility.Collapsed
                };
                tp.MouseLeftButtonDown += delegate
                {
                    _suppressSyncTicks = 2;
                    if (_onLocateTarget != null && captured.TargetRangeStart >= 0)
                        _onLocateTarget(captured.TargetRangeStart, captured.TargetRangeEnd);
                };
                _targetPreviewBlocks[item] = tp;
                stack.Children.Add(tp);

                card.Child = stack;
                _listPanel.Children.Add(card);
            }

            if (shown == 0)
            {
                _listPanel.Children.Add(new TextBlock
                {
                    Text = "当前筛选下没有条目。",
                    FontSize = 12,
                    Foreground = MutedBrush,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(0, 36, 0, 0)
                });
            }
            UpdateSummary();

            if (_activeSyncedItem != null && _cardBorders.ContainsKey(_activeSyncedItem))
            {
                try { _cardBorders[_activeSyncedItem].BringIntoView(); } catch { }
            }
        }

        private bool MatchesFilter(CitationAuditItem it)
        {
            if (_activeFilter == "all") return true;
            if (_activeFilter == "pending") return !it.IsApplied && !it.IsUserConfirmed;
            if (_activeFilter == "confirmed") return !it.IsApplied && it.IsUserConfirmed;
            if (_activeFilter == "suspicious") return it.IsSuspicious && !it.IsApplied && it.ConfirmedRole != "ignore";
            if (_activeFilter == "citation") return it.ConfirmedRole == "citation";
            if (_activeFilter == "target") return it.ConfirmedRole == "target";
            return it.Kind == _activeFilter;
        }

        private void DoDeleteItem(CitationAuditItem item)
        {
            if (item == null) return;
            _items.Remove(item);
            if (_activeSyncedItem == item) _activeSyncedItem = null;
            RecomputeLiveMatches();
            RebuildListUi();
            SetStatus("已删除条目：" + (string.IsNullOrEmpty(item.RawText) ? item.ConfirmedNumber : item.RawText) + "（未修改原文）");
        }

        private void DoCaptureNew(string role)
        {
            if (_onCaptureNew == null)
            {
                SetStatus("当前模式不支持读取 Word 选区。");
                return;
            }
            try
            {
                CitationAuditItem added = _onCaptureNew(role);
                if (added == null) return;
                _items.Insert(0, added);
                _activeSyncedItem = added;
                RecomputeLiveMatches();
                if (_activeFilter != "all" && !MatchesFilter(added))
                {
                    _activeFilter = "all";
                    UpdateFilterStyles();
                }
                RebuildListUi();
                SetStatus("已将光标所选区加入" + (role == "target" ? "「被引用对象」" : "「正文引用」") + "：" + added.RawText);
            }
            catch (Exception ex)
            {
                SetStatus(ex.Message);
            }
        }

        private void DoReplaceSelection(CitationAuditItem item)
        {
            if (_onReplaceFromSelection == null)
            {
                SetStatus("当前模式不支持读取 Word 选区。");
                return;
            }
            try
            {
                _onReplaceFromSelection(item);
                _activeSyncedItem = item;
                RecomputeLiveMatches();
                RebuildListUi();
                SetStatus("已将光标所选区加入并更新本条：" + item.RawText);
            }
            catch (Exception ex)
            {
                SetStatus(ex.Message);
            }
        }

        private void DoApplyAll()
        {
            if (_onApplyAll == null) return;
            try
            {
                int cnt = _onApplyAll(_items);
                SetStatus("已应用 " + cnt + " 项用户确认结果（Ctrl+Z 可单步撤销）。未勾选确认的条目保持原样未改动。");
                if (_onRescan != null)
                {
                    _items = _onRescan() ?? new List<CitationAuditItem>();
                }
                _activeSyncedItem = null;
                RecomputeLiveMatches();
                RebuildListUi();
            }
            catch (Exception ex)
            {
                SetStatus("应用核对结果失败：" + ex.Message);
            }
        }

        private void DoRescan()
        {
            if (_onRescan == null) return;
            try
            {
                _items = _onRescan() ?? new List<CitationAuditItem>();
                _activeSyncedItem = null;
                RecomputeLiveMatches();
                RebuildListUi();
                SetStatus("已重新扫描：共 " + _items.Count + " 条（全部默认待确认，请勾选确认或用光标选区加入）");
            }
            catch (Exception ex)
            {
                SetStatus("重新扫描失败：" + ex.Message);
            }
        }

        private Button MakePrimaryButton(string text, RoutedEventHandler onClick)
        {
            Button b = new Button { Content = text, Style = (Style)Resources["PrimaryBtnStyle"], Padding = new Thickness(12, 5, 12, 5), VerticalAlignment = VerticalAlignment.Center };
            b.Click += onClick;
            return b;
        }

        private Button MakeSecondaryButton(string text, RoutedEventHandler onClick)
        {
            Button b = new Button { Content = text, Style = (Style)Resources["SecondaryBtnStyle"], Padding = new Thickness(10, 5, 10, 5), VerticalAlignment = VerticalAlignment.Center };
            b.Click += onClick;
            return b;
        }

        private void SetStatus(string msg)
        {
            if (_lblStatus != null) _lblStatus.Text = msg;
        }
    }
}
