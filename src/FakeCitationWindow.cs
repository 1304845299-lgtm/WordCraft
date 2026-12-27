using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;

namespace WordCraft
{
    public class FakeCitationWindow : Window
    {
        private List<FakeCitationItem> _items;
        private readonly Dictionary<FakeCitationItem, bool> _checkedMap;
        private string _activeFilter; // "all" | "bib" | "figure" | "table" | "equation"

        private readonly Func<List<FakeCitationItem>> _onRescan;
        private readonly Action<FakeCitationItem> _onLocate;
        private readonly Action<FakeCitationItem> _onLocateTarget;
        private readonly Func<FakeCitationItem, int> _onConvertOne; // returns offsetDelta
        private readonly Func<List<FakeCitationItem>, int> _onConvertBatch;

        private static readonly Brush BgBrush = new SolidColorBrush(Color.FromRgb(241, 245, 249));
        private static readonly Brush CardBrush = Brushes.White;
        private static readonly Brush BorderBrushSoft = new SolidColorBrush(Color.FromRgb(226, 232, 240));
        private static readonly Brush AccentBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush TextBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
        private static readonly Brush MutedBrush = new SolidColorBrush(Color.FromRgb(100, 116, 139));
        private static readonly Brush WarnTextBrush = new SolidColorBrush(Color.FromRgb(180, 83, 9));
        private static readonly Brush OkTextBrush = new SolidColorBrush(Color.FromRgb(21, 128, 61));

        private TextBlock _lblSummary;
        private TextBlock _lblStatus;
        private Button _btnBatchConvert;
        private StackPanel _listPanel;
        private Button[] _filterBtns;
        private readonly string[] _filterKeys = new string[] { "all", "bib", "figure", "table", "equation" };

        public FakeCitationWindow(
            List<FakeCitationItem> initialItems,
            Func<List<FakeCitationItem>> onRescan,
            Action<FakeCitationItem> onLocate,
            Func<FakeCitationItem, int> onConvertOne,
            Func<List<FakeCitationItem>, int> onConvertBatch)
            : this(initialItems, onRescan, onLocate, null, onConvertOne, onConvertBatch)
        {
        }

        public FakeCitationWindow(
            List<FakeCitationItem> initialItems,
            Func<List<FakeCitationItem>> onRescan,
            Action<FakeCitationItem> onLocate,
            Action<FakeCitationItem> onLocateTarget,
            Func<FakeCitationItem, int> onConvertOne,
            Func<List<FakeCitationItem>, int> onConvertBatch)
        {
            _items = initialItems != null ? initialItems : new List<FakeCitationItem>();
            _checkedMap = new Dictionary<FakeCitationItem, bool>();
            _activeFilter = "all";
            _onRescan = onRescan;
            _onLocate = onLocate;
            _onLocateTarget = onLocateTarget;
            _onConvertOne = onConvertOne;
            _onConvertBatch = onConvertBatch;

            InitDefaultChecks();

            Title = "WordCraft 伪引用审阅与批量转换";
            Width = 760;
            Height = 520;
            MinWidth = 640;
            MinHeight = 440;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = BgBrush;
            Topmost = true;
            FontFamily = new FontFamily("Microsoft YaHei UI, Microsoft YaHei, Segoe UI");
            Resources.MergedDictionaries.Add(ThemeResources.GetThemeDictionary());

            BuildUi();
            UpdateFilterStyles();
            RebuildListUi();
        }

        private void InitDefaultChecks()
        {
            _checkedMap.Clear();
            for (int i = 0; i < _items.Count; i++)
            {
                FakeCitationItem it = _items[i];
                _checkedMap[it] = it.CanConvert && !it.IsConverted && !it.IsIgnored;
            }
        }

        private void BuildUi()
        {
            Grid root = new Grid { Margin = new Thickness(12) };
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Summary + Top Controls
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Filter Bar
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) }); // Scrollable List
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Bottom Actions
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Status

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

            // Row 1: Filter Bar
            Border fBar = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(3),
                Margin = new Thickness(0, 0, 0, 8),
                HorizontalAlignment = HorizontalAlignment.Left
            };
            StackPanel fRow = new StackPanel { Orientation = Orientation.Horizontal };
            string[] fLabels = new string[] { "全部", "文献", "图", "表", "公式" };
            _filterBtns = new Button[fLabels.Length];
            for (int i = 0; i < fLabels.Length; i++)
            {
                string key = _filterKeys[i];
                Button b = new Button
                {
                    Content = fLabels[i],
                    Style = (Style)Resources["NavTabBtnStyle"],
                    Padding = new Thickness(12, 4, 12, 4),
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
            Grid.SetRow(fBar, 1);
            root.Children.Add(fBar);

            // Row 2: Scrollable Card List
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
            Grid.SetRow(listFrame, 2);
            root.Children.Add(listFrame);

            // Row 3: Bottom Action Bar
            DockPanel bottomBar = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
            StackPanel leftBtns = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnSelAll = MakeSecondaryButton("全选可转换", delegate
            {
                for (int i = 0; i < _items.Count; i++)
                {
                    FakeCitationItem it = _items[i];
                    if (it.CanConvert && !it.IsConverted && !it.IsIgnored) _checkedMap[it] = true;
                }
                RebuildListUi();
            });
            btnSelAll.Margin = new Thickness(0, 0, 6, 0);
            leftBtns.Children.Add(btnSelAll);

            Button btnDeselAll = MakeSecondaryButton("取消全选", delegate
            {
                for (int i = 0; i < _items.Count; i++) _checkedMap[_items[i]] = false;
                RebuildListUi();
            });
            leftBtns.Children.Add(btnDeselAll);
            DockPanel.SetDock(leftBtns, Dock.Left);
            bottomBar.Children.Add(leftBtns);

            _btnBatchConvert = MakePrimaryButton("批量转换已勾选 (0)", delegate { DoBatchConvert(); });
            _btnBatchConvert.HorizontalAlignment = HorizontalAlignment.Right;
            DockPanel.SetDock(_btnBatchConvert, Dock.Right);
            bottomBar.Children.Add(_btnBatchConvert);
            Grid.SetRow(bottomBar, 3);
            root.Children.Add(bottomBar);

            // Row 4: Status
            _lblStatus = new TextBlock
            {
                Text = "提示：点「定位引用」查看正文引用处，点「看目标」或蓝色目标预览跳转到被引用位置确认；确认后再点「转引用」。",
                FontSize = 11,
                Foreground = MutedBrush,
                Margin = new Thickness(2, 6, 0, 0)
            };
            Grid.SetRow(_lblStatus, 4);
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

        private void UpdateCountsUi()
        {
            int pendingTotal = 0;
            int canConv = 0;
            int missing = 0;
            int checkedCnt = 0;
            for (int i = 0; i < _items.Count; i++)
            {
                FakeCitationItem it = _items[i];
                if (it.IsConverted || it.IsIgnored) continue;
                pendingTotal++;
                if (it.CanConvert)
                {
                    canConv++;
                    bool chk;
                    if (_checkedMap.TryGetValue(it, out chk) && chk) checkedCnt++;
                }
                else
                {
                    missing++;
                }
            }
            if (_lblSummary != null)
            {
                _lblSummary.Text = string.Format("共发现 {0} 处待处理伪引用（可转换 {1} 处 / 缺失目标 {2} 处）", pendingTotal, canConv, missing);
            }
            if (_btnBatchConvert != null)
            {
                _btnBatchConvert.Content = string.Format("批量转换已勾选 ({0})", checkedCnt);
                _btnBatchConvert.IsEnabled = checkedCnt > 0;
            }
        }

        private void RebuildListUi()
        {
            _listPanel.Children.Clear();
            int shown = 0;

            for (int i = 0; i < _items.Count; i++)
            {
                FakeCitationItem item = _items[i];
                if (item.IsIgnored) continue;
                if (_activeFilter != "all" && item.Kind != _activeFilter) continue;
                shown++;

                Border card = new Border
                {
                    Background = item.IsConverted ? new SolidColorBrush(Color.FromRgb(240, 253, 244)) : CardBrush,
                    BorderBrush = item.IsConverted ? new SolidColorBrush(Color.FromRgb(187, 247, 208)) : BorderBrushSoft,
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(8),
                    Padding = new Thickness(10, 8, 10, 8),
                    Margin = new Thickness(0, 0, 0, 6),
                    Cursor = Cursors.Hand,
                    Effect = new DropShadowEffect
                    {
                        Color = Color.FromRgb(15, 23, 42),
                        BlurRadius = 6,
                        ShadowDepth = 1,
                        Opacity = 0.04
                    }
                };

                FakeCitationItem cur = item;
                DockPanel row = new DockPanel();

                // Right action buttons
                StackPanel actions = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(8, 0, 0, 0) };
                if (cur.IsConverted)
                {
                    actions.Children.Add(new TextBlock
                    {
                        Text = "已转换 ✓",
                        FontSize = 11,
                        FontWeight = FontWeights.SemiBold,
                        Foreground = OkTextBrush,
                        VerticalAlignment = VerticalAlignment.Center,
                        Margin = new Thickness(4, 0, 4, 0)
                    });
                }
                else
                {
                    Button btnLoc = MakeSecondaryButton("定位引用", delegate
                    {
                        if (_onLocate != null) _onLocate(cur);
                        SetStatus("已在 Word 中定位引用处「" + cur.RawText + "」");
                    });
                    btnLoc.ToolTip = "定位并高亮正文中的伪引用位置";
                    btnLoc.Padding = new Thickness(7, 3, 7, 3);
                    btnLoc.FontSize = 11;
                    btnLoc.Margin = new Thickness(0, 0, 4, 0);
                    actions.Children.Add(btnLoc);

                    bool canJumpTarget = cur.CanConvert && cur.TargetRangeStart >= 0 && _onLocateTarget != null;
                    Button btnTarget = MakeSecondaryButton("看目标", delegate
                    {
                        if (_onLocateTarget != null) _onLocateTarget(cur);
                        SetStatus("已跳转至被引用目标：" + cur.TargetPreview);
                    });
                    btnTarget.ToolTip = canJumpTarget ? "跳转到被引用的目标位置确认（文献 / 图题 / 表题 / 公式）" : "文档中暂无可跳转的目标段落";
                    btnTarget.IsEnabled = canJumpTarget;
                    btnTarget.Padding = new Thickness(7, 3, 7, 3);
                    btnTarget.FontSize = 11;
                    btnTarget.Margin = new Thickness(0, 0, 4, 0);
                    actions.Children.Add(btnTarget);

                    Button btnConv = MakePrimaryButton("转引用", delegate { DoConvertOne(cur); });
                    btnConv.Padding = new Thickness(9, 3, 9, 3);
                    btnConv.FontSize = 11;
                    btnConv.IsEnabled = cur.CanConvert;
                    btnConv.Margin = new Thickness(0, 0, 4, 0);
                    actions.Children.Add(btnConv);

                    Button btnIgn = MakeSecondaryButton("忽略", delegate
                    {
                        cur.IsIgnored = true;
                        _checkedMap[cur] = false;
                        RebuildListUi();
                        SetStatus("已忽略「" + cur.RawText + "」");
                    });
                    btnIgn.Padding = new Thickness(8, 3, 8, 3);
                    btnIgn.FontSize = 11;
                    btnIgn.Margin = new Thickness(0);
                    actions.Children.Add(btnIgn);
                }
                DockPanel.SetDock(actions, Dock.Right);
                row.Children.Add(actions);

                // Left Checkbox
                CheckBox chk = new CheckBox
                {
                    IsEnabled = cur.CanConvert && !cur.IsConverted,
                    IsChecked = _checkedMap.ContainsKey(cur) && _checkedMap[cur],
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(0, 0, 8, 0)
                };
                chk.Checked += delegate { _checkedMap[cur] = true; UpdateCountsUi(); };
                chk.Unchecked += delegate { _checkedMap[cur] = false; UpdateCountsUi(); };
                DockPanel.SetDock(chk, Dock.Left);
                row.Children.Add(chk);

                // Center Info Stack
                StackPanel info = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
                info.MouseLeftButtonUp += delegate
                {
                    if (!cur.IsConverted && _onLocate != null)
                    {
                        _onLocate(cur);
                        SetStatus("已在 Word 中高亮「" + cur.RawText + "」");
                    }
                };

                WrapPanel topLine = new WrapPanel { Margin = new Thickness(0, 0, 0, 2) };
                topLine.Children.Add(MakeKindBadge(cur.Kind));
                topLine.Children.Add(new TextBlock
                {
                    Text = cur.RawText,
                    FontSize = 12,
                    FontWeight = FontWeights.Bold,
                    Foreground = TextBrush,
                    Margin = new Thickness(6, 0, 8, 0),
                    VerticalAlignment = VerticalAlignment.Center
                });
                topLine.Children.Add(new TextBlock
                {
                    Text = cur.ContextPreview,
                    FontSize = 11,
                    Foreground = MutedBrush,
                    VerticalAlignment = VerticalAlignment.Center,
                    TextTrimming = TextTrimming.CharacterEllipsis
                });
                info.Children.Add(topLine);

                bool targetClickable = cur.CanConvert && cur.TargetRangeStart >= 0 && _onLocateTarget != null;
                TextBlock targetLine = new TextBlock
                {
                    Text = cur.CanConvert
                        ? ("→ 将链接至：" + cur.TargetPreview)
                        : ("⚠ " + (string.IsNullOrEmpty(cur.TargetPreview) ? "未在文档中找到对应目标（不可转换）" : cur.TargetPreview)),
                    FontSize = 10.5,
                    Foreground = targetClickable ? AccentBrush : (cur.CanConvert ? TextBrush : WarnTextBrush),
                    TextTrimming = TextTrimming.CharacterEllipsis,
                    Cursor = targetClickable ? Cursors.Hand : Cursors.Arrow,
                    ToolTip = targetClickable ? "点击跳转到被引用目标位置确认" : null
                };
                if (targetClickable)
                {
                    targetLine.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
                    {
                        e.Handled = true;
                        _onLocateTarget(cur);
                        SetStatus("已跳转至被引用目标：" + cur.TargetPreview);
                    };
                }
                info.Children.Add(targetLine);

                row.Children.Add(info);
                card.Child = row;
                _listPanel.Children.Add(card);
            }

            if (shown == 0)
            {
                _listPanel.Children.Add(new TextBlock
                {
                    Text = "当前筛选下未发现待处理的伪引用 🎉",
                    FontSize = 12,
                    Foreground = MutedBrush,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(0, 40, 0, 40)
                });
            }

            UpdateCountsUi();
        }

        private void DoConvertOne(FakeCitationItem target)
        {
            if (_onConvertOne == null || target == null || !target.CanConvert || target.IsConverted) return;
            try
            {
                int delta = _onConvertOne(target);
                int origEnd = target.RangeEnd;
                target.IsConverted = true;
                _checkedMap[target] = false;

                // Shift downstream item offsets (AND target offsets) by exact document length delta
                if (delta != 0)
                {
                    for (int i = 0; i < _items.Count; i++)
                    {
                        FakeCitationItem other = _items[i];
                        if (other == target || other.IsConverted) continue;
                        if (other.RangeStart >= origEnd)
                        {
                            other.RangeStart += delta;
                            other.RangeEnd += delta;
                        }
                        if (other.TargetRangeStart >= origEnd)
                        {
                            other.TargetRangeStart += delta;
                            if (other.TargetRangeEnd >= origEnd) other.TargetRangeEnd += delta;
                        }
                    }
                }

                RebuildListUi();
                SetStatus("已将「" + target.RawText + "」转为可跳转交叉引用");

                // Auto-highlight next pending item for smooth step-by-step review
                for (int i = 0; i < _items.Count; i++)
                {
                    FakeCitationItem next = _items[i];
                    if (!next.IsConverted && !next.IsIgnored)
                    {
                        if (_onLocate != null) _onLocate(next);
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                SetStatus("转换失败：" + ex.Message);
            }
        }

        private void DoBatchConvert()
        {
            if (_onConvertBatch == null) return;
            List<FakeCitationItem> selected = new List<FakeCitationItem>();
            for (int i = 0; i < _items.Count; i++)
            {
                FakeCitationItem it = _items[i];
                bool chk;
                if (it.CanConvert && !it.IsConverted && !it.IsIgnored && _checkedMap.TryGetValue(it, out chk) && chk)
                {
                    selected.Add(it);
                }
            }
            if (selected.Count == 0)
            {
                SetStatus("请先勾选至少一项可转换的伪引用");
                return;
            }
            try
            {
                int count = _onConvertBatch(selected);
                DoRescan();
                SetStatus("已批量转换 " + count + " 处伪引用（Ctrl+Z 可单步撤销整批操作）");
            }
            catch (Exception ex)
            {
                SetStatus("批量转换失败：" + ex.Message);
            }
        }

        private void DoRescan()
        {
            if (_onRescan == null) return;
            try
            {
                _items = _onRescan() ?? new List<FakeCitationItem>();
                InitDefaultChecks();
                RebuildListUi();
                SetStatus("已重新扫描：共发现 " + _items.Count + " 处伪引用");
            }
            catch (Exception ex)
            {
                SetStatus("重新扫描失败：" + ex.Message);
            }
        }

        private static Border MakeKindBadge(string kind)
        {
            Color bg = Color.FromRgb(219, 234, 254);
            Color fg = Color.FromRgb(29, 78, 216);
            string text = "文献";
            if (kind == "figure")
            {
                bg = Color.FromRgb(220, 252, 231);
                fg = Color.FromRgb(21, 128, 61);
                text = "图";
            }
            else if (kind == "table")
            {
                bg = Color.FromRgb(254, 243, 199);
                fg = Color.FromRgb(180, 83, 9);
                text = "表";
            }
            else if (kind == "equation")
            {
                bg = Color.FromRgb(237, 233, 254);
                fg = Color.FromRgb(109, 40, 217);
                text = "公式";
            }
            return new Border
            {
                Background = new SolidColorBrush(bg),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(6, 1, 6, 1),
                VerticalAlignment = VerticalAlignment.Center,
                Child = new TextBlock
                {
                    Text = text,
                    FontSize = 10,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = new SolidColorBrush(fg)
                }
            };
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

        private void SetStatus(string msg)
        {
            if (_lblStatus != null) _lblStatus.Text = msg;
        }
    }
}
