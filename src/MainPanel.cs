using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Threading;
using Microsoft.Win32;

namespace WordCraft
{
    public class NumericSliderHandle
    {
        public Slider Slider { get; set; }
        public TextBox Input { get; set; }
        public Action<double> ApplyValue { get; set; }
        public void SetSilent(double val)
        {
            Slider.Value = Math.Max(Slider.Minimum, Math.Min(Slider.Maximum, val));
            Input.Text = val.ToString("0.##");
        }
    }

    public class MainPanel : UserControl
    {
        private readonly WordService _word;
        private readonly DispatcherTimer _timer;
        private readonly DispatcherTimer _indentDebounce;
        private readonly DispatcherTimer _spacingDebounce;
        private readonly DispatcherTimer _imgWidthDebounce;
        private bool _isPolling;
        private bool _isBusy;
        private string _lastSig = "";
        private bool _updatingUi;

        // Navigation (fixed pill grid — NEVER reorders or jumps rows!)
        private Button[] _navBtns;
        private Grid _viewsHost;
        private UIElement[] _navViews;
        private Button[] _assetSubBtns;
        private UIElement[] _assetSubViews;
        private UserSettings _settings;
        private string _lastAssetsScannedDocKey = "";

        // Header / inspector / diagnostics
        private ToggleButton _trackToggle;
        private TextBlock _statusText;
        private TextBlock _inspectorKind;
        private TextBlock _inspectorMeta;
        private Border _diagBanner;
        private TextBlock _diagText;

        // Quick tab controls
        private ComboBox _cbEaFont;
        private ComboBox _cbAsciiFont;
        private ComboBox _cbFontSize;
        private StackPanel _customStylesPanel;
        private List<CustomQuickStyle> _customStyles;

        // Navigator tab controls
        private CheckBox _chkPreserveHeadingFmt;
        private StackPanel _navOutlinePanel;
        private TextBlock _navSelectedLabel;
        private int _navSelectedRangeStart = -1;
        private List<KeyValuePair<int, Border>> _navRowBorders = new List<KeyValuePair<int, Border>>();
        private ComboBox _navEaFont;
        private ComboBox _navAsciiFont;
        private ComboBox _navFontSize;
        private CheckBox _navBold;
        private ComboBox _navAlign;
        private TextBox _navFirstIndent;
        private TextBox _navLineSpacing;
        private TextBox _navSpaceBefore;
        private TextBox _navSpaceAfter;

        // TOC generator controls
        private List<TocTemplateSpec> _tocTemplates;
        private ComboBox _cbTocPreset;
        private TextBox _tbTocTitle;
        private ComboBox _cbTocMaxLevel;
        private ComboBox _cbTocLeader;
        private ComboBox _cbTocL1Font;
        private ComboBox _cbTocL2Font;
        private ComboBox _cbTocSize;
        private TextBox _tbTocLineSpacing;
        private CheckBox _chkTocL1Bold;
        private CheckBox _chkTocRightAlign;
        private CheckBox _chkTocPageBreak;

        // Cover & Header/Footer tab controls
        private ComboBox _cbCoverPreset;
        private TextBox _tbCoverFields;
        private ComboBox _cbCoverLabelAlign;
        private TextBox _tbCoverWidthCm;
        private TextBox _tbCoverRowHeightCm;
        private ComboBox _cbCoverSize;
        private CheckBox _chkCoverValCenter;
        private CheckBox _chkCoverColon;
        private TextBox _tbInlineUnderChars;
        private TextBox _tbHeaderText;
        private ComboBox _cbHeaderAlign;
        private ComboBox _cbHeaderBorder;
        private ComboBox _cbHeaderSize;
        private ComboBox _cbPageNumStyle;
        private ComboBox _cbFooterAlign;
        private TextBox _tbFooterText;
        private CheckBox _chkDiffFirstPage;
        private CheckBox _chkAllSections;
        private CheckBox _chkExcludeCoverNum;
        private string _headerLogoPath = "";
        private TextBlock _lblHeaderLogoName;
        private TextBox _tbHeaderLogoHeightCm;
        private ComboBox _cbHeaderLogoPos;
        private CoverRulerWindow _rulerWindow;

        // Paragraph settings tab controls (ALL use NumericSliderHandle!)
        private NumericSliderHandle _nsFirstLine;
        private NumericSliderHandle _nsHanging;
        private NumericSliderHandle _nsLeftIndent;
        private NumericSliderHandle _nsRightIndent;
        private NumericSliderHandle _nsBeforePt;
        private NumericSliderHandle _nsAfterPt;
        private ComboBox _cbLineRule;
        private NumericSliderHandle _nsLineVal;
        private StackPanel _tableColsPanel;
        private NumericSliderHandle _nsHeaderRowH;
        private NumericSliderHandle _nsDataRowH;
        private CheckBox _chkExactRowH;
        private Border _imageRulerCard;
        private StackPanel _imageRulerPanel;
        private TextBlock _lblImgSelectionHint;
        private NumericSliderHandle _nsImgWidth;
        private TextBox _tbMarginTop;
        private TextBox _tbMarginBottom;
        private TextBox _tbMarginLeft;
        private TextBox _tbMarginRight;

        // Template tab controls
        private List<DocumentTemplate> _templates;
        private ComboBox _cbTemplates;
        private TextBlock _tplPreviewText;
        private DocumentTemplate _activeTemplate;
        private Border _fakeCiteBannerCard;
        private TextBlock _fakeCiteBannerTitle;
        private TextBlock _fakeCiteBannerDesc;
        private CheckBox _chkBetaAutoAudit;
        private Button _btnOpenFakeCiteFromBanner;
        private Button _btnRescanFakeBanner;
        private List<CitationAuditItem> _cachedAuditItems = new List<CitationAuditItem>();

        // Asset pool controls
        private List<ReferenceItem> _references;
        private string _lastScannedBibDocKey = "";
        private string _lastAutoScannedDocKey = "";
        private CitationAuditWindow _auditWindow;
        private List<ImageAssetItem> _images;
        private List<TableAssetItem> _tables;
        private TextBox _tbDoi;
        private TextBox _tbRefRaw;
        private ComboBox _cbRefStyle;
        private StackPanel _refListPanel;
        private StackPanel _imgPoolPanel;
        private ComboBox _cbFigCaptionAlign;
        private CheckBox _chkNormFigFmt;
        private StackPanel _docFigListPanel;
        private TextBox _tbTableCaption;
        private TextBox _tbTableCsv;
        private ComboBox _cbTblCaptionAlign;
        private ComboBox _cbTblHeaderAlign;
        private CheckBox _chkNormTblFmt;
        private TextBox _tbNewTblRows;
        private TextBox _tbNewTblCols;
        private CheckBox _chkNewTblWithCaption;
        private ComboBox _cbTblBorderPreset;
        private TextBox _tbSplitRows;
        private TextBox _tbSplitCols;
        private ComboBox _cbTblAlignScope;
        private StackPanel _tablePoolPanel;
        private StackPanel _docTableListPanel;
        private InteractiveMathEditor _mathEditor;
        private TextBox _tbWordMathOutput;
        private Button[] _eqPadBtns;
        private UIElement[] _eqPadViews;
        private ComboBox _cbEqRefFormat;
        private CheckBox _chkNormEqFmt;
        private StackPanel _docEqListPanel;

        // Modern palette
        private static readonly Brush BgBrush = new SolidColorBrush(Color.FromRgb(241, 245, 249));
        private static readonly Brush CardBrush = Brushes.White;
        private static readonly Brush CardBorderBrush = new SolidColorBrush(Color.FromRgb(226, 232, 240));
        private static readonly Brush AccentBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush TextBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
        private static readonly Brush MutedBrush = new SolidColorBrush(Color.FromRgb(100, 116, 139));
        private static readonly Brush WarnBgBrush = new SolidColorBrush(Color.FromRgb(255, 251, 235));
        private static readonly Brush WarnBorderBrush = new SolidColorBrush(Color.FromRgb(252, 211, 77));
        private static readonly Brush WarnTextBrush = new SolidColorBrush(Color.FromRgb(146, 64, 14));

        public MainPanel(WordService word)
        {
            _word = word;
            _templates = new List<DocumentTemplate>();
            _templates.AddRange(TemplateParser.GetBuiltInTemplates());
            _templates.AddRange(TemplateParser.LoadCustomTemplates());
            _activeTemplate = _templates[0];
            _customStyles = TemplateParser.LoadCustomStyles();
            _settings = TemplateParser.LoadUserSettings();
            _references = new List<ReferenceItem>();
            _images = new List<ImageAssetItem>();
            _tables = new List<TableAssetItem>();

            Resources.MergedDictionaries.Add(ThemeResources.GetThemeDictionary());

            FontFamily = new FontFamily("Microsoft YaHei UI, Microsoft YaHei, Segoe UI");
            FontSize = 12;
            Foreground = TextBrush;
            Background = BgBrush;

            Content = BuildRootLayout();
            SelectMainTab(0);
            RefreshTemplatesDropdown();
            UpdateFakeCitationBanner(new List<CitationAuditItem>());

            _timer = new DispatcherTimer();
            _timer.Interval = TimeSpan.FromMilliseconds(800);
            _timer.Tick += delegate { PollWordSelection(false); };

            _indentDebounce = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            _indentDebounce.Tick += delegate
            {
                _indentDebounce.Stop();
                if (_updatingUi) return;
                try { _word.ApplyParagraphIndent(_nsFirstLine.Slider.Value, _nsHanging.Slider.Value, _nsLeftIndent.Slider.Value, _nsRightIndent.Slider.Value); } catch { }
            };

            _spacingDebounce = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            _spacingDebounce.Tick += delegate
            {
                _spacingDebounce.Stop();
                if (_updatingUi || _cbLineRule == null) return;
                string rule = _cbLineRule.SelectedIndex == 1 ? "exact" : "multiple";
                try { _word.ApplyParagraphSpacing(_nsBeforePt.Slider.Value, _nsAfterPt.Slider.Value, rule, _nsLineVal.Slider.Value); } catch { }
            };

            _imgWidthDebounce = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            _imgWidthDebounce.Tick += delegate
            {
                _imgWidthDebounce.Stop();
                if (_updatingUi || _nsImgWidth == null) return;
                try { _word.ApplySelectedImageWidthCm(_nsImgWidth.Slider.Value, true); } catch { }
            };

            Loaded += delegate
            {
                _timer.Start();
                PollWordSelection(true);
                Dispatcher.BeginInvoke(DispatcherPriority.Background, (Action)delegate
                {
                    AutoScanActiveDocumentIfNeeded(true);
                });
            };
            Unloaded += delegate
            {
                _timer.Stop();
                _indentDebounce.Stop();
                _spacingDebounce.Stop();
                _imgWidthDebounce.Stop();
            };
        }

        private UIElement BuildRootLayout()
        {
            Grid root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Gradient Header
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Inspector + Diag
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Fixed 3x2 Pill Nav
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) }); // Views
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // Status bar

            UIElement header = BuildHeader();
            Grid.SetRow(header, 0);
            root.Children.Add(header);

            UIElement inspector = BuildInspectorAndDiag();
            Grid.SetRow(inspector, 1);
            root.Children.Add(inspector);

            UIElement navBar = BuildFixedNavBar();
            Grid.SetRow(navBar, 2);
            root.Children.Add(navBar);

            _viewsHost = new Grid { Margin = new Thickness(8, 4, 8, 4) };
            // Lazy tab construction: build ONLY Tab 0 on startup to eliminate Word launch lag!
            _navViews = new UIElement[6];
            _navViews[0] = WrapScroll(BuildTemplateTab());
            _viewsHost.Children.Add(_navViews[0]);
            Grid.SetRow(_viewsHost, 3);
            root.Children.Add(_viewsHost);

            Border footer = new Border
            {
                Background = CardBrush,
                BorderBrush = CardBorderBrush,
                BorderThickness = new Thickness(0, 1, 0, 0),
                Padding = new Thickness(10, 6, 10, 6)
            };
            _statusText = new TextBlock
            {
                Text = "就绪 · 纯本地离线运行 · 单步 Ctrl+Z 撤销",
                FontSize = 10.5,
                Foreground = MutedBrush,
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            footer.Child = _statusText;
            Grid.SetRow(footer, 4);
            root.Children.Add(footer);

            return root;
        }

        private UIElement BuildHeader()
        {
            LinearGradientBrush grad = new LinearGradientBrush(
                Color.FromRgb(30, 58, 138),
                Color.FromRgb(37, 99, 235),
                new Point(0, 0), new Point(1, 1));

            Border bar = new Border
            {
                Background = grad,
                Padding = new Thickness(12, 10, 12, 10)
            };

            DockPanel dp = new DockPanel();
            _trackToggle = new ToggleButton
            {
                Content = "修订模式",
                Style = (Style)Resources["ModernToggleStyle"]
            };
            _trackToggle.Click += delegate
            {
                RunAction("切换修订模式", delegate
                {
                    bool next = _trackToggle.IsChecked == true;
                    _word.SetTrackChanges(next);
                    SetStatus(next ? "已开启修订模式" : "已关闭修订模式");
                });
            };
            DockPanel.SetDock(_trackToggle, Dock.Right);
            dp.Children.Add(_trackToggle);

            StackPanel titleStack = new StackPanel();
            titleStack.Children.Add(new TextBlock
            {
                Text = "WordCraft 智排工作台 v2.0.0",
                FontSize = 14,
                FontWeight = FontWeights.Bold,
                Foreground = Brushes.White
            });
            titleStack.Children.Add(new TextBlock
            {
                Text = "①模板 → ②标题目录 → ③图表公式 → ④精修段落 → ⑤封面页眉 → ⑥收尾",
                FontSize = 9.0,
                Foreground = new SolidColorBrush(Color.FromRgb(191, 219, 254)),
                Margin = new Thickness(0, 1, 0, 0)
            });
            dp.Children.Add(titleStack);

            bar.Child = dp;
            return bar;
        }

        private UIElement BuildInspectorAndDiag()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(8, 7, 8, 2) };

            Border insCard = MakeCard(new Thickness(10, 7, 10, 7));
            StackPanel insContent = new StackPanel();
            DockPanel topRow = new DockPanel();
            _inspectorKind = new TextBlock
            {
                Text = "选区: 等待检测",
                FontSize = 11.5,
                FontWeight = FontWeights.SemiBold,
                Foreground = AccentBrush
            };
            Button btnRefresh = StyledButton("刷新", "SecondaryBtnStyle", delegate { PollWordSelection(true); });
            btnRefresh.Padding = new Thickness(7, 1, 7, 1);
            btnRefresh.FontSize = 10;
            btnRefresh.Margin = new Thickness(0);
            btnRefresh.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnRefresh, Dock.Right);
            topRow.Children.Add(btnRefresh);
            topRow.Children.Add(_inspectorKind);
            insContent.Children.Add(topRow);

            _inspectorMeta = new TextBlock
            {
                Text = "点击任意段落、表格或图片查看实际格式",
                FontSize = 10.5,
                Foreground = MutedBrush,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 3, 0, 0)
            };
            insContent.Children.Add(_inspectorMeta);
            insCard.Child = insContent;
            sp.Children.Add(insCard);

            _diagBanner = new Border
            {
                Background = WarnBgBrush,
                BorderBrush = WarnBorderBrush,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(9, 6, 9, 6),
                Margin = new Thickness(0, 5, 0, 0),
                Visibility = Visibility.Collapsed
            };
            DockPanel diagRow = new DockPanel();
            Button btnFix = StyledButton("一键修复", "PrimaryBtnStyle", delegate
            {
                RunAction("一键修复", delegate
                {
                    _word.FixDiagnosticsOnSelection(_trackToggle.IsChecked == true);
                    SetStatus("已修复选区问题（Ctrl+Z 可撤销）");
                    PollWordSelection(true);
                });
            });
            btnFix.Padding = new Thickness(8, 3, 8, 3);
            btnFix.Margin = new Thickness(0);
            btnFix.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnFix, Dock.Right);
            diagRow.Children.Add(btnFix);

            _diagText = new TextBlock
            {
                FontSize = 10.5,
                Foreground = WarnTextBrush,
                TextWrapping = TextWrapping.Wrap,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 0, 6, 0)
            };
            diagRow.Children.Add(_diagText);
            _diagBanner.Child = diagRow;
            sp.Children.Add(_diagBanner);

            return sp;
        }

        private UIElement BuildFixedNavBar()
        {
            Border shell = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                CornerRadius = new CornerRadius(9),
                Padding = new Thickness(3),
                Margin = new Thickness(8, 6, 8, 2)
            };
            UniformGrid grid = new UniformGrid { Columns = 3, Rows = 2 };
            string[] labels = new string[] { "① 模板规范", "② 标题导航", "③ 图表公式", "④ 精修段落", "⑤ 封面页眉", "⑥ 收尾导出" };
            _navBtns = new Button[labels.Length];
            for (int i = 0; i < labels.Length; i++)
            {
                int tabIdx = i;
                Button btn = new Button
                {
                    Content = labels[i],
                    Margin = new Thickness(1.5),
                    Style = (Style)Resources["NavTabBtnStyle"]
                };
                btn.Click += delegate { SelectMainTab(tabIdx); };
                _navBtns[i] = btn;
                grid.Children.Add(btn);
            }
            shell.Child = grid;
            return shell;
        }

        private void EnsureTabBuilt(int index)
        {
            if (_navViews == null || index < 0 || index >= _navViews.Length || _navViews[index] != null) return;
            UIElement view = null;
            if (index == 0) view = WrapScroll(BuildTemplateTab());
            else if (index == 1) view = WrapScroll(BuildNavTab());
            else if (index == 2)
            {
                view = BuildAssetsTab();
                SelectAssetSubTab(0);
                RefreshRefListUi();
                RefreshImagePoolUi();
                RefreshTablePoolUi();
            }
            else if (index == 3)
            {
                view = WrapScroll(BuildRefineAndParagraphTab());
                RefreshCustomStylesUi();
            }
            else if (index == 4) view = WrapScroll(BuildCoverAndHeaderTab());
            else if (index == 5) view = WrapScroll(BuildFinalizeTab());

            if (view != null)
            {
                _navViews[index] = view;
                if (_viewsHost != null) _viewsHost.Children.Add(view);
            }
        }

        private void SelectMainTab(int index)
        {
            EnsureTabBuilt(index);
            for (int i = 0; i < _navBtns.Length; i++)
            {
                _navBtns[i].Style = (Style)Resources[i == index ? "NavTabBtnActiveStyle" : "NavTabBtnStyle"];
                if (_navViews[i] != null)
                {
                    _navViews[i].Visibility = (i == index) ? Visibility.Visible : Visibility.Collapsed;
                }
            }
            if (index == 1)
            {
                RefreshNavigatorOutline();
                PollWordSelection(true);
            }
            if (index == 2)
            {
                try
                {
                    string docKey = _word.GetActiveDocumentKey();
                    if (docKey.Length > 0 && docKey != _lastAssetsScannedDocKey)
                    {
                        _lastAssetsScannedDocKey = docKey;
                        _lastScannedBibDocKey = docKey;
                        RefreshDocumentObjectScansSilent();
                        RefreshEquationScans(false);
                        SyncPendingPoolsForActiveDoc();
                        SyncReferencesForActiveDoc(false);
                    }
                    else if (docKey.Length > 0 && docKey != _lastScannedBibDocKey)
                    {
                        SyncReferencesForActiveDoc(false);
                    }
                }
                catch { }
            }
            if (index == 3) LoadRulerFromWord();
            if (index == 4 && _tbHeaderText != null && _tbHeaderText.Text.Length == 0)
            {
                LoadHeaderFooterSilent();
            }
        }

        private void SelectAssetSubTab(int index)
        {
            for (int i = 0; i < _assetSubBtns.Length; i++)
            {
                _assetSubBtns[i].Style = (Style)Resources[i == index ? "NavTabBtnActiveStyle" : "NavTabBtnStyle"];
                _assetSubViews[i].Visibility = (i == index) ? Visibility.Visible : Visibility.Collapsed;
            }
            if (index == 1)
            {
                PollWordSelection(true);
            }
            if (index == 2)
            {
                LoadTableRulerSilent();
            }
            if (index == 3 && _docEqListPanel != null)
            {
                UpdateWordMathOutput();
                RefreshEquationScans(false);
            }
        }

        private UIElement BuildQuickTab()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 3, 2, 8) };

            StackPanel cleanBody = new StackPanel();
            cleanBody.Children.Add(SectionTitle("文本清洗 · PDF 复制救星"));
            WrapPanel cw = new WrapPanel();
            cw.Children.Add(ChipButton("合并 PDF 断行", delegate { RunTransform("合并 PDF 断行", ChineseTypography.MergePdfLineBreaks); }));
            cw.Children.Add(ChipButton("清除空格/空行", delegate { RunTransform("清除空格空行", ChineseTypography.CleanSpacesAndBlankLines); }));
            cw.Children.Add(ChipButton("规范中文标点", delegate { RunTransform("规范中文标点", ChineseTypography.NormalizeChinesePunctuation); }));
            cw.Children.Add(ChipButton("转英文标点", delegate { RunTransform("转英文标点", ChineseTypography.NormalizeEnglishPunctuation); }));
            cw.Children.Add(ChipButton("中英加空格", delegate { RunTransform("中英加空格", ChineseTypography.AddPanguSpacing); }));
            cw.Children.Add(ChipButton("中英去空格", delegate { RunTransform("中英去空格", ChineseTypography.RemovePanguSpacing); }));
            cw.Children.Add(ChipButton("全角→半角", delegate { RunTransform("全角转半角", ChineseTypography.FullWidthToHalfWidth); }));
            cw.Children.Add(ChipButton("英文首字母大写", delegate { RunTransform("英文首字母大写", ChineseTypography.ToTitleCase); }));
            cw.Children.Add(ChipButton("英文全部大写", delegate { RunTransform("英文全部大写", ChineseTypography.ToUpperCase); }));
            cleanBody.Children.Add(cw);
            sp.Children.Add(WrapCard(cleanBody));

            StackPanel fontBody = new StackPanel();
            fontBody.Children.Add(SectionTitle("中西文字体分离 & 中文字号"));
            Grid fg = new Grid { Margin = new Thickness(0, 2, 0, 7) };
            fg.ColumnDefinitions.Add(new ColumnDefinition());
            fg.ColumnDefinitions.Add(new ColumnDefinition());
            fg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(82) });
            _cbEaFont = MakeFontCombo(new string[] { "宋体", "黑体", "仿宋_GB2312", "楷体_GB2312", "微软雅黑", "方正小标宋简体", "等线" }, 0);
            _cbEaFont.Margin = new Thickness(0, 0, 4, 0);
            Grid.SetColumn(_cbEaFont, 0); fg.Children.Add(_cbEaFont);
            _cbAsciiFont = MakeFontCombo(new string[] { "Times New Roman", "Arial", "Calibri", "Segoe UI", "Consolas" }, 0);
            _cbAsciiFont.Margin = new Thickness(0, 0, 4, 0);
            Grid.SetColumn(_cbAsciiFont, 1); fg.Children.Add(_cbAsciiFont);
            _cbFontSize = MakeSizeCombo(9);
            Grid.SetColumn(_cbFontSize, 2); fg.Children.Add(_cbFontSize);
            fontBody.Children.Add(fg);

            WrapPanel fb = new WrapPanel();
            fb.Children.Add(StyledButton("应用字体字号", "PrimaryBtnStyle", delegate
            {
                RunAction("应用双字体", delegate
                {
                    double pt = ChineseTypography.ChineseSizes[Math.Max(0, _cbFontSize.SelectedIndex)].Value;
                    _word.ApplyDualFontToSelection(_cbEaFont.Text, _cbAsciiFont.Text, pt, null, _trackToggle.IsChecked == true);
                    SetStatus(string.Format("已设为 {0} + {1} {2}", _cbEaFont.Text, _cbAsciiFont.Text, ChineseTypography.PtToChineseLabel(pt)));
                });
            }));
            fb.Children.Add(ChipButton("加粗切换", delegate
            {
                RunAction("切换加粗", delegate
                {
                    SelectionSnapshot s = _word.InspectSelection();
                    _word.ApplyDualFontToSelection(null, null, null, !s.Bold, _trackToggle.IsChecked == true);
                    SetStatus("已切换加粗");
                });
            }));
            fontBody.Children.Add(fb);
            sp.Children.Add(WrapCard(fontBody));

            StackPanel presetBody = new StackPanel();
            presetBody.Children.Add(SectionTitle("正文与三线表快捷格式"));
            DocumentTemplate paper = TemplateParser.GetBuiltInTemplates()[0];
            DocumentTemplate gov = TemplateParser.GetBuiltInTemplates()[1];
            WrapPanel pw = new WrapPanel();
            pw.Children.Add(ChipButton("论文正文", delegate { ApplyQuickRule(paper.Body, "论文正文"); }));
            pw.Children.Add(ChipButton("公文正文", delegate { ApplyQuickRule(gov.Body, "公文正文"); }));
            pw.Children.Add(ChipButton("当前表转三线表", delegate
            {
                RunAction("转为三线表", delegate
                {
                    int hAlign = GetAlignFromCombo(_cbTblHeaderAlign);
                    _word.ConvertCurrentTableToThreeLine(hAlign, _trackToggle.IsChecked == true);
                    SetStatus("已转换为标准学术三线表（表头" + (hAlign == 0 ? "居左" : "居中") + "）");
                });
            }));
            pw.Children.Add(ChipButton("同步同级标题", delegate
            {
                RunAction("同步同级标题", delegate
                {
                    int n = _word.SyncSelectedHeadingToAllSameLevel(_trackToggle.IsChecked == true);
                    SetStatus("已同步 " + n + " 个同级标题");
                });
            }));
            pw.Children.Add(StyledButton("去 ⑤ 段落设置 →", "SecondaryBtnStyle", delegate { SelectMainTab(4); }));
            presetBody.Children.Add(pw);
            sp.Children.Add(WrapCard(presetBody));

            StackPanel customBody = new StackPanel();
            DockPanel ch = new DockPanel();
            Button btnCap = StyledButton("+ 吸取当前格式", "SecondaryBtnStyle", delegate
            {
                RunAction("吸取格式", delegate
                {
                    CustomQuickStyle st = _word.CaptureSelectionAsStyle("样式 " + (_customStyles.Count + 1));
                    _customStyles.Add(st);
                    TemplateParser.SaveCustomStyles(_customStyles);
                    RefreshCustomStylesUi();
                    SetStatus("已保存快捷样式：" + st.Name);
                });
            });
            DockPanel.SetDock(btnCap, Dock.Right);
            ch.Children.Add(btnCap);
            ch.Children.Add(SectionTitle("我的快捷样式"));
            customBody.Children.Add(ch);
            _customStylesPanel = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
            customBody.Children.Add(_customStylesPanel);
            sp.Children.Add(WrapCard(customBody));

            return sp;
        }

        private UIElement BuildNavTab()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 3, 2, 8) };

            // Step 2: Heading level quick assignment card
            StackPanel headingQuick = new StackPanel();
            headingQuick.Children.Add(SectionTitle("第 2 步：确定当前段落标题层级"));
            WrapPanel hqBtns = new WrapPanel();
            hqBtns.Children.Add(ChipButton("设为标题 1", delegate { ApplyHeadingWithRenumber(1); RefreshNavigatorOutline(); }));
            hqBtns.Children.Add(ChipButton("设为标题 2", delegate { ApplyHeadingWithRenumber(2); RefreshNavigatorOutline(); }));
            hqBtns.Children.Add(ChipButton("设为标题 3", delegate { ApplyHeadingWithRenumber(3); RefreshNavigatorOutline(); }));
            hqBtns.Children.Add(ChipButton("设为正文", delegate { ApplyHeadingWithRenumber(0); RefreshNavigatorOutline(); }));
            hqBtns.Children.Add(ChipButton("自动识别伪标题", delegate
            {
                RunAction("自动识别伪标题", delegate
                {
                    bool preserve = _chkPreserveHeadingFmt != null && _chkPreserveHeadingFmt.IsChecked == true;
                    int p = _word.PromoteFakeHeadings(_activeTemplate, preserve, _trackToggle.IsChecked == true);
                    SetStatus(preserve
                        ? ("已识别提升 " + p + " 个伪标题（保留原字体）并重排编号")
                        : ("已识别提升 " + p + " 个伪标题（按当前模板统一样式）并重排编号"));
                    RefreshNavigatorOutline();
                });
            }));
            hqBtns.Children.Add(ChipButton("重排全文编号", delegate
            {
                RunAction("重排标题编号", delegate
                {
                    int n = _word.RenumberAllHeadings(_trackToggle.IsChecked == true);
                    SetStatus("已重排全文 " + n + " 个标题编号");
                    RefreshNavigatorOutline();
                });
            }));
            hqBtns.Children.Add(ChipButton("同步同级标题", delegate
            {
                RunAction("同步同级标题", delegate
                {
                    int n = _word.SyncSelectedHeadingToAllSameLevel(_trackToggle.IsChecked == true);
                    SetStatus("已同步 " + n + " 个同级标题");
                });
            }));
            headingQuick.Children.Add(hqBtns);
            _chkPreserveHeadingFmt = new CheckBox
            {
                IsChecked = false,
                Margin = new Thickness(0, 4, 0, 0),
                Content = new TextBlock
                {
                    Text = "仅改层级与编号（保留原字体；取消勾选则套用 ① 当前模板标题样式）",
                    FontSize = 10.5,
                    Foreground = MutedBrush,
                    TextWrapping = TextWrapping.Wrap
                }
            };
            headingQuick.Children.Add(_chkPreserveHeadingFmt);
            sp.Children.Add(WrapCard(headingQuick));

            StackPanel navCard = new StackPanel();
            DockPanel nh = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
            Button btnRenumber = StyledButton("重排编号", "SecondaryBtnStyle", delegate
            {
                RunAction("重排标题编号", delegate
                {
                    int n = _word.RenumberAllHeadings(_trackToggle.IsChecked == true);
                    SetStatus("已重排全文 " + n + " 个标题编号");
                    RefreshNavigatorOutline();
                });
            });
            btnRenumber.Margin = new Thickness(0);
            btnRenumber.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnRenumber, Dock.Right);
            Button btnScan = StyledButton("扫描结构", "PrimaryBtnStyle", delegate { RefreshNavigatorOutline(); });
            btnScan.Margin = new Thickness(0, 0, 4, 0);
            btnScan.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnScan, Dock.Right);
            nh.Children.Add(btnRenumber);
            nh.Children.Add(btnScan);
            nh.Children.Add(SectionTitle("文档大纲导航"));
            navCard.Children.Add(nh);

            _navOutlinePanel = new StackPanel();
            navCard.Children.Add(_navOutlinePanel);
            sp.Children.Add(WrapCard(navCard));

            // Manual Per-Section Format Editor Card
            StackPanel edCard = new StackPanel();
            edCard.Children.Add(SectionTitle("手动修改选中部分格式"));
            _navSelectedLabel = new TextBlock
            {
                Text = "请在上方点击任意标题、图题或表题",
                FontSize = 11,
                Foreground = AccentBrush,
                Margin = new Thickness(0, 0, 0, 6),
                TextWrapping = TextWrapping.Wrap
            };
            edCard.Children.Add(_navSelectedLabel);

            Grid eg = new Grid { Margin = new Thickness(0, 0, 0, 6) };
            eg.ColumnDefinitions.Add(new ColumnDefinition());
            eg.ColumnDefinitions.Add(new ColumnDefinition());
            eg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(82) });
            _navEaFont = MakeFontCombo(new string[] { "黑体", "宋体", "仿宋_GB2312", "楷体_GB2312", "微软雅黑" }, 0);
            _navEaFont.Margin = new Thickness(0, 0, 4, 0);
            Grid.SetColumn(_navEaFont, 0); eg.Children.Add(_navEaFont);
            _navAsciiFont = MakeFontCombo(new string[] { "Times New Roman", "Arial", "Segoe UI" }, 0);
            _navAsciiFont.Margin = new Thickness(0, 0, 4, 0);
            Grid.SetColumn(_navAsciiFont, 1); eg.Children.Add(_navAsciiFont);
            _navFontSize = MakeSizeCombo(6); // 三号
            Grid.SetColumn(_navFontSize, 2); eg.Children.Add(_navFontSize);
            edCard.Children.Add(eg);

            Grid eg2 = new Grid { Margin = new Thickness(0, 0, 0, 7) };
            eg2.ColumnDefinitions.Add(new ColumnDefinition());
            eg2.ColumnDefinitions.Add(new ColumnDefinition());
            eg2.ColumnDefinitions.Add(new ColumnDefinition());
            eg2.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(56) });

            _navAlign = new ComboBox { Margin = new Thickness(0, 0, 4, 0) };
            foreach (string al in new string[] { "左对齐", "居中", "右对齐", "两端对齐" }) _navAlign.Items.Add(al);
            _navAlign.SelectedIndex = 0;
            Grid.SetColumn(_navAlign, 0); eg2.Children.Add(_navAlign);

            StackPanel fiWrap = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 4, 0) };
            fiWrap.Children.Add(new TextBlock { Text = "首行", VerticalAlignment = VerticalAlignment.Center, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 2, 0) });
            _navFirstIndent = new TextBox { Width = 38, Text = "0", VerticalContentAlignment = VerticalAlignment.Center };
            fiWrap.Children.Add(_navFirstIndent);
            Grid.SetColumn(fiWrap, 1); eg2.Children.Add(fiWrap);

            StackPanel lsWrap = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 4, 0) };
            lsWrap.Children.Add(new TextBlock { Text = "倍距", VerticalAlignment = VerticalAlignment.Center, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 2, 0) });
            _navLineSpacing = new TextBox { Width = 38, Text = "1.5", VerticalContentAlignment = VerticalAlignment.Center };
            lsWrap.Children.Add(_navLineSpacing);
            Grid.SetColumn(lsWrap, 2); eg2.Children.Add(lsWrap);

            _navBold = new CheckBox { Content = "加粗", IsChecked = true, VerticalAlignment = VerticalAlignment.Center, FontSize = 11 };
            Grid.SetColumn(_navBold, 3); eg2.Children.Add(_navBold);
            edCard.Children.Add(eg2);

            // Row 3: Space Before & Space After (pt)
            StackPanel spRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 7) };
            spRow.Children.Add(new TextBlock { Text = "段前(磅)", VerticalAlignment = VerticalAlignment.Center, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 4, 0) });
            _navSpaceBefore = new TextBox { Width = 44, Text = "0", VerticalContentAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 12, 0) };
            spRow.Children.Add(_navSpaceBefore);
            spRow.Children.Add(new TextBlock { Text = "段后(磅)", VerticalAlignment = VerticalAlignment.Center, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 4, 0) });
            _navSpaceAfter = new TextBox { Width = 44, Text = "0", VerticalContentAlignment = VerticalAlignment.Center };
            spRow.Children.Add(_navSpaceAfter);
            edCard.Children.Add(spRow);

            WrapPanel eb = new WrapPanel();
            eb.Children.Add(StyledButton("仅修改当前项", "PrimaryBtnStyle", delegate { ApplyNavEditor(false); }));
            eb.Children.Add(StyledButton("应用到全部同级", "SecondaryBtnStyle", delegate { ApplyNavEditor(true); }));
            edCard.Children.Add(eb);
            sp.Children.Add(WrapCard(edCard));

            // TOC Generator Card (built-in templates + fully editable!)
            StackPanel tocCard = new StackPanel();
            tocCard.Children.Add(SectionTitle("自动生成目录（内置模板 + 可自定义）"));
            _tocTemplates = TemplateParser.GetBuiltInTocTemplates();
            _cbTocPreset = new ComboBox { Margin = new Thickness(0, 2, 0, 6) };
            for (int ti = 0; ti < _tocTemplates.Count; ti++) _cbTocPreset.Items.Add(_tocTemplates[ti].Name);
            _cbTocPreset.SelectionChanged += delegate
            {
                if (_cbTocPreset.SelectedIndex >= 0 && _cbTocPreset.SelectedIndex < _tocTemplates.Count)
                {
                    LoadTocPresetToUi(_tocTemplates[_cbTocPreset.SelectedIndex]);
                }
            };
            tocCard.Children.Add(_cbTocPreset);

            Grid tg1 = new Grid { Margin = new Thickness(0, 0, 0, 5) };
            tg1.ColumnDefinitions.Add(new ColumnDefinition());
            tg1.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(68) });
            tg1.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(68) });
            StackPanel tTitleW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            tTitleW.Children.Add(new TextBlock { Text = "目录标题", FontSize = 10, Foreground = MutedBrush });
            _tbTocTitle = new TextBox { Text = "目  录", Margin = new Thickness(0, 1, 0, 0) };
            tTitleW.Children.Add(_tbTocTitle);
            Grid.SetColumn(tTitleW, 0); tg1.Children.Add(tTitleW);

            StackPanel tLvlW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            tLvlW.Children.Add(new TextBlock { Text = "显示层级", FontSize = 10, Foreground = MutedBrush });
            _cbTocMaxLevel = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbTocMaxLevel.Items.Add("1 级"); _cbTocMaxLevel.Items.Add("2 级"); _cbTocMaxLevel.Items.Add("3 级");
            tLvlW.Children.Add(_cbTocMaxLevel);
            Grid.SetColumn(tLvlW, 1); tg1.Children.Add(tLvlW);

            StackPanel tLeadW = new StackPanel();
            tLeadW.Children.Add(new TextBlock { Text = "前导符", FontSize = 10, Foreground = MutedBrush });
            _cbTocLeader = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbTocLeader.Items.Add("点线 ..."); _cbTocLeader.Items.Add("虚线 ---"); _cbTocLeader.Items.Add("无");
            tLeadW.Children.Add(_cbTocLeader);
            Grid.SetColumn(tLeadW, 2); tg1.Children.Add(tLeadW);
            tocCard.Children.Add(tg1);

            Grid tg2 = new Grid { Margin = new Thickness(0, 0, 0, 5) };
            tg2.ColumnDefinitions.Add(new ColumnDefinition());
            tg2.ColumnDefinitions.Add(new ColumnDefinition());
            tg2.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(76) });
            tg2.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(48) });
            StackPanel l1W = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            l1W.Children.Add(new TextBlock { Text = "一级字体", FontSize = 10, Foreground = MutedBrush });
            _cbTocL1Font = MakeFontCombo(new string[] { "黑体", "宋体", "微软雅黑", "Times New Roman" }, 0);
            l1W.Children.Add(_cbTocL1Font);
            Grid.SetColumn(l1W, 0); tg2.Children.Add(l1W);

            StackPanel l2W = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            l2W.Children.Add(new TextBlock { Text = "二三级字体", FontSize = 10, Foreground = MutedBrush });
            _cbTocL2Font = MakeFontCombo(new string[] { "宋体", "黑体", "微软雅黑", "Times New Roman" }, 0);
            l2W.Children.Add(_cbTocL2Font);
            Grid.SetColumn(l2W, 1); tg2.Children.Add(l2W);

            StackPanel szW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            szW.Children.Add(new TextBlock { Text = "字号", FontSize = 10, Foreground = MutedBrush });
            _cbTocSize = MakeSizeCombo(9); // 小四
            szW.Children.Add(_cbTocSize);
            Grid.SetColumn(szW, 2); tg2.Children.Add(szW);

            StackPanel lsW = new StackPanel();
            lsW.Children.Add(new TextBlock { Text = "倍距", FontSize = 10, Foreground = MutedBrush });
            _tbTocLineSpacing = new TextBox { Text = "1.5", Margin = new Thickness(0, 1, 0, 0) };
            lsW.Children.Add(_tbTocLineSpacing);
            Grid.SetColumn(lsW, 3); tg2.Children.Add(lsW);
            tocCard.Children.Add(tg2);

            WrapPanel tocOpts = new WrapPanel { Margin = new Thickness(0, 0, 0, 6) };
            _chkTocL1Bold = new CheckBox { Content = "一级加粗", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 10, 0) };
            _chkTocRightAlign = new CheckBox { Content = "页码右对齐", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 10, 0) };
            _chkTocPageBreak = new CheckBox { Content = "目录后分页", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush };
            tocOpts.Children.Add(_chkTocL1Bold);
            tocOpts.Children.Add(_chkTocRightAlign);
            tocOpts.Children.Add(_chkTocPageBreak);
            tocCard.Children.Add(tocOpts);

            WrapPanel tocBtns = new WrapPanel();
            tocBtns.Children.Add(StyledButton("在光标处生成目录", "PrimaryBtnStyle", delegate
            {
                RunAction("生成目录", delegate
                {
                    TocTemplateSpec spec = ReadTocSpecFromUi();
                    _word.InsertStyledTocAtCursor(spec, _trackToggle.IsChecked == true);
                    SetStatus("已按「" + spec.Name + "」生成自动目录（支持 Ctrl+点击跳转）");
                });
            }));
            tocBtns.Children.Add(StyledButton("更新已有目录样式", "SecondaryBtnStyle", delegate
            {
                RunAction("更新目录样式", delegate
                {
                    TocTemplateSpec spec = ReadTocSpecFromUi();
                    int cnt = _word.UpdateExistingTocStyle(spec, _trackToggle.IsChecked == true);
                    SetStatus("已更新文档中 " + cnt + " 个目录的样式与页码");
                });
            }));
            tocCard.Children.Add(tocBtns);
            _cbTocPreset.SelectedIndex = 0;
            sp.Children.Add(WrapCard(tocCard));

            Border nextRow = new Border { Margin = new Thickness(0, 2, 0, 4) };
            WrapPanel nw = new WrapPanel();
            nw.Children.Add(StyledButton("下一步：③ 插入图表公式 →", "PrimaryBtnStyle", delegate { SelectMainTab(2); }));
            nw.Children.Add(StyledButton("直达 ④ 精修段落 →", "SecondaryBtnStyle", delegate { SelectMainTab(3); }));
            nextRow.Child = nw;
            sp.Children.Add(nextRow);

            return sp;
        }

        private UIElement BuildRefineAndParagraphTab()
        {
            StackPanel combined = new StackPanel { Margin = new Thickness(0, 0, 0, 6) };
            UIElement quick = BuildQuickTab();
            UIElement ruler = BuildRulerTab();
            combined.Children.Add(quick);
            combined.Children.Add(ruler);
            return combined;
        }

        private UIElement BuildCoverAndHeaderTab()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 3, 2, 8) };

            // Card 1: Cover Info Block (Borderless 2-col table with bottom-only right underlines)
            StackPanel coverCard = new StackPanel();
            coverCard.Children.Add(SectionTitle("封面信息栏（对齐下划线 · 填字不跑偏）"));
            _cbCoverPreset = new ComboBox { Margin = new Thickness(0, 2, 0, 5) };
            foreach (string cp in new string[] { "毕业论文封面", "实验报告封面", "课程作业封面", "项目申报封面" }) _cbCoverPreset.Items.Add(cp);
            _cbCoverPreset.SelectionChanged += delegate { ApplyCoverPresetToUi(_cbCoverPreset.SelectedIndex); };
            coverCard.Children.Add(_cbCoverPreset);

            coverCard.Children.Add(new TextBlock { Text = "每行一项（格式「标签」或「标签:内容」，冒号可选）：", FontSize = 10, Foreground = MutedBrush, Margin = new Thickness(0, 0, 0, 2) });
            _tbCoverFields = new TextBox
            {
                Height = 84,
                AcceptsReturn = true,
                TextWrapping = TextWrapping.Wrap,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Margin = new Thickness(0, 0, 0, 5)
            };
            coverCard.Children.Add(_tbCoverFields);
            _cbCoverPreset.SelectedIndex = 0;

            Grid cg = new Grid { Margin = new Thickness(0, 0, 0, 5) };
            cg.ColumnDefinitions.Add(new ColumnDefinition());
            cg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(66) });
            cg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(58) });
            cg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(76) });

            StackPanel cAlW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            cAlW.Children.Add(new TextBlock { Text = "标签对齐", FontSize = 10, Foreground = MutedBrush });
            _cbCoverLabelAlign = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbCoverLabelAlign.Items.Add("分散对齐");
            _cbCoverLabelAlign.Items.Add("右对齐");
            _cbCoverLabelAlign.Items.Add("左对齐");
            _cbCoverLabelAlign.SelectedIndex = 0;
            cAlW.Children.Add(_cbCoverLabelAlign);
            Grid.SetColumn(cAlW, 0); cg.Children.Add(cAlW);

            StackPanel cWdW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            cWdW.Children.Add(new TextBlock { Text = "线宽(cm)", FontSize = 10, Foreground = MutedBrush });
            _tbCoverWidthCm = new TextBox { Text = "6.5", Margin = new Thickness(0, 1, 0, 0) };
            cWdW.Children.Add(_tbCoverWidthCm);
            Grid.SetColumn(cWdW, 1); cg.Children.Add(cWdW);

            StackPanel cRhW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            cRhW.Children.Add(new TextBlock { Text = "行高(cm)", FontSize = 10, Foreground = MutedBrush });
            _tbCoverRowHeightCm = new TextBox { Text = "1.0", Margin = new Thickness(0, 1, 0, 0) };
            cRhW.Children.Add(_tbCoverRowHeightCm);
            Grid.SetColumn(cRhW, 2); cg.Children.Add(cRhW);

            StackPanel cSzW = new StackPanel();
            cSzW.Children.Add(new TextBlock { Text = "字号", FontSize = 10, Foreground = MutedBrush });
            _cbCoverSize = MakeSizeCombo(8); // 四号 (14pt)
            cSzW.Children.Add(_cbCoverSize);
            Grid.SetColumn(cSzW, 3); cg.Children.Add(cSzW);
            coverCard.Children.Add(cg);

            WrapPanel cOpts = new WrapPanel { Margin = new Thickness(0, 0, 0, 6) };
            _chkCoverValCenter = new CheckBox { Content = "填写内容居中", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 12, 0) };
            _chkCoverColon = new CheckBox { Content = "标签带冒号", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush };
            cOpts.Children.Add(_chkCoverValCenter);
            cOpts.Children.Add(_chkCoverColon);
            coverCard.Children.Add(cOpts);

            WrapPanel cBtns = new WrapPanel();
            cBtns.Children.Add(StyledButton("在光标处插入封面信息栏", "PrimaryBtnStyle", delegate
            {
                RunAction("插入封面信息栏", delegate
                {
                    CoverBlockSpec spec = ReadCoverSpecFromUi();
                    _word.InsertCoverInfoBlock(spec, _trackToggle.IsChecked == true);
                    SetStatus("已插入 " + spec.Fields.Count + " 行对齐下划线封面信息栏（填多少字都不跑偏）");
                });
            }));
            cBtns.Children.Add(StyledButton("应用到当前封面栏", "SecondaryBtnStyle", delegate
            {
                RunAction("更新封面信息栏", delegate
                {
                    CoverBlockSpec spec = ReadCoverSpecFromUi();
                    _word.UpdateCurrentCoverInfoBlock(spec, _trackToggle.IsChecked == true);
                    SetStatus("已更新当前封面栏的对齐方式与尺寸");
                });
            }));
            cBtns.Children.Add(StyledButton("弹出标尺调整", "SecondaryBtnStyle", delegate { OpenRulerWindow(0); }));
            coverCard.Children.Add(cBtns);
            sp.Children.Add(WrapCard(coverCard));

            // Card 2: Inline Underline Blanks
            StackPanel inCard = new StackPanel();
            inCard.Children.Add(SectionTitle("行内下划线填空（单行多空 / 日期）"));
            StackPanel inRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 0, 6) };
            inRow.Children.Add(new TextBlock { Text = "宽度(字):", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _tbInlineUnderChars = new TextBox { Width = 38, Text = "8", Margin = new Thickness(4, 0, 6, 0) };
            inRow.Children.Add(_tbInlineUnderChars);
            inRow.Children.Add(StyledButton("插空白下划线", "PrimaryBtnStyle", delegate
            {
                RunAction("插入空白下划线", delegate
                {
                    int w = (int)Math.Round(ParseD(_tbInlineUnderChars.Text, 8));
                    _word.InsertInlineUnderlineBlank(w, "custom", _trackToggle.IsChecked == true);
                    SetStatus("已插入 " + w + " 字宽下划线填空");
                });
            }));
            Button btnInsBlankU = (Button)inRow.Children[inRow.Children.Count - 1];
            btnInsBlankU.Margin = new Thickness(0, 0, 4, 0);
            btnInsBlankU.VerticalAlignment = VerticalAlignment.Center;
            Button btnWrapU = StyledButton("选中文字加下划线", "SecondaryBtnStyle", delegate
            {
                RunAction("文字加等宽下划线", delegate
                {
                    int w = (int)Math.Round(ParseD(_tbInlineUnderChars.Text, 8));
                    _word.WrapSelectionWithUnderline(w, _trackToggle.IsChecked == true);
                    SetStatus("已将选中文字居中并加上 " + w + " 字宽下划线");
                });
            });
            btnWrapU.Margin = new Thickness(0);
            btnWrapU.VerticalAlignment = VerticalAlignment.Center;
            inRow.Children.Add(btnWrapU);
            inCard.Children.Add(inRow);

            WrapPanel inPresets = new WrapPanel();
            inPresets.Children.Add(ChipButton("____年__月__日", delegate { RunAction("插入日期填空", delegate { _word.InsertInlineUnderlineBlank(8, "date", _trackToggle.IsChecked == true); SetStatus("已插入带下划线日期填空"); }); }));
            inPresets.Children.Add(ChipButton("姓名：___ 学号：___", delegate { RunAction("插入姓名学号", delegate { _word.InsertInlineUnderlineBlank(8, "name_id", _trackToggle.IsChecked == true); SetStatus("已插入姓名/学号填空"); }); }));
            inPresets.Children.Add(ChipButton("签字：______", delegate { RunAction("插入签字栏", delegate { _word.InsertInlineUnderlineBlank(8, "sign", _trackToggle.IsChecked == true); SetStatus("已插入签字下划线栏"); }); }));
            inPresets.Children.Add(StyledButton("弹出制表标尺", "SecondaryBtnStyle", delegate { OpenRulerWindow(1); }));
            inCard.Children.Add(inPresets);
            sp.Children.Add(WrapCard(inCard));

            // Card 3: Header & Footer Editor
            StackPanel hfCard = new StackPanel();
            DockPanel hfHead = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
            StackPanel hfQuick = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnReadHf = StyledButton("读取当前", "SecondaryBtnStyle", delegate { LoadHeaderFooterSilent(); SetStatus("已读取当前节页眉设置"); });
            btnReadHf.Padding = new Thickness(6, 1, 6, 1); btnReadHf.FontSize = 10; btnReadHf.Margin = new Thickness(0, 0, 4, 0); btnReadHf.VerticalAlignment = VerticalAlignment.Center;
            Button btnFillTitle = StyledButton("填入标题", "SecondaryBtnStyle", delegate
            {
                string t = _word.GetDocumentTitleText();
                if (t.Length > 0) { _tbHeaderText.Text = t; SetStatus("已填入文档标题到页眉"); }
                else SetStatus("未检测到文档标题");
            });
            btnFillTitle.Padding = new Thickness(6, 1, 6, 1); btnFillTitle.FontSize = 10; btnFillTitle.Margin = new Thickness(0); btnFillTitle.VerticalAlignment = VerticalAlignment.Center;
            hfQuick.Children.Add(btnReadHf);
            hfQuick.Children.Add(btnFillTitle);
            DockPanel.SetDock(hfQuick, Dock.Right);
            hfHead.Children.Add(hfQuick);
            hfHead.Children.Add(SectionTitle("页眉与页脚编辑器"));
            hfCard.Children.Add(hfHead);

            hfCard.Children.Add(new TextBlock { Text = "页眉文字", FontSize = 10, Foreground = MutedBrush });
            _tbHeaderText = new TextBox { Margin = new Thickness(0, 1, 0, 5) };
            hfCard.Children.Add(_tbHeaderText);

            // Header Logo Import row
            hfCard.Children.Add(new TextBlock { Text = "页眉 Logo 图片（可选，自动等比缩放）", FontSize = 10, Foreground = MutedBrush });
            DockPanel logoRow = new DockPanel { Margin = new Thickness(0, 2, 0, 5) };
            StackPanel logoRight = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnClearLogo = StyledButton("清除", "SecondaryBtnStyle", delegate
            {
                _headerLogoPath = "";
                if (_lblHeaderLogoName != null) _lblHeaderLogoName.Text = "未选择 Logo";
                SetStatus("已清除页眉 Logo 选择");
            });
            btnClearLogo.Padding = new Thickness(6, 1, 6, 1); btnClearLogo.FontSize = 10; btnClearLogo.Margin = new Thickness(4, 0, 0, 0); btnClearLogo.VerticalAlignment = VerticalAlignment.Center;
            logoRight.Children.Add(btnClearLogo);
            DockPanel.SetDock(logoRight, Dock.Right);
            logoRow.Children.Add(logoRight);

            Button btnPickLogo = StyledButton("选择 Logo", "SecondaryBtnStyle", delegate
            {
                OpenFileDialog dlg = new OpenFileDialog { Filter = "图片 (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp" };
                if (dlg.ShowDialog() == true)
                {
                    _headerLogoPath = dlg.FileName;
                    if (_lblHeaderLogoName != null) _lblHeaderLogoName.Text = Path.GetFileName(dlg.FileName);
                    SetStatus("已选择页眉 Logo：" + Path.GetFileName(dlg.FileName));
                }
            });
            btnPickLogo.Padding = new Thickness(8, 2, 8, 2); btnPickLogo.FontSize = 10.5; btnPickLogo.Margin = new Thickness(0, 0, 6, 0); btnPickLogo.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnPickLogo, Dock.Left);
            logoRow.Children.Add(btnPickLogo);

            _lblHeaderLogoName = new TextBlock
            {
                Text = "未选择 Logo",
                FontSize = 10.5,
                Foreground = MutedBrush,
                VerticalAlignment = VerticalAlignment.Center,
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            logoRow.Children.Add(_lblHeaderLogoName);
            hfCard.Children.Add(logoRow);

            Grid lg = new Grid { Margin = new Thickness(0, 0, 0, 5) };
            lg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(82) });
            lg.ColumnDefinitions.Add(new ColumnDefinition());
            StackPanel lHW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            lHW.Children.Add(new TextBlock { Text = "Logo 高度(cm)", FontSize = 10, Foreground = MutedBrush });
            _tbHeaderLogoHeightCm = new TextBox { Text = "1.0", Margin = new Thickness(0, 1, 0, 0) };
            lHW.Children.Add(_tbHeaderLogoHeightCm);
            Grid.SetColumn(lHW, 0); lg.Children.Add(lHW);

            StackPanel lPW = new StackPanel();
            lPW.Children.Add(new TextBlock { Text = "Logo 位置", FontSize = 10, Foreground = MutedBrush });
            _cbHeaderLogoPos = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbHeaderLogoPos.Items.Add("左侧 Logo（文字居中/居右/紧随）");
            _cbHeaderLogoPos.Items.Add("右侧 Logo（文字居左/居中）");
            _cbHeaderLogoPos.Items.Add("仅居中 Logo（与文字同行居中）");
            _cbHeaderLogoPos.SelectedIndex = 0;
            lPW.Children.Add(_cbHeaderLogoPos);
            Grid.SetColumn(lPW, 1); lg.Children.Add(lPW);
            hfCard.Children.Add(lg);

            Grid hg = new Grid { Margin = new Thickness(0, 0, 0, 5) };
            hg.ColumnDefinitions.Add(new ColumnDefinition());
            hg.ColumnDefinitions.Add(new ColumnDefinition());
            hg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(82) });
            StackPanel hAlW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            hAlW.Children.Add(new TextBlock { Text = "页眉对齐", FontSize = 10, Foreground = MutedBrush });
            _cbHeaderAlign = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbHeaderAlign.Items.Add("左对齐"); _cbHeaderAlign.Items.Add("居中"); _cbHeaderAlign.Items.Add("右对齐");
            _cbHeaderAlign.SelectedIndex = 1;
            hAlW.Children.Add(_cbHeaderAlign);
            Grid.SetColumn(hAlW, 0); hg.Children.Add(hAlW);

            StackPanel hBdW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            hBdW.Children.Add(new TextBlock { Text = "页眉底线", FontSize = 10, Foreground = MutedBrush });
            _cbHeaderBorder = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbHeaderBorder.Items.Add("单细线"); _cbHeaderBorder.Items.Add("双横线"); _cbHeaderBorder.Items.Add("上粗下细"); _cbHeaderBorder.Items.Add("无横线");
            _cbHeaderBorder.SelectedIndex = 0;
            hBdW.Children.Add(_cbHeaderBorder);
            Grid.SetColumn(hBdW, 1); hg.Children.Add(hBdW);

            StackPanel hSzW = new StackPanel();
            hSzW.Children.Add(new TextBlock { Text = "字号", FontSize = 10, Foreground = MutedBrush });
            _cbHeaderSize = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbHeaderSize.Items.Add("小五 (9)"); _cbHeaderSize.Items.Add("五号 (10.5)");
            _cbHeaderSize.SelectedIndex = 0;
            hSzW.Children.Add(_cbHeaderSize);
            Grid.SetColumn(hSzW, 2); hg.Children.Add(hSzW);
            hfCard.Children.Add(hg);

            Grid fg = new Grid { Margin = new Thickness(0, 0, 0, 5) };
            fg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.4, GridUnitType.Star) });
            fg.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            StackPanel fPnW = new StackPanel { Margin = new Thickness(0, 0, 4, 0) };
            fPnW.Children.Add(new TextBlock { Text = "页脚页码样式", FontSize = 10, Foreground = MutedBrush });
            _cbPageNumStyle = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            foreach (string pn in new string[] { "- 1 -", "1", "第 1 页", "第 1 页 / 共 N 页", "1 / N", "无页码" }) _cbPageNumStyle.Items.Add(pn);
            _cbPageNumStyle.SelectedIndex = 0;
            fPnW.Children.Add(_cbPageNumStyle);
            Grid.SetColumn(fPnW, 0); fg.Children.Add(fPnW);

            StackPanel fAlW = new StackPanel();
            fAlW.Children.Add(new TextBlock { Text = "页脚对齐", FontSize = 10, Foreground = MutedBrush });
            _cbFooterAlign = new ComboBox { Margin = new Thickness(0, 1, 0, 0) };
            _cbFooterAlign.Items.Add("左对齐"); _cbFooterAlign.Items.Add("居中"); _cbFooterAlign.Items.Add("右对齐");
            _cbFooterAlign.SelectedIndex = 1;
            fAlW.Children.Add(_cbFooterAlign);
            Grid.SetColumn(fAlW, 1); fg.Children.Add(fAlW);
            hfCard.Children.Add(fg);

            hfCard.Children.Add(new TextBlock { Text = "页脚附加文字（可选）", FontSize = 10, Foreground = MutedBrush });
            _tbFooterText = new TextBox { Margin = new Thickness(0, 1, 0, 5) };
            hfCard.Children.Add(_tbFooterText);

            WrapPanel hfOpts = new WrapPanel { Margin = new Thickness(0, 0, 0, 6) };
            _chkDiffFirstPage = new CheckBox { Content = "首页不同（封面无页眉页码）", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 10, 2) };
            _chkAllSections = new CheckBox { Content = "应用到全文所有节", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 10, 2) };
            _chkExcludeCoverNum = new CheckBox { Content = "封面不计入页码（正文从第 1 页起算）", IsChecked = false, FontSize = 10.5, Foreground = AccentBrush, Margin = new Thickness(0, 0, 0, 2) };
            _chkExcludeCoverNum.Checked += delegate { if (_chkDiffFirstPage != null) _chkDiffFirstPage.IsChecked = true; };
            hfOpts.Children.Add(_chkDiffFirstPage);
            hfOpts.Children.Add(_chkAllSections);
            hfOpts.Children.Add(_chkExcludeCoverNum);
            hfCard.Children.Add(hfOpts);

            WrapPanel hfBtns = new WrapPanel();
            hfBtns.Children.Add(StyledButton("应用页眉页脚", "PrimaryBtnStyle", delegate
            {
                RunAction("设置页眉页脚", delegate
                {
                    HeaderFooterSpec spec = ReadHeaderFooterSpecFromUi();
                    _word.ApplyHeaderFooter(spec, _trackToggle.IsChecked == true);
                    SetStatus("已应用页眉与页脚设置" + (spec.DifferentFirstPage ? "（已启用首页不同）" : ""));
                });
            }));
            hfBtns.Children.Add(StyledButton("清页眉", "SecondaryBtnStyle", delegate
            {
                RunAction("清除页眉", delegate
                {
                    _word.ClearHeaderFooter(true, _chkAllSections.IsChecked == true, _trackToggle.IsChecked == true);
                    SetStatus("已清除页眉");
                });
            }));
            hfBtns.Children.Add(StyledButton("全清", "SecondaryBtnStyle", delegate
            {
                RunAction("清除页眉页脚", delegate
                {
                    _word.ClearHeaderFooter(false, _chkAllSections.IsChecked == true, _trackToggle.IsChecked == true);
                    SetStatus("已清除页眉与页脚");
                });
            }));
            hfCard.Children.Add(hfBtns);
            sp.Children.Add(WrapCard(hfCard));

            // Margins card (moved from Tab 4 into Tab 5 封面页眉)
            StackPanel mBody = new StackPanel();
            mBody.Children.Add(SectionTitle("页面边距（cm）"));
            Grid mGrid = new Grid { Margin = new Thickness(0, 3, 0, 6) };
            mGrid.ColumnDefinitions.Add(new ColumnDefinition());
            mGrid.ColumnDefinitions.Add(new ColumnDefinition());
            mGrid.RowDefinitions.Add(new RowDefinition());
            mGrid.RowDefinitions.Add(new RowDefinition());
            _tbMarginTop = AddMiniField(mGrid, 0, 0, "上边距:", "2.54");
            _tbMarginBottom = AddMiniField(mGrid, 0, 1, "下边距:", "2.54");
            _tbMarginLeft = AddMiniField(mGrid, 1, 0, "左边距:", "3.17");
            _tbMarginRight = AddMiniField(mGrid, 1, 1, "右边距:", "3.17");
            mBody.Children.Add(mGrid);
            WrapPanel mBtns = new WrapPanel();
            mBtns.Children.Add(StyledButton("应用页边距", "PrimaryBtnStyle", delegate
            {
                RunAction("应用页边距", delegate
                {
                    _word.ApplyPageMarginsCm(
                        ParseD(_tbMarginTop.Text, 2.54),
                        ParseD(_tbMarginBottom.Text, 2.54),
                        ParseD(_tbMarginLeft.Text, 3.17),
                        ParseD(_tbMarginRight.Text, 3.17), 1.5, 1.75);
                    if (_rulerWindow != null) _rulerWindow.RefreshPageWidthNow();
                    SetStatus("已更新页面边距");
                });
            }));
            mBtns.Children.Add(ChipButton("论文边距", delegate { SetMarginsUi(2.54, 2.54, 3.0, 2.5); }));
            mBtns.Children.Add(ChipButton("公文边距", delegate { SetMarginsUi(3.7, 3.5, 2.8, 2.6); }));
            mBtns.Children.Add(ChipButton("窄边距", delegate { SetMarginsUi(1.27, 1.27, 1.27, 1.27); }));
            mBody.Children.Add(mBtns);
            sp.Children.Add(WrapCard(mBody));

            return sp;
        }

        private UIElement BuildRulerTab()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 3, 2, 8) };

            StackPanel rBody = new StackPanel();
            DockPanel rHead = new DockPanel();
            Button btnSync = StyledButton("读取当前", "SecondaryBtnStyle", delegate { LoadRulerFromWord(); });
            btnSync.Margin = new Thickness(0);
            btnSync.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnSync, Dock.Right);
            rHead.Children.Add(btnSync);
            rHead.Children.Add(SectionTitle("段落缩进"));
            rBody.Children.Add(rHead);

            _nsFirstLine = AddNumericSlider(rBody, "首行缩进 (字)", 0, 6, 0.5, 2.0, delegate(double v) { PushIndentFromSliders(); });
            _nsHanging = AddNumericSlider(rBody, "悬挂缩进 (字)", 0, 6, 0.5, 0.0, delegate(double v) { PushIndentFromSliders(); });
            _nsLeftIndent = AddNumericSlider(rBody, "左缩进 (字)", 0, 10, 0.5, 0.0, delegate(double v) { PushIndentFromSliders(); });
            _nsRightIndent = AddNumericSlider(rBody, "右缩进 (字)", 0, 10, 0.5, 0.0, delegate(double v) { PushIndentFromSliders(); });

            Button btnSyncSimilar = StyledButton("同步此段落设置到全文同类段落", "SecondaryBtnStyle", delegate
            {
                RunAction("同步段落设置", delegate
                {
                    _word.SyncCurrentParagraphRulerToSimilar();
                    SetStatus("已同步到全文同类段落");
                });
            });
            btnSyncSimilar.Margin = new Thickness(0, 5, 0, 0);
            rBody.Children.Add(btnSyncSimilar);
            sp.Children.Add(WrapCard(rBody));

            // Vertical spacing card
            StackPanel vBody = new StackPanel();
            vBody.Children.Add(SectionTitle("垂直留白与行距"));
            _nsBeforePt = AddNumericSlider(vBody, "段前距 (磅)", 0, 60, 1, 0, delegate(double v) { PushSpacingFromSliders(); });
            _nsAfterPt = AddNumericSlider(vBody, "段后距 (磅)", 0, 60, 1, 0, delegate(double v) { PushSpacingFromSliders(); });

            DockPanel ruleRow = new DockPanel { Margin = new Thickness(0, 4, 0, 2) };
            _cbLineRule = new ComboBox { Width = 108 };
            _cbLineRule.Items.Add("倍距");
            _cbLineRule.Items.Add("固定值(磅)");
            _cbLineRule.SelectedIndex = 0;
            _cbLineRule.SelectionChanged += delegate
            {
                if (_updatingUi || _nsLineVal == null) return;
                _updatingUi = true;
                if (_cbLineRule.SelectedIndex == 1)
                {
                    _nsLineVal.Slider.Minimum = 10; _nsLineVal.Slider.Maximum = 60; _nsLineVal.Slider.TickFrequency = 1;
                    _nsLineVal.SetSilent(28);
                }
                else
                {
                    _nsLineVal.Slider.Minimum = 0.8; _nsLineVal.Slider.Maximum = 3.5; _nsLineVal.Slider.TickFrequency = 0.05;
                    _nsLineVal.SetSilent(1.5);
                }
                _updatingUi = false;
                PushSpacingFromSliders();
            };
            DockPanel.SetDock(_cbLineRule, Dock.Right);
            ruleRow.Children.Add(_cbLineRule);
            ruleRow.Children.Add(new TextBlock { Text = "行距模式", VerticalAlignment = VerticalAlignment.Center, FontSize = 11, Foreground = MutedBrush });
            vBody.Children.Add(ruleRow);

            _nsLineVal = AddNumericSlider(vBody, "行距数值", 0.8, 3.5, 0.05, 1.5, delegate(double v) { PushSpacingFromSliders(); });
            sp.Children.Add(WrapCard(vBody));

            return sp;
        }

        private UIElement BuildTemplateTab()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 3, 2, 8) };

            // Citation & Reference Audit [Beta] Card — distinct slate/indigo palette so top amber paragraph _diagBanner always coexists clearly!
            _fakeCiteBannerCard = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(248, 250, 252)),
                BorderBrush = new SolidColorBrush(Color.FromRgb(203, 213, 225)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(10, 8, 10, 8),
                Margin = new Thickness(0, 0, 0, 8)
            };
            StackPanel fcStack = new StackPanel();
            DockPanel fcHead = new DockPanel { Margin = new Thickness(0, 0, 0, 3) };
            Border betaBadge = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(224, 231, 255)),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(5, 1, 5, 1),
                Margin = new Thickness(0, 0, 6, 0),
                VerticalAlignment = VerticalAlignment.Center,
                Child = new TextBlock { Text = "Beta", FontSize = 9.5, FontWeight = FontWeights.SemiBold, Foreground = new SolidColorBrush(Color.FromRgb(67, 56, 202)) }
            };
            DockPanel.SetDock(betaBadge, Dock.Left);
            fcHead.Children.Add(betaBadge);

            _chkBetaAutoAudit = new CheckBox
            {
                Content = "自动识别引用",
                IsChecked = _settings != null && _settings.AutoCitationAuditEnabled,
                FontSize = 10.5,
                Foreground = MutedBrush,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(6, 0, 0, 0),
                ToolTip = "默认关闭以加快 Word 启动速度；开启后打开/切换文档时自动扫描引用关系"
            };
            _chkBetaAutoAudit.Click += delegate
            {
                if (_settings == null) _settings = new UserSettings();
                _settings.AutoCitationAuditEnabled = _chkBetaAutoAudit.IsChecked == true;
                TemplateParser.SaveUserSettings(_settings);
                if (_settings.AutoCitationAuditEnabled)
                {
                    RefreshAutoFakeCitationCheck(true);
                }
                else
                {
                    UpdateFakeCitationBanner(new List<CitationAuditItem>());
                    SetStatus("已关闭自动识别引用关系（Beta），重启 Word 更流畅");
                }
            };
            DockPanel.SetDock(_chkBetaAutoAudit, Dock.Right);
            fcHead.Children.Add(_chkBetaAutoAudit);

            _fakeCiteBannerTitle = new TextBlock
            {
                Text = "引用关系识别（默认关闭）",
                FontSize = 11.2,
                FontWeight = FontWeights.SemiBold,
                Foreground = TextBrush,
                VerticalAlignment = VerticalAlignment.Center,
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            fcHead.Children.Add(_fakeCiteBannerTitle);
            fcStack.Children.Add(fcHead);

            _fakeCiteBannerDesc = new TextBlock
            {
                Text = "默认关闭以保持启动流畅。如需在套模板/改号前核对引用与题注，可点击下方手动打开工作台。",
                FontSize = 10.2,
                Foreground = MutedBrush,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 1, 0, 6)
            };
            StackPanel fcBtns = new StackPanel { Orientation = Orientation.Horizontal };
            _btnOpenFakeCiteFromBanner = StyledButton("打开核对工作台 (Beta)", "SecondaryBtnStyle", delegate { OpenFakeCitationWindow(false); });
            _btnOpenFakeCiteFromBanner.Margin = new Thickness(0, 0, 6, 0);
            _btnOpenFakeCiteFromBanner.VerticalAlignment = VerticalAlignment.Center;
            fcBtns.Children.Add(_btnOpenFakeCiteFromBanner);
            _btnRescanFakeBanner = StyledButton("手动扫描", "SecondaryBtnStyle", delegate { RefreshAutoFakeCitationCheck(true); });
            _btnRescanFakeBanner.Margin = new Thickness(0);
            _btnRescanFakeBanner.VerticalAlignment = VerticalAlignment.Center;
            fcBtns.Children.Add(_btnRescanFakeBanner);
            fcStack.Children.Add(_fakeCiteBannerDesc);
            fcStack.Children.Add(fcBtns);
            _fakeCiteBannerCard.Child = fcStack;
            sp.Children.Add(_fakeCiteBannerCard);

            StackPanel card = new StackPanel();
            card.Children.Add(SectionTitle("第 1 步：导入或选择文档模板"));
            WrapPanel actions = new WrapPanel { Margin = new Thickness(0, 2, 0, 6) };
            actions.Children.Add(StyledButton("导入 .docx/.dotx 模板", "PrimaryBtnStyle", delegate
            {
                OpenFileDialog dlg = new OpenFileDialog { Filter = "Word 模板或范文 (*.docx;*.dotx)|*.docx;*.dotx" };
                if (dlg.ShowDialog() == true)
                {
                    RunAction("解析模板", delegate
                    {
                        DocumentTemplate parsed = TemplateParser.ParseDocxTemplate(dlg.FileName);
                        _templates.Add(parsed);
                        _activeTemplate = parsed;
                        RefreshTemplatesDropdown();
                        SetStatus("已解析模板「" + parsed.Name + "」");
                    });
                }
            }));
            actions.Children.Add(ChipButton("从当前文档提取", delegate
            {
                RunAction("提取模板", delegate
                {
                    DocumentTemplate ext = _word.ExtractTemplateFromActiveDoc();
                    _templates.Add(ext);
                    _activeTemplate = ext;
                    RefreshTemplatesDropdown();
                    SetStatus("已从当前文档提取模板规范");
                });
            }));
            card.Children.Add(actions);

            _cbTemplates = new ComboBox { Margin = new Thickness(0, 0, 0, 6) };
            _cbTemplates.SelectionChanged += delegate
            {
                if (_cbTemplates.SelectedIndex >= 0 && _cbTemplates.SelectedIndex < _templates.Count)
                {
                    _activeTemplate = _templates[_cbTemplates.SelectedIndex];
                    UpdateTemplatePreview();
                }
            };
            card.Children.Add(_cbTemplates);

            Border pBox = new Border
            {
                Background = BgBrush,
                BorderBrush = CardBorderBrush,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(7),
                Padding = new Thickness(9),
                Margin = new Thickness(0, 0, 0, 8)
            };
            _tplPreviewText = new TextBlock { FontSize = 11, Foreground = TextBrush, TextWrapping = TextWrapping.Wrap, LineHeight = 19 };
            pBox.Child = _tplPreviewText;
            card.Children.Add(pBox);

            WrapPanel applyRow = new WrapPanel();
            applyRow.Children.Add(StyledButton("一键应用到当前文档", "PrimaryBtnStyle", delegate
            {
                if (_activeTemplate == null) return;
                RunAction("应用模板", delegate
                {
                    SetStatus(_word.ApplyTemplateToActiveDoc(_activeTemplate, _trackToggle.IsChecked == true));
                });
            }));
            applyRow.Children.Add(ChipButton("保存到模板库", delegate
            {
                List<DocumentTemplate> customs = _templates.FindAll(delegate(DocumentTemplate t) { return t.Source != "builtin"; });
                TemplateParser.SaveCustomTemplates(customs);
                SetStatus("已保存 " + customs.Count + " 个自定义模板");
            }));
            card.Children.Add(applyRow);
            sp.Children.Add(WrapCard(card));

            StackPanel promoteCard = new StackPanel();
            promoteCard.Children.Add(SectionTitle("标题识别与规范化"));
            promoteCard.Children.Add(WideButton("伪标题批量转正规标题 (1/2/3)", "自动识别「1 引言 / 1.1 / 第一章」，按当前模板统一样式与层级编号", delegate
            {
                RunAction("提升标题", delegate
                {
                    int p = _word.PromoteFakeHeadings(_activeTemplate, false, _trackToggle.IsChecked == true);
                    SetStatus("已识别提升 " + p + " 个伪标题，并按当前模板统一样式与编号");
                });
            }));
            sp.Children.Add(WrapCard(promoteCard));

            Border nextTpl = new Border { Margin = new Thickness(0, 2, 0, 4) };
            nextTpl.Child = StyledButton("下一步：② 确定标题与导航 →", "PrimaryBtnStyle", delegate { SelectMainTab(1); });
            sp.Children.Add(nextTpl);
            return sp;
        }

        private UIElement BuildAssetsTab()
        {
            Grid host = new Grid { Margin = new Thickness(0, 2, 0, 0) };
            host.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            host.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });

            Border subBar = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                CornerRadius = new CornerRadius(8),
                Padding = new Thickness(2),
                Margin = new Thickness(0, 0, 0, 6)
            };
            UniformGrid sg = new UniformGrid { Columns = 2, Rows = 2 };
            string[] subLabels = new string[] { "参考文献", "图片池", "表格 / 三线表", "原生公式" };
            _assetSubBtns = new Button[4];
            for (int i = 0; i < 4; i++)
            {
                int idx = i;
                Button b = new Button { Content = subLabels[i], Margin = new Thickness(1), Style = (Style)Resources["NavTabBtnStyle"] };
                b.Click += delegate { SelectAssetSubTab(idx); };
                _assetSubBtns[i] = b;
                sg.Children.Add(b);
            }
            subBar.Child = sg;
            Grid.SetRow(subBar, 0);
            host.Children.Add(subBar);

            // Sub 0: References
            StackPanel refTab = new StackPanel { Margin = new Thickness(0, 0, 2, 8) };
            StackPanel refAdd = new StackPanel();
            refAdd.Children.Add(SectionTitle("DOI 在线解析（Crossref 免费接口）"));
            DockPanel doiRow = new DockPanel { Margin = new Thickness(0, 2, 0, 6) };
            Button btnDoi = StyledButton("DOI 查询", "PrimaryBtnStyle", delegate { HandleFetchDoi(); });
            btnDoi.Margin = new Thickness(0);
            btnDoi.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(btnDoi, Dock.Right);
            doiRow.Children.Add(btnDoi);
            _tbDoi = new TextBox { Margin = new Thickness(0, 0, 4, 0), ToolTip = "例如: 10.1038/s41586-021-03819-2" };
            doiRow.Children.Add(_tbDoi);
            refAdd.Children.Add(doiRow);
            refAdd.Children.Add(SectionTitle("离线导入 BibTeX / 知网文本"));
            _tbRefRaw = new TextBox { Height = 64, AcceptsReturn = true, TextWrapping = TextWrapping.Wrap, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Margin = new Thickness(0, 2, 0, 5) };
            refAdd.Children.Add(_tbRefRaw);
            DockPanel pRow = new DockPanel();
            _cbRefStyle = new ComboBox { Width = 96 };
            foreach (string st in new string[] { "GBT7714", "APA", "IEEE" }) _cbRefStyle.Items.Add(st);
            _cbRefStyle.SelectedIndex = 0;
            _cbRefStyle.SelectionChanged += delegate { RefreshRefListUi(); };
            DockPanel.SetDock(_cbRefStyle, Dock.Right);
            pRow.Children.Add(_cbRefStyle);
            Button btnParseRef = StyledButton("解析加入文献池", "SecondaryBtnStyle", delegate
            {
                string raw = _tbRefRaw.Text.Trim();
                if (raw.Length == 0) { SetStatus("请先粘贴 BibTeX 或参考文献文本"); return; }
                List<ReferenceItem> parsed = raw.Contains("@") ? ChineseTypography.ParseBibTeX(raw) : ChineseTypography.ParsePlainReferenceLines(raw);
                for (int i = 0; i < parsed.Count; i++) parsed[i].IsUserAdded = true;
                _references.AddRange(parsed);
                PersistAssetDraftsForActiveDoc();
                _tbRefRaw.Text = "";
                RefreshRefListUi();
                SetStatus("已加入本文档文献池 " + parsed.Count + " 条参考文献");
            });
            btnParseRef.Margin = new Thickness(0, 0, 4, 0);
            btnParseRef.VerticalAlignment = VerticalAlignment.Center;
            pRow.Children.Add(btnParseRef);
            refAdd.Children.Add(pRow);
            refTab.Children.Add(WrapCard(refAdd));

            StackPanel refPool = new StackPanel();
            refPool.Children.Add(SectionTitle("当前文档文献池（按文档独立识别）"));
            WrapPanel refActions = new WrapPanel { Margin = new Thickness(0, 0, 0, 4) };
            refActions.Children.Add(StyledButton("扫描文档文献", "PrimaryBtnStyle", delegate
            {
                RunAction("扫描文档文献", delegate { SyncReferencesForActiveDoc(true); });
            }));
            refActions.Children.Add(StyledButton("更新文末列表", "SecondaryBtnStyle", delegate
            {
                RunAction("更新参考文献", delegate
                {
                    _word.SyncBibliography(_references, Convert.ToString(_cbRefStyle.SelectedItem), _trackToggle.IsChecked == true);
                    SetStatus("已同步文末参考文献列表");
                });
            }));
            refActions.Children.Add(StyledButton("清空", "SecondaryBtnStyle", delegate
            {
                if (_references.Count == 0) { SetStatus("文献池已为空"); return; }
                _references.Clear();
                PersistAssetDraftsForActiveDoc();
                RefreshRefListUi();
                SetStatus("已清空当前文档文献池");
            }));
            refActions.Children.Add(StyledButton("扫描伪引用", "PrimaryBtnStyle", delegate { OpenFakeCitationWindow(); }));
            refPool.Children.Add(refActions);
            _refListPanel = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
            refPool.Children.Add(_refListPanel);
            refTab.Children.Add(WrapCard(refPool));

            // Sub 1: Images
            StackPanel imgTab = new StackPanel { Margin = new Thickness(0, 0, 2, 8) };

            // Image Width Exact Adjust card — ALWAYS visible at TOP of 图片池 (just like 表格行高精确调节 in 表格 / 三线表)
            _imageRulerPanel = new StackPanel();
            _imageRulerPanel.Children.Add(SectionTitle("图片宽度精确调节（cm）"));
            _lblImgSelectionHint = new TextBlock
            {
                Text = "在文档中点击选中任意图片后，拖动滑块可实时等比缩放：",
                FontSize = 10.5,
                Foreground = MutedBrush,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 0, 0, 4)
            };
            _imageRulerPanel.Children.Add(_lblImgSelectionHint);
            _nsImgWidth = AddNumericSlider(_imageRulerPanel, "宽度 (cm)", 2, 18, 0.5, 14, delegate(double v)
            {
                if (_updatingUi || _imgWidthDebounce == null) return;
                _imgWidthDebounce.Stop();
                _imgWidthDebounce.Start();
            });
            WrapPanel imgWActions = new WrapPanel { Margin = new Thickness(0, 4, 0, 0) };
            imgWActions.Children.Add(StyledButton("应用到选中图片", "PrimaryBtnStyle", delegate
            {
                RunAction("调整图片宽度", delegate
                {
                    double w = _nsImgWidth.Slider.Value;
                    _word.ApplySelectedImageWidthCm(w, true);
                    SetStatus(string.Format("已将选中图片等比调整为 {0:0.##} cm 并居中", w));
                    PollWordSelection(true);
                });
            }));
            foreach (double presetW in new double[] { 7.0, 12.0, 14.0, 15.0 })
            {
                double pw = presetW;
                imgWActions.Children.Add(ChipButton(pw.ToString("0") + "cm", delegate
                {
                    _updatingUi = true;
                    _nsImgWidth.SetSilent(pw);
                    _updatingUi = false;
                    try
                    {
                        _word.ApplySelectedImageWidthCm(pw, true);
                        SetStatus(string.Format("已将选中图片调整为 {0:0} cm 并居中", pw));
                        PollWordSelection(true);
                    }
                    catch
                    {
                        SetStatus(string.Format("已设为 {0:0} cm，请在文档中选中图片后点击「应用到选中图片」", pw));
                    }
                }));
            }
            imgWActions.Children.Add(StyledButton("统一全文图片", "SecondaryBtnStyle", delegate
            {
                RunAction("统一全文图片宽度", delegate
                {
                    double w = _nsImgWidth.Slider.Value;
                    int n = _word.FormatAllImagesInDoc(w, _trackToggle.IsChecked == true);
                    SetStatus(string.Format("已将全文 {0} 张图片统一等比设为 {1:0.##} cm", n, w));
                });
            }));
            _imageRulerPanel.Children.Add(imgWActions);
            _imageRulerCard = WrapCard(_imageRulerPanel);
            _imageRulerCard.Visibility = Visibility.Visible;
            imgTab.Children.Add(_imageRulerCard);

            StackPanel imgAdd = new StackPanel();
            imgAdd.Children.Add(SectionTitle("待插图片池（按文档独立保存）"));
            imgAdd.Children.Add(StyledButton("+ 添加本地图片（可多选）", "PrimaryBtnStyle", delegate
            {
                OpenFileDialog dlg = new OpenFileDialog { Multiselect = true, Filter = "图片 (*.png;*.jpg;*.jpeg;*.bmp;*.webp)|*.png;*.jpg;*.jpeg;*.bmp;*.webp" };
                if (dlg.ShowDialog() == true)
                {
                    foreach (string fp in dlg.FileNames)
                    {
                        _images.Add(new ImageAssetItem { FilePath = fp, Caption = Path.GetFileNameWithoutExtension(fp), WidthCm = 14.0 });
                    }
                    PersistAssetDraftsForActiveDoc();
                    RefreshImagePoolUi();
                    SetStatus("已添加 " + dlg.FileNames.Length + " 张图片（已绑定当前文档）");
                }
            }));
            StackPanel figAlignRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 0) };
            figAlignRow.Children.Add(new TextBlock { Text = "图名对齐:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _cbFigCaptionAlign = MakeAlignCombo();
            figAlignRow.Children.Add(_cbFigCaptionAlign);
            Button btnApplyFigAlign = StyledButton("应用全文图名", "SecondaryBtnStyle", delegate
            {
                RunAction("统一图名对齐", delegate
                {
                    int align = GetAlignFromCombo(_cbFigCaptionAlign);
                    int n = _word.AlignAllCaptions("figure", align, _trackToggle.IsChecked == true);
                    SetStatus("已将全文 " + n + " 条图名设为" + (align == 0 ? "居左" : "居中"));
                });
            });
            btnApplyFigAlign.Margin = new Thickness(0);
            btnApplyFigAlign.VerticalAlignment = VerticalAlignment.Center;
            figAlignRow.Children.Add(btnApplyFigAlign);
            imgAdd.Children.Add(figAlignRow);
            _imgPoolPanel = new StackPanel { Margin = new Thickness(0, 6, 0, 0) };
            imgAdd.Children.Add(_imgPoolPanel);
            imgTab.Children.Add(WrapCard(imgAdd));

            StackPanel figScan = new StackPanel();
            DockPanel fsh = new DockPanel();
            StackPanel figBtns = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnRenFig = StyledButton("重排图编号", "SecondaryBtnStyle", delegate
            {
                RunAction("重排图编号", delegate
                {
                    bool norm = _chkNormFigFmt == null || _chkNormFigFmt.IsChecked == true;
                    int n = _word.RenumberAllCaptions("figure", norm, _trackToggle.IsChecked == true);
                    RefreshDocumentObjectScansSilent();
                    SetStatus("已重排 " + n + " 个图编号" + (norm ? "、统一居中规范格式" : "") + "并更新全部交叉引用");
                });
            });
            btnRenFig.Margin = new Thickness(0, 0, 4, 0);
            btnRenFig.VerticalAlignment = VerticalAlignment.Center;
            figBtns.Children.Add(btnRenFig);
            Button btnScanFig = StyledButton("扫描已有图", "SecondaryBtnStyle", delegate { RefreshDocumentObjectScans(); });
            btnScanFig.Margin = new Thickness(0);
            btnScanFig.VerticalAlignment = VerticalAlignment.Center;
            figBtns.Children.Add(btnScanFig);
            DockPanel.SetDock(figBtns, Dock.Right);
            fsh.Children.Add(figBtns);
            fsh.Children.Add(SectionTitle("文档已有图（插引用 / 定位）"));
            figScan.Children.Add(fsh);
            _chkNormFigFmt = new CheckBox { Content = "重排/调整从属时统一图名与图片居中规范格式", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 4, 0, 2) };
            figScan.Children.Add(_chkNormFigFmt);
            _docFigListPanel = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
            figScan.Children.Add(_docFigListPanel);
            imgTab.Children.Add(WrapCard(figScan));

            // Sub 2: Tables (Pool & Scan TOP -> Normal Table Editor -> Merged Width/Height Card)
            StackPanel tblTab = new StackPanel { Margin = new Thickness(0, 0, 2, 8) };

            // Card 1 (TOP): Excel / CSV Table Pool (supports both Normal Table and Three-Line Table)
            StackPanel tblAdd = new StackPanel();
            tblAdd.Children.Add(SectionTitle("Excel / CSV 表格池（按文档独立保存）"));
            _tbTableCaption = new TextBox { Margin = new Thickness(0, 2, 0, 4), Text = "实验结果对比" };
            tblAdd.Children.Add(_tbTableCaption);
            _tbTableCsv = new TextBox
            {
                Height = 64, AcceptsReturn = true, TextWrapping = TextWrapping.Wrap,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Text = "方案,准确率,耗时\n基线模型,82.4%,120ms\n本文方案,95.2%,96ms",
                Margin = new Thickness(0, 0, 0, 5)
            };
            tblAdd.Children.Add(_tbTableCsv);
            tblAdd.Children.Add(StyledButton("加入表格池", "PrimaryBtnStyle", delegate
            {
                TableAssetItem item = ParseTableCsv(_tbTableCaption.Text, _tbTableCsv.Text);
                if (item == null) { SetStatus("表格数据不能为空"); return; }
                _tables.Add(item);
                PersistAssetDraftsForActiveDoc();
                RefreshTablePoolUi();
                SetStatus("已加入表格「" + item.Caption + "」（已绑定当前文档）");
            }));
            _tablePoolPanel = new StackPanel { Margin = new Thickness(0, 6, 0, 0) };
            tblAdd.Children.Add(_tablePoolPanel);
            tblTab.Children.Add(WrapCard(tblAdd));

            // Card 2 (TOP): Scan existing tables + Renumber
            StackPanel tblScan = new StackPanel();
            DockPanel tsh = new DockPanel();
            StackPanel tblHeaderBtns = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnRenTbl = StyledButton("重排表编号", "SecondaryBtnStyle", delegate
            {
                RunAction("重排表编号", delegate
                {
                    bool norm = _chkNormTblFmt == null || _chkNormTblFmt.IsChecked == true;
                    int n = _word.RenumberAllCaptions("table", norm, _trackToggle.IsChecked == true);
                    RefreshDocumentObjectScansSilent();
                    SetStatus("已重排 " + n + " 个表编号" + (norm ? "、统一居中规范格式" : "") + "并更新全部交叉引用");
                });
            });
            btnRenTbl.Margin = new Thickness(0, 0, 4, 0);
            btnRenTbl.VerticalAlignment = VerticalAlignment.Center;
            tblHeaderBtns.Children.Add(btnRenTbl);
            Button btnScanTbl = StyledButton("扫描已有表", "SecondaryBtnStyle", delegate { RefreshDocumentObjectScans(); });
            btnScanTbl.Margin = new Thickness(0);
            btnScanTbl.VerticalAlignment = VerticalAlignment.Center;
            tblHeaderBtns.Children.Add(btnScanTbl);
            DockPanel.SetDock(tblHeaderBtns, Dock.Right);
            tsh.Children.Add(tblHeaderBtns);
            tsh.Children.Add(SectionTitle("文档已有表（插引用 / 定位）"));
            tblScan.Children.Add(tsh);
            _chkNormTblFmt = new CheckBox { Content = "重排/调整从属/补表题时统一表题与表格居中规范格式", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 4, 0, 2) };
            tblScan.Children.Add(_chkNormTblFmt);
            _docTableListPanel = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
            tblScan.Children.Add(_docTableListPanel);
            tblTab.Children.Add(WrapCard(tblScan));

            // Card 3: Portable Normal Table Editor
            StackPanel tblEditor = new StackPanel();
            tblEditor.Children.Add(SectionTitle("普通表格便携编辑器"));

            // Row 1: New blank standard table
            WrapPanel newTblRow = new WrapPanel { Margin = new Thickness(0, 2, 0, 5) };
            newTblRow.Children.Add(new TextBlock { Text = "行:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _tbNewTblRows = new TextBox { Width = 34, Text = "4", Margin = new Thickness(3, 0, 6, 0), VerticalAlignment = VerticalAlignment.Center };
            newTblRow.Children.Add(_tbNewTblRows);
            newTblRow.Children.Add(new TextBlock { Text = "列:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _tbNewTblCols = new TextBox { Width = 34, Text = "4", Margin = new Thickness(3, 0, 6, 0), VerticalAlignment = VerticalAlignment.Center };
            newTblRow.Children.Add(_tbNewTblCols);
            _cbTblBorderPreset = new ComboBox { Width = 86, Margin = new Thickness(0, 0, 6, 0), VerticalAlignment = VerticalAlignment.Center };
            foreach (string bp in new string[] { "全框线", "外粗内细", "仅横线", "无边框" }) _cbTblBorderPreset.Items.Add(bp);
            _cbTblBorderPreset.SelectedIndex = 0;
            newTblRow.Children.Add(_cbTblBorderPreset);
            _chkNewTblWithCaption = new CheckBox { Content = "带表题", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 6, 0) };
            newTblRow.Children.Add(_chkNewTblWithCaption);
            newTblRow.Children.Add(StyledButton("插入空白表", "PrimaryBtnStyle", delegate
            {
                RunAction("插入空白普通表格", delegate
                {
                    int nr = Math.Max(1, Math.Min(50, (int)Math.Round(ParseD(_tbNewTblRows.Text, 4))));
                    int nc = Math.Max(1, Math.Min(20, (int)Math.Round(ParseD(_tbNewTblCols.Text, 4))));
                    string cap = (_chkNewTblWithCaption.IsChecked == true && _tbTableCaption != null) ? _tbTableCaption.Text.Trim() : "";
                    string bp = GetSelectedBorderPresetKey();
                    int cAlign = GetAlignFromCombo(_cbTblCaptionAlign);
                    _word.InsertBlankStandardTableAtCursor(nr, nc, cap, bp, cAlign, _trackToggle.IsChecked == true);
                    RefreshDocumentObjectScansSilent();
                    SetStatus(string.Format("已插入 {0}×{1} 普通表格（{2}）", nr, nc, Convert.ToString(_cbTblBorderPreset.SelectedItem)));
                });
            }));
            tblEditor.Children.Add(newTblRow);

            // Row 2: Structure operations
            tblEditor.Children.Add(new TextBlock { Text = "行列与单元格结构：", FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 2, 0, 2) });
            WrapPanel structOps = new WrapPanel { Margin = new Thickness(0, 0, 0, 4) };
            structOps.Children.Add(ChipButton("上方插行", delegate { RunTableStruct("row_above", "已在上方插入 1 行"); }));
            structOps.Children.Add(ChipButton("下方插行", delegate { RunTableStruct("row_below", "已在下方插入 1 行"); }));
            structOps.Children.Add(ChipButton("左侧插列", delegate { RunTableStruct("col_left", "已在左侧插入 1 列"); }));
            structOps.Children.Add(ChipButton("右侧插列", delegate { RunTableStruct("col_right", "已在右侧插入 1 列"); }));
            structOps.Children.Add(ChipButton("删当前行", delegate { RunTableStruct("del_row", "已删除当前行"); }));
            structOps.Children.Add(ChipButton("删当前列", delegate { RunTableStruct("del_col", "已删除当前列"); }));
            structOps.Children.Add(ChipButton("合并单元格", delegate { RunTableStruct("merge", "已合并选中单元格"); }));
            tblEditor.Children.Add(structOps);

            // Row 3: Split cell
            StackPanel splitRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 6) };
            splitRow.Children.Add(new TextBlock { Text = "拆行:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _tbSplitRows = new TextBox { Width = 32, Text = "1", Margin = new Thickness(3, 0, 6, 0) };
            splitRow.Children.Add(_tbSplitRows);
            splitRow.Children.Add(new TextBlock { Text = "拆列:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _tbSplitCols = new TextBox { Width = 32, Text = "2", Margin = new Thickness(3, 0, 6, 0) };
            splitRow.Children.Add(_tbSplitCols);
            Button btnSplitCell = StyledButton("拆分当前格", "SecondaryBtnStyle", delegate
            {
                RunAction("拆分单元格", delegate
                {
                    int sr = Math.Max(1, Math.Min(10, (int)Math.Round(ParseD(_tbSplitRows.Text, 1))));
                    int sc = Math.Max(1, Math.Min(10, (int)Math.Round(ParseD(_tbSplitCols.Text, 2))));
                    _word.EditTableStructure("split", sr, sc, _trackToggle.IsChecked == true);
                    SetStatus(string.Format("已将当前单元格拆分为 {0} 行 × {1} 列", sr, sc));
                });
            });
            btnSplitCell.Margin = new Thickness(0);
            btnSplitCell.VerticalAlignment = VerticalAlignment.Center;
            splitRow.Children.Add(btnSplitCell);
            tblEditor.Children.Add(splitRow);

            // Row 4: Border presets
            tblEditor.Children.Add(new TextBlock { Text = "边框样式（可不转三线表）：", FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 0, 0, 2) });
            WrapPanel borderOps = new WrapPanel { Margin = new Thickness(0, 0, 0, 5) };
            borderOps.Children.Add(ChipButton("全框线", delegate { RunTableBorder("grid", "全框线"); }));
            borderOps.Children.Add(ChipButton("外粗内细", delegate { RunTableBorder("outer_bold", "外粗内细"); }));
            borderOps.Children.Add(ChipButton("仅横线", delegate { RunTableBorder("horizontal", "仅横线"); }));
            borderOps.Children.Add(ChipButton("无边框", delegate { RunTableBorder("none", "无边框"); }));
            borderOps.Children.Add(ChipButton("转三线表", delegate
            {
                RunAction("转三线表", delegate
                {
                    int hAlign = GetAlignFromCombo(_cbTblHeaderAlign);
                    _word.ConvertCurrentTableToThreeLine(hAlign, _trackToggle.IsChecked == true);
                    SetStatus("已将当前表格转为三线表（表头" + (hAlign == 0 ? "居左" : "居中") + "）");
                });
            }));
            tblEditor.Children.Add(borderOps);

            // Row 5: Cell alignment (Shading section removed as requested)
            StackPanel alignScopeRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 3) };
            alignScopeRow.Children.Add(new TextBlock { Text = "对齐范围:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _cbTblAlignScope = new ComboBox { Width = 88, Margin = new Thickness(4, 0, 6, 0) };
            _cbTblAlignScope.Items.Add("整张表格");
            _cbTblAlignScope.Items.Add("选中单元格");
            _cbTblAlignScope.SelectedIndex = 0;
            alignScopeRow.Children.Add(_cbTblAlignScope);
            Button btnCenterAllTbl = StyledButton("全表居中", "SecondaryBtnStyle", delegate
            {
                RunAction("全表居中", delegate
                {
                    _word.ApplyTableCellAlignment(1, 1, true, _trackToggle.IsChecked == true);
                    SetStatus("已将整张表格设为水平+垂直居中");
                });
            });
            btnCenterAllTbl.Margin = new Thickness(0);
            btnCenterAllTbl.VerticalAlignment = VerticalAlignment.Center;
            alignScopeRow.Children.Add(btnCenterAllTbl);
            tblEditor.Children.Add(alignScopeRow);

            WrapPanel alignOps = new WrapPanel { Margin = new Thickness(0, 0, 0, 5) };
            alignOps.Children.Add(ChipButton("左对齐", delegate { RunTableCellAlign(0, -1, "左对齐"); }));
            alignOps.Children.Add(ChipButton("水平居中", delegate { RunTableCellAlign(1, -1, "水平居中"); }));
            alignOps.Children.Add(ChipButton("右对齐", delegate { RunTableCellAlign(2, -1, "右对齐"); }));
            alignOps.Children.Add(ChipButton("两端对齐", delegate { RunTableCellAlign(3, -1, "两端对齐"); }));
            alignOps.Children.Add(ChipButton("顶对齐", delegate { RunTableCellAlign(-1, 0, "顶对齐"); }));
            alignOps.Children.Add(ChipButton("垂直居中", delegate { RunTableCellAlign(-1, 1, "垂直居中"); }));
            alignOps.Children.Add(ChipButton("底对齐", delegate { RunTableCellAlign(-1, 3, "底对齐"); }));
            tblEditor.Children.Add(alignOps);

            // Row 6: Layout & distribute
            tblEditor.Children.Add(new TextBlock { Text = "分布与布局自适应：", FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 2, 0, 2) });
            WrapPanel layoutOps = new WrapPanel { Margin = new Thickness(0, 0, 0, 5) };
            layoutOps.Children.Add(ChipButton("均分列宽", delegate { RunTableLayout("distribute_cols", "已均分各列宽度"); }));
            layoutOps.Children.Add(ChipButton("均分行高", delegate { RunTableLayout("distribute_rows", "已均分各行高度"); }));
            layoutOps.Children.Add(ChipButton("适应窗口", delegate { RunTableLayout("autofit_window", "已设为根据窗口自动调整"); }));
            layoutOps.Children.Add(ChipButton("适应内容", delegate { RunTableLayout("autofit_content", "已设为根据内容自动调整"); }));
            layoutOps.Children.Add(ChipButton("跨页表头", delegate { RunTableLayout("repeat_header", "已开启跨页重复表头与防断行"); }));
            layoutOps.Children.Add(ChipButton("整表居中", delegate { RunTableLayout("center_table", "已将整张表格居中对齐"); }));
            layoutOps.Children.Add(ChipButton("清格缩进", delegate { RunTableLayout("clear_cell_indent", "已清除单元格内多余缩进"); }));
            tblEditor.Children.Add(layoutOps);

            // Row 7: Caption & header alignment
            StackPanel tblCapAlignRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 0, 0) };
            tblCapAlignRow.Children.Add(new TextBlock { Text = "表题对齐:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _cbTblCaptionAlign = MakeAlignCombo();
            tblCapAlignRow.Children.Add(_cbTblCaptionAlign);
            Button btnApplyTblCap = StyledButton("应用全文表题", "SecondaryBtnStyle", delegate
            {
                RunAction("统一表题对齐", delegate
                {
                    int align = GetAlignFromCombo(_cbTblCaptionAlign);
                    int n = _word.AlignAllCaptions("table", align, _trackToggle.IsChecked == true);
                    SetStatus("已将全文 " + n + " 条表题设为" + (align == 0 ? "居左" : "居中"));
                });
            });
            btnApplyTblCap.Margin = new Thickness(0);
            btnApplyTblCap.VerticalAlignment = VerticalAlignment.Center;
            tblCapAlignRow.Children.Add(btnApplyTblCap);
            tblEditor.Children.Add(tblCapAlignRow);

            StackPanel tblHdrAlignRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 0) };
            tblHdrAlignRow.Children.Add(new TextBlock { Text = "表头行对齐:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _cbTblHeaderAlign = MakeAlignCombo();
            tblHdrAlignRow.Children.Add(_cbTblHeaderAlign);
            Button btnApplyTblHdr = StyledButton("应用当前表头", "SecondaryBtnStyle", delegate
            {
                RunAction("设置表头对齐", delegate
                {
                    int align = GetAlignFromCombo(_cbTblHeaderAlign);
                    _word.SetCurrentTableHeaderAlignment(align, _trackToggle.IsChecked == true);
                    SetStatus("已将当前表头行设为" + (align == 0 ? "居左" : "居中"));
                });
            });
            btnApplyTblHdr.Margin = new Thickness(0);
            btnApplyTblHdr.VerticalAlignment = VerticalAlignment.Center;
            tblHdrAlignRow.Children.Add(btnApplyTblHdr);
            tblEditor.Children.Add(tblHdrAlignRow);
            tblTab.Children.Add(WrapCard(tblEditor));

            // Card 4 (MERGED SINGLE CARD): Table Column Widths + Row Heights
            StackPanel tblSizeCard = new StackPanel();
            _tableColsPanel = new StackPanel();
            tblSizeCard.Children.Add(_tableColsPanel);

            tblSizeCard.Children.Add(new Border
            {
                Height = 1,
                Background = CardBorderBrush,
                Margin = new Thickness(0, 8, 0, 8)
            });

            tblSizeCard.Children.Add(SectionTitle("表格行高精确调节（cm）"));
            _nsHeaderRowH = AddNumericSlider(tblSizeCard, "表头行高 (cm)", 0.4, 2.5, 0.05, 0.85, delegate(double v) { });
            _nsDataRowH = AddNumericSlider(tblSizeCard, "数据行高 (cm)", 0.4, 2.5, 0.05, 0.65, delegate(double v) { });
            _chkExactRowH = new CheckBox { Content = "使用固定值（取消勾选为最小值，避免文字遮挡）", FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 2, 0, 5) };
            tblSizeCard.Children.Add(_chkExactRowH);
            WrapPanel thBtns = new WrapPanel();
            thBtns.Children.Add(StyledButton("应用行高到当前表", "PrimaryBtnStyle", delegate
            {
                ApplyTableRowHeights(_nsHeaderRowH.Slider.Value, _nsDataRowH.Slider.Value);
            }));
            thBtns.Children.Add(ChipButton("紧凑 0.55", delegate { _nsHeaderRowH.SetSilent(0.70); _nsDataRowH.SetSilent(0.55); ApplyTableRowHeights(0.70, 0.55); }));
            thBtns.Children.Add(ChipButton("标准 0.70", delegate { _nsHeaderRowH.SetSilent(0.85); _nsDataRowH.SetSilent(0.70); ApplyTableRowHeights(0.85, 0.70); }));
            thBtns.Children.Add(ChipButton("宽松 0.90", delegate { _nsHeaderRowH.SetSilent(1.05); _nsDataRowH.SetSilent(0.90); ApplyTableRowHeights(1.05, 0.90); }));
            tblSizeCard.Children.Add(thBtns);
            tblTab.Children.Add(WrapCard(tblSizeCard));

            // Sub 3: Standalone Click-to-Edit 2D Interactive Math Editor
            StackPanel eqTab = new StackPanel { Margin = new Thickness(0, 0, 2, 8) };
            StackPanel eqAdd = new StackPanel();
            eqAdd.Children.Add(SectionTitle("可视化公式编辑器（点击任意方框直接输入）"));

            _mathEditor = new InteractiveMathEditor { Margin = new Thickness(0, 2, 0, 4) };
            _mathEditor.FormulaChanged += delegate { UpdateWordMathOutput(); };
            _mathEditor.LoadPreset("quadratic");
            _mathEditor.ClearHistory();
            eqAdd.Children.Add(_mathEditor);
            eqAdd.Children.Add(new TextBlock
            {
                Text = "提示：点击蓝框直接输入；点击符号或按两次 ⌫ 可选中并删除整块；支持 Ctrl+Z 撤回 / Ctrl+Y 重做",
                FontSize = 9.5,
                Foreground = MutedBrush,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 0, 0, 5)
            });

            // Navigation & editing bar (Focusable=false so clicking never steals focus from editor!)
            UniformGrid eqNavRow = new UniformGrid { Columns = 8, Margin = new Thickness(0, 0, 0, 5) };
            eqNavRow.Children.Add(MakeMathActionKey("←", "左移", delegate { _mathEditor.MoveLeft(); }));
            eqNavRow.Children.Add(MakeMathActionKey("↑", "上移", delegate { _mathEditor.MoveUp(); }));
            eqNavRow.Children.Add(MakeMathActionKey("↓", "下移", delegate { _mathEditor.MoveDown(); }));
            eqNavRow.Children.Add(MakeMathActionKey("→", "右移/跳出", delegate { _mathEditor.MoveRight(); }));
            Button btnExitOut = MakeMathActionKey("出框", "跳到当前分式/根号外侧右侧 (Tab)", delegate { _mathEditor.ExitToOuterRight(); });
            btnExitOut.Foreground = AccentBrush;
            btnExitOut.FontWeight = FontWeights.SemiBold;
            eqNavRow.Children.Add(btnExitOut);
            eqNavRow.Children.Add(MakeMathActionKey("↶撤回", "撤回上一步 (Ctrl+Z)", delegate { _mathEditor.Undo(); }));
            eqNavRow.Children.Add(MakeMathActionKey("⌫", "删除 / 连按两次删整块", delegate { _mathEditor.Backspace(); }));
            eqNavRow.Children.Add(MakeMathActionKey("AC", "清空公式 (可撤回)", delegate { _mathEditor.Clear(); }));
            eqAdd.Children.Add(eqNavRow);

            // Categorized keypad tabs
            Border eqPadBar = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                CornerRadius = new CornerRadius(7),
                Padding = new Thickness(2),
                Margin = new Thickness(0, 0, 0, 4)
            };
            UniformGrid eqPadTabs = new UniformGrid { Columns = 4 };
            string[] eqTabLabels = new string[] { "常用", "微积分", "希腊", "矩阵/范例" };
            _eqPadBtns = new Button[4];
            for (int i = 0; i < 4; i++)
            {
                int idx = i;
                Button b = new Button { Content = eqTabLabels[i], Focusable = false, Margin = new Thickness(1), Padding = new Thickness(2, 3, 2, 3), FontSize = 10.5, Style = (Style)Resources["NavTabBtnStyle"] };
                b.Click += delegate { SelectEqPadTab(idx); };
                _eqPadBtns[i] = b;
                eqPadTabs.Children.Add(b);
            }
            eqPadBar.Child = eqPadTabs;
            eqAdd.Children.Add(eqPadBar);

            // Keypad Page 0: 常用 (direct AST editing!)
            UniformGrid padCommon = new UniformGrid { Columns = 4, Margin = new Thickness(0, 0, 0, 5) };
            padCommon.Children.Add(MakeMathPadKey("□/□", delegate { _mathEditor.InsertFraction(false); }));
            padCommon.Children.Add(MakeMathPadKey("x²", delegate { _mathEditor.InsertScript(true, false, "2"); }));
            padCommon.Children.Add(MakeMathPadKey("x□", delegate { _mathEditor.InsertScript(true, false, null); }));
            padCommon.Children.Add(MakeMathPadKey("x_□", delegate { _mathEditor.InsertScript(false, true, null); }));
            padCommon.Children.Add(MakeMathPadKey("√□", delegate { _mathEditor.InsertSqrt(false); }));
            padCommon.Children.Add(MakeMathPadKey("ⁿ√□", delegate { _mathEditor.InsertSqrt(true); }));
            padCommon.Children.Add(MakeMathPadKey("(□)", delegate { _mathEditor.InsertDelim("(", ")"); }));
            padCommon.Children.Add(MakeMathPadKey("|□|", delegate { _mathEditor.InsertDelim("|", "|"); }));
            padCommon.Children.Add(MakeMathPadKey("∑", "求和", delegate { _mathEditor.InsertBigOp("\u2211", "\u2211", true, true, null, null); }));
            padCommon.Children.Add(MakeMathPadKey("∫", "定积分", delegate { _mathEditor.InsertBigOp("\u222B", "\u222B", true, true, null, null); }));
            padCommon.Children.Add(MakeMathPadKey("π", delegate { _mathEditor.InsertChar("\u03C0", "\u03C0", false, true); }));
            padCommon.Children.Add(MakeMathPadKey("∞", delegate { _mathEditor.InsertChar("\u221E", "\u221E", false, false); }));
            padCommon.Children.Add(MakeMathPadKey("+", delegate { _mathEditor.InsertChar("+", "+", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("−", delegate { _mathEditor.InsertChar("\u2212", "-", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("×", delegate { _mathEditor.InsertChar("\u00D7", "\u00D7", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("÷", delegate { _mathEditor.InsertChar("\u00F7", "\u00F7", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("=", delegate { _mathEditor.InsertChar("=", "=", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("±", delegate { _mathEditor.InsertChar("\u00B1", "\u00B1", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("≤", delegate { _mathEditor.InsertChar("\u2264", "\u2264", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("≥", delegate { _mathEditor.InsertChar("\u2265", "\u2265", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("≠", delegate { _mathEditor.InsertChar("\u2260", "\u2260", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("≈", delegate { _mathEditor.InsertChar("\u2248", "\u2248", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("·", delegate { _mathEditor.InsertChar("\u22C5", "\u22C5", true, false); }));
            padCommon.Children.Add(MakeMathPadKey("→", delegate { _mathEditor.InsertChar("\u2192", "\u2192", true, false); }));

            // Keypad Page 1: 微积分 / 函数（纯符号键面，悬停显示中文说明；无默认 0/∞）
            UniformGrid padCalc = new UniformGrid { Columns = 4, Margin = new Thickness(0, 0, 0, 5) };
            padCalc.Children.Add(MakeMathPadKey("∑_□^□", "求和", delegate { _mathEditor.InsertBigOp("\u2211", "\u2211", true, true, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("∏_□^□", "连乘", delegate { _mathEditor.InsertBigOp("\u220F", "\u220F", true, true, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("∫_□^□", "定积分（空白上下限）", delegate { _mathEditor.InsertBigOp("\u222B", "\u222B", true, true, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("∫", "不定积分", delegate { _mathEditor.InsertBigOp("\u222B", "\u222B", false, false, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("lim_□", "极限", delegate { _mathEditor.InsertBigOp("lim", "lim", true, false, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("∂", "偏导符号", delegate { _mathEditor.InsertChar("\u2202", "\u2202", false, false); }));
            padCalc.Children.Add(MakeMathPadKey("∇", "梯度 / 算子", delegate { _mathEditor.InsertChar("\u2207", "\u2207", false, false); }));
            padCalc.Children.Add(MakeMathPadKey("dx", "微分 dx", delegate { _mathEditor.InsertChar("dx", "dx", false, true); }));
            padCalc.Children.Add(MakeMathPadKey("∬_□", "二重积分", delegate { _mathEditor.InsertBigOp("\u222C", "\u222C", true, false, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("∮_□", "曲线 / 环路积分", delegate { _mathEditor.InsertBigOp("\u222E", "\u222E", true, false, null, null); }));
            padCalc.Children.Add(MakeMathPadKey("e^□", "自然指数", delegate { _mathEditor.InsertChar("e", "e", false, true); _mathEditor.InsertScript(true, false, null); }));
            padCalc.Children.Add(MakeMathPadKey("ln", "自然对数", delegate { _mathEditor.InsertChar("ln", "ln", false, false); _mathEditor.InsertDelim("(", ")"); }));
            padCalc.Children.Add(MakeMathPadKey("log", "对数", delegate { _mathEditor.InsertChar("log", "log", false, false); _mathEditor.InsertScript(false, true, null); }));
            padCalc.Children.Add(MakeMathPadKey("sin", "正弦", delegate { _mathEditor.InsertChar("sin", "sin", false, false); _mathEditor.InsertDelim("(", ")"); }));
            padCalc.Children.Add(MakeMathPadKey("cos", "余弦", delegate { _mathEditor.InsertChar("cos", "cos", false, false); _mathEditor.InsertDelim("(", ")"); }));
            padCalc.Children.Add(MakeMathPadKey("tan", "正切", delegate { _mathEditor.InsertChar("tan", "tan", false, false); _mathEditor.InsertDelim("(", ")"); }));

            // Keypad Page 2: 希腊 / 符号
            UniformGrid padGreek = new UniformGrid { Columns = 6, Margin = new Thickness(0, 0, 0, 5) };
            string[] greekGlyphs = new string[]
            {
                "\u03B1", "\u03B2", "\u03B3", "\u03B4", "\u03B5", "\u03B8",
                "\u03BB", "\u03BC", "\u03BD", "\u03BE", "\u03C0", "\u03C1",
                "\u03C3", "\u03C4", "\u03C6", "\u03C8", "\u03C9", "\u0394",
                "\u03A3", "\u03A9", "\u03A6", "\u03A8", "\u2208", "\u2209",
                "\u2282", "\u2286", "\u222A", "\u2229", "\u2200", "\u2203"
            };
            for (int i = 0; i < greekGlyphs.Length; i++)
            {
                string gl = greekGlyphs[i];
                bool isOp = (i >= 22 && i <= 27);
                bool isIt = (i < 17);
                padGreek.Children.Add(MakeMathPadKey(gl, delegate { _mathEditor.InsertChar(gl, gl, isOp, isIt); }));
            }

            // Keypad Page 3: 矩阵 / 范例 (editable AST!)
            UniformGrid padTemplates = new UniformGrid { Columns = 2, Margin = new Thickness(0, 0, 0, 5) };
            padTemplates.Children.Add(MakeMathPadKey("2×2 矩阵", delegate { _mathEditor.LoadPreset("mat2"); }));
            padTemplates.Children.Add(MakeMathPadKey("3×3 矩阵", delegate { _mathEditor.LoadPreset("mat3"); }));
            padTemplates.Children.Add(MakeMathPadKey("方括号矩阵", delegate { _mathEditor.LoadPreset("bmat2"); }));
            padTemplates.Children.Add(MakeMathPadKey("分段函数", delegate { _mathEditor.LoadPreset("cases"); }));
            padTemplates.Children.Add(MakeMathPadKey("求根公式", delegate { _mathEditor.LoadPreset("quadratic"); }));
            padTemplates.Children.Add(MakeMathPadKey("高斯积分", delegate { _mathEditor.LoadPreset("gaussian"); }));
            padTemplates.Children.Add(MakeMathPadKey("正态分布", delegate { _mathEditor.LoadPreset("normal_dist"); }));
            padTemplates.Children.Add(MakeMathPadKey("欧拉公式", delegate { _mathEditor.LoadPreset("euler"); }));

            Grid eqPadHost = new Grid();
            _eqPadViews = new UIElement[] { padCommon, padCalc, padGreek, padTemplates };
            for (int i = 0; i < 4; i++) eqPadHost.Children.Add(_eqPadViews[i]);
            eqAdd.Children.Add(eqPadHost);
            SelectEqPadTab(0);

            // Live Translated Word Format Display
            DockPanel wmHeader = new DockPanel { Margin = new Thickness(0, 3, 0, 2) };
            Button btnCopyWm = StyledButton("复制", "SecondaryBtnStyle", delegate
            {
                try { Clipboard.SetText(_tbWordMathOutput.Text ?? ""); SetStatus("已复制 Word 公式格式文本"); } catch { }
            });
            btnCopyWm.Padding = new Thickness(7, 1, 7, 1);
            btnCopyWm.FontSize = 10;
            btnCopyWm.Focusable = false;
            DockPanel.SetDock(btnCopyWm, Dock.Right);
            wmHeader.Children.Add(btnCopyWm);
            wmHeader.Children.Add(new TextBlock { Text = "Word 公式格式（自动翻译，可直接插入）：", FontSize = 10, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            eqAdd.Children.Add(wmHeader);

            _tbWordMathOutput = new TextBox
            {
                IsReadOnly = true,
                Height = 40,
                TextWrapping = TextWrapping.Wrap,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Background = BgBrush,
                FontFamily = new FontFamily("Cambria Math, Consolas, Microsoft YaHei UI"),
                FontSize = 11.5,
                Margin = new Thickness(0, 0, 0, 6)
            };
            eqAdd.Children.Add(_tbWordMathOutput);
            UpdateWordMathOutput();

            WrapPanel eqInsertRow = new WrapPanel();
            eqInsertRow.Children.Add(StyledButton("插入居中编号公式", "PrimaryBtnStyle", delegate
            {
                string expr = _mathEditor.ToWordLinear();
                RunAction("插入居中编号公式", delegate
                {
                    string lbl = _word.InsertNativeEquationAtCursor(expr, true, false, _trackToggle.IsChecked == true);
                    RefreshEquationScans(false);
                    SetStatus("已插入居中原生公式 " + lbl + "（已添加交叉引用书签）");
                });
            }));
            eqInsertRow.Children.Add(StyledButton("插入行内公式", "SecondaryBtnStyle", delegate
            {
                string expr = _mathEditor.ToWordLinear();
                RunAction("插入行内公式", delegate
                {
                    _word.InsertNativeEquationAtCursor(expr, false, true, _trackToggle.IsChecked == true);
                    RefreshEquationScans(false);
                    SetStatus("已插入行内 Word 原生公式");
                });
            }));
            eqAdd.Children.Add(eqInsertRow);
            eqTab.Children.Add(WrapCard(eqAdd));

            StackPanel eqScan = new StackPanel();
            DockPanel esh = new DockPanel();
            StackPanel eqHeaderBtns = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            Button btnRenEq = StyledButton("重排公式编号", "SecondaryBtnStyle", delegate
            {
                RunAction("重排公式编号", delegate
                {
                    bool norm = _chkNormEqFmt == null || _chkNormEqFmt.IsChecked == true;
                    int n = _word.RenumberAllEquations(norm, _trackToggle.IsChecked == true);
                    RefreshEquationScans(false);
                    SetStatus("已重排 " + n + " 个公式编号" + (norm ? "、统一居中与右编号格式" : "") + "并更新全部交叉引用");
                });
            });
            btnRenEq.Margin = new Thickness(0, 0, 4, 0);
            btnRenEq.VerticalAlignment = VerticalAlignment.Center;
            eqHeaderBtns.Children.Add(btnRenEq);
            Button btnScanEq = StyledButton("扫描已有公式", "SecondaryBtnStyle", delegate { RefreshEquationScans(true); });
            btnScanEq.Margin = new Thickness(0);
            btnScanEq.VerticalAlignment = VerticalAlignment.Center;
            eqHeaderBtns.Children.Add(btnScanEq);
            DockPanel.SetDock(eqHeaderBtns, Dock.Right);
            esh.Children.Add(eqHeaderBtns);
            esh.Children.Add(SectionTitle("文档已有公式（插交叉引用 / 定位）"));
            eqScan.Children.Add(esh);

            _chkNormEqFmt = new CheckBox { Content = "重排/调整从属/加子公式时统一独立公式居中与右编号格式", IsChecked = true, FontSize = 10.5, Foreground = MutedBrush, Margin = new Thickness(0, 4, 0, 2) };
            eqScan.Children.Add(_chkNormEqFmt);

            StackPanel eqRefFmtRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 2) };
            eqRefFmtRow.Children.Add(new TextBlock { Text = "引用显示:", FontSize = 10.5, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            _cbEqRefFormat = new ComboBox { Width = 96, Margin = new Thickness(4, 0, 0, 0) };
            _cbEqRefFormat.Items.Add("式(1)");
            _cbEqRefFormat.Items.Add("(1)");
            _cbEqRefFormat.SelectedIndex = 0;
            eqRefFmtRow.Children.Add(_cbEqRefFormat);
            eqScan.Children.Add(eqRefFmtRow);

            _docEqListPanel = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
            eqScan.Children.Add(_docEqListPanel);
            eqTab.Children.Add(WrapCard(eqScan));

            Grid subHost = new Grid();
            _assetSubViews = new UIElement[] { WrapScroll(refTab), WrapScroll(imgTab), WrapScroll(tblTab), WrapScroll(eqTab) };
            for (int i = 0; i < 4; i++) subHost.Children.Add(_assetSubViews[i]);
            Grid.SetRow(subHost, 1);
            host.Children.Add(subHost);
            return host;
        }

        private UIElement BuildFinalizeTab()
        {
            StackPanel sp = new StackPanel { Margin = new Thickness(0, 3, 2, 8) };

            StackPanel sCard = new StackPanel();
            sCard.Children.Add(SectionTitle("长文档结构与规范化"));
            sCard.Children.Add(WideButton("全文图片统一规范 (14cm + 居中)", "自动消除缩进偏移，统一等比宽度", delegate
            {
                RunAction("统一图片", delegate
                {
                    int n = _word.FormatAllImagesInDoc(14.0, _trackToggle.IsChecked == true);
                    SetStatus("已规范化全文 " + n + " 张图片");
                });
            }));
            sCard.Children.Add(WideButton("扫描伪引用（审阅转交叉引用）", "自动识别手打的 [1]/[1-3]、图1、表2、式(1)，逐条预览确认并转为可跳转域", delegate
            {
                OpenFakeCitationWindow();
            }));
            sCard.Children.Add(WideButton("一键刷新全文目录与所有域代码", "同步目录页码、题注编号与交叉引用", delegate
            {
                RunAction("刷新目录", delegate
                {
                    _word.UpdateAllFieldsAndToc();
                    SetStatus("已刷新全文目录与所有域代码");
                });
            }));
            sp.Children.Add(WrapCard(sCard));

            StackPanel eCard = new StackPanel();
            eCard.Children.Add(SectionTitle("导出与审阅收尾"));
            eCard.Children.Add(WideButton("一键导出高清 PDF（同目录同名）", "未保存文档将自动输出至桌面", delegate
            {
                RunAction("导出 PDF", delegate { SetStatus("已导出 PDF: " + _word.ExportSameDirPdf()); });
            }));
            eCard.Children.Add(WideButton("接受全部修订", "定稿前一键清除红线痕迹", delegate
            {
                RunAction("接受修订", delegate { SetStatus("已接受 " + _word.AcceptAllRevisions() + " 条修订"); });
            }));
            eCard.Children.Add(WideButton("清除全部批注", "定稿前一键清空审阅批注", delegate
            {
                RunAction("清除批注", delegate { SetStatus("已清除 " + _word.ClearAllComments() + " 条批注"); });
            }));
            sp.Children.Add(WrapCard(eCard));
            return sp;
        }

        // Actions & Refresh Helpers
        private void ApplyHeadingWithRenumber(int level)
        {
            RunAction(level == 0 ? "设为正文" : ("设为标题 " + level), delegate
            {
                bool preserve = _chkPreserveHeadingFmt != null && _chkPreserveHeadingFmt.IsChecked == true;
                _word.SetSelectedParagraphAsHeading(level, _activeTemplate, preserve, _trackToggle.IsChecked == true);
                if (preserve)
                {
                    SetStatus(level == 0
                        ? "已设为正文层级（保留原字体）并同步重排编号"
                        : ("已设为标题 " + level + " 层级（保留原字体）并同步重排编号"));
                }
                else
                {
                    string tplName = _activeTemplate != null ? _activeTemplate.Name : "当前模板";
                    SetStatus(level == 0
                        ? ("已设为正文（套用「" + tplName + "」）并同步重排编号")
                        : ("已设为标题 " + level + "（套用「" + tplName + "」）并同步重排编号"));
                }
                PollWordSelection(true);
            });
        }

        private void ApplyTableRowHeights(double headerCm, double dataCm)
        {
            RunAction("调整行高", delegate
            {
                bool exact = _chkExactRowH != null && _chkExactRowH.IsChecked == true;
                _word.SetCurrentTableRowHeights(headerCm, dataCm, exact, _trackToggle.IsChecked == true);
                SetStatus(string.Format("已设置表头 {0:0.##}cm / 数据行 {1:0.##}cm", headerCm, dataCm));
            });
        }

        private void RefreshNavigatorOutline()
        {
            if (_navOutlinePanel == null) return;
            RunAction("扫描文档结构", delegate
            {
                List<NavOutlineItem> items = _word.ScanDocumentOutline();
                _navOutlinePanel.Children.Clear();
                _navRowBorders.Clear();
                if (items.Count == 0)
                {
                    _navOutlinePanel.Children.Add(new TextBlock { Text = "未检测到标题、图题或表题。", FontSize = 11, Foreground = MutedBrush });
                    return;
                }
                foreach (NavOutlineItem item in items)
                {
                    NavOutlineItem cur = item;
                    int indentPx = cur.Kind == "h2" ? 12 : cur.Kind == "h3" ? 24 : 0;
                    Border rowBd = new Border
                    {
                        Background = cur.RangeStart == _navSelectedRangeStart ? new SolidColorBrush(Color.FromRgb(239, 246, 255)) : Brushes.Transparent,
                        CornerRadius = new CornerRadius(5),
                        Padding = new Thickness(4, 3, 4, 3),
                        Margin = new Thickness(indentPx, 1, 0, 1)
                    };
                    _navRowBorders.Add(new KeyValuePair<int, Border>(cur.RangeStart, rowBd));
                    DockPanel row = new DockPanel();

                    // Quick promote/demote buttons for headings/title
                    if (cur.Kind == "h1" || cur.Kind == "h2" || cur.Kind == "h3")
                    {
                        StackPanel tagBtns = new StackPanel { Orientation = Orientation.Horizontal };
                        tagBtns.Children.Add(MiniTagBtn("1", delegate { _word.SetParagraphAsHeadingByRangeStart(cur.RangeStart, 1, _activeTemplate, _chkPreserveHeadingFmt != null && _chkPreserveHeadingFmt.IsChecked == true, _trackToggle.IsChecked == true); RefreshNavigatorOutline(); }));
                        tagBtns.Children.Add(MiniTagBtn("2", delegate { _word.SetParagraphAsHeadingByRangeStart(cur.RangeStart, 2, _activeTemplate, _chkPreserveHeadingFmt != null && _chkPreserveHeadingFmt.IsChecked == true, _trackToggle.IsChecked == true); RefreshNavigatorOutline(); }));
                        tagBtns.Children.Add(MiniTagBtn("3", delegate { _word.SetParagraphAsHeadingByRangeStart(cur.RangeStart, 3, _activeTemplate, _chkPreserveHeadingFmt != null && _chkPreserveHeadingFmt.IsChecked == true, _trackToggle.IsChecked == true); RefreshNavigatorOutline(); }));
                        tagBtns.Children.Add(MiniTagBtn("正", delegate { _word.SetParagraphAsHeadingByRangeStart(cur.RangeStart, 0, _activeTemplate, _chkPreserveHeadingFmt != null && _chkPreserveHeadingFmt.IsChecked == true, _trackToggle.IsChecked == true); RefreshNavigatorOutline(); }));
                        DockPanel.SetDock(tagBtns, Dock.Right);
                        row.Children.Add(tagBtns);
                    }

                    // Colored badge
                    Border badge = new Border
                    {
                        CornerRadius = new CornerRadius(3),
                        Padding = new Thickness(4, 0, 4, 0),
                        Margin = new Thickness(0, 0, 5, 0),
                        VerticalAlignment = VerticalAlignment.Center,
                        Background = cur.Kind == "h1" ? new SolidColorBrush(Color.FromRgb(219, 234, 254))
                            : cur.Kind == "h2" ? new SolidColorBrush(Color.FromRgb(224, 231, 255))
                            : cur.Kind == "h3" ? new SolidColorBrush(Color.FromRgb(241, 245, 249))
                            : cur.Kind == "figure" ? new SolidColorBrush(Color.FromRgb(220, 252, 231))
                            : cur.Kind == "table" ? new SolidColorBrush(Color.FromRgb(254, 243, 199))
                            : new SolidColorBrush(Color.FromRgb(237, 233, 254))
                    };
                    string bLabel = cur.Kind == "title" ? "题" : cur.Kind == "h1" ? "H1" : cur.Kind == "h2" ? "H2" : cur.Kind == "h3" ? "H3" : cur.Kind == "figure" ? "图" : "表";
                    badge.Child = new TextBlock { Text = bLabel, FontSize = 9.5, FontWeight = FontWeights.SemiBold, Foreground = TextBrush };
                    row.Children.Add(badge);

                    TextBlock txt = new TextBlock
                    {
                        Text = cur.DisplayText,
                        FontSize = 11,
                        Foreground = TextBrush,
                        VerticalAlignment = VerticalAlignment.Center,
                        TextTrimming = TextTrimming.CharacterEllipsis,
                        Cursor = Cursors.Hand
                    };
                    txt.MouseLeftButtonUp += delegate
                    {
                        _navSelectedRangeStart = cur.RangeStart;
                        _navSelectedLabel.Text = "已选 [" + bLabel + "]：" + cur.DisplayText;
                        Brush selBrush = new SolidColorBrush(Color.FromRgb(239, 246, 255));
                        for (int bi = 0; bi < _navRowBorders.Count; bi++)
                        {
                            _navRowBorders[bi].Value.Background = _navRowBorders[bi].Key == cur.RangeStart ? selBrush : Brushes.Transparent;
                        }
                        try
                        {
                            _word.JumpToRangeStart(cur.RangeStart);
                            StyleRuleSpec rs = _word.ReadParagraphStyleAtRangeStart(cur.RangeStart);
                            if (rs != null)
                            {
                                _navEaFont.Text = rs.FontEastAsia;
                                _navAsciiFont.Text = rs.FontAscii;
                                int bestSz = 6;
                                double bestDiff = 999;
                                for (int si = 0; si < ChineseTypography.ChineseSizes.Length; si++)
                                {
                                    double d = Math.Abs(ChineseTypography.ChineseSizes[si].Value - rs.FontSizePt);
                                    if (d < bestDiff) { bestDiff = d; bestSz = si; }
                                }
                                _navFontSize.SelectedIndex = bestSz;
                                _navAlign.SelectedIndex = Math.Max(0, Math.Min(3, rs.Alignment));
                                _navBold.IsChecked = rs.Bold;
                                _navFirstIndent.Text = rs.FirstLineChars.ToString("0.#");
                                if (rs.LineSpacingRule == "multiple") _navLineSpacing.Text = rs.LineSpacingValue.ToString("0.##");
                                if (_navSpaceBefore != null) _navSpaceBefore.Text = rs.SpaceBeforePt.ToString("0.#");
                                if (_navSpaceAfter != null) _navSpaceAfter.Text = rs.SpaceAfterPt.ToString("0.#");
                            }
                        }
                        catch (Exception ex) { SetStatus("跳转失败: " + ex.Message); }
                    };
                    row.Children.Add(txt);

                    rowBd.Child = row;
                    _navOutlinePanel.Children.Add(rowBd);
                }
                SetStatus("导航已刷新：共 " + items.Count + " 项");
            });
        }

        private void ApplyNavEditor(bool applyToSameKind)
        {
            if (_navSelectedRangeStart < 0) { SetStatus("请先在上方导航列表点击选择一项"); return; }
            RunAction("应用导航格式", delegate
            {
                StyleRuleSpec spec = new StyleRuleSpec();
                spec.FontEastAsia = _navEaFont.Text;
                spec.FontAscii = _navAsciiFont.Text;
                spec.FontSizePt = ChineseTypography.ChineseSizes[Math.Max(0, _navFontSize.SelectedIndex)].Value;
                spec.Bold = _navBold.IsChecked == true;
                spec.Alignment = Math.Max(0, _navAlign.SelectedIndex);
                spec.FirstLineChars = ParseD(_navFirstIndent.Text, 0);
                spec.LineSpacingRule = "multiple";
                spec.LineSpacingValue = Math.Max(0.8, ParseD(_navLineSpacing.Text, 1.5));
                if (_navSpaceBefore != null) spec.SpaceBeforePt = Math.Max(0, ParseD(_navSpaceBefore.Text, 0));
                if (_navSpaceAfter != null) spec.SpaceAfterPt = Math.Max(0, ParseD(_navSpaceAfter.Text, 0));
                int n = _word.ApplyStyleToRangeStart(_navSelectedRangeStart, spec, applyToSameKind, _trackToggle.IsChecked == true);
                SetStatus("已更新 " + n + " 个段落的格式");
            });
        }

        private void LoadTocPresetToUi(TocTemplateSpec t)
        {
            if (t == null || _tbTocTitle == null) return;
            _tbTocTitle.Text = t.TitleText;
            _cbTocMaxLevel.SelectedIndex = Math.Max(0, Math.Min(2, t.MaxLevel - 1));
            _cbTocLeader.SelectedIndex = t.LeaderStyle == 2 ? 1 : t.LeaderStyle == 0 ? 2 : 0;
            _cbTocL1Font.Text = t.Level1FontEa;
            _cbTocL2Font.Text = t.Level2FontEa;
            int bestSz = 9;
            double bestDiff = 999;
            for (int i = 0; i < ChineseTypography.ChineseSizes.Length; i++)
            {
                double d = Math.Abs(ChineseTypography.ChineseSizes[i].Value - t.Level1SizePt);
                if (d < bestDiff) { bestDiff = d; bestSz = i; }
            }
            _cbTocSize.SelectedIndex = bestSz;
            _tbTocLineSpacing.Text = t.LineSpacingMultiple.ToString("0.##");
            _chkTocL1Bold.IsChecked = t.Level1Bold;
            _chkTocRightAlign.IsChecked = t.RightAlignPageNumbers;
            _chkTocPageBreak.IsChecked = t.InsertPageBreakAfter;
        }

        private TocTemplateSpec ReadTocSpecFromUi()
        {
            TocTemplateSpec baseSpec = (_tocTemplates != null && _cbTocPreset.SelectedIndex >= 0 && _cbTocPreset.SelectedIndex < _tocTemplates.Count)
                ? _tocTemplates[_cbTocPreset.SelectedIndex]
                : TemplateParser.GetBuiltInTocTemplates()[0];
            TocTemplateSpec s = new TocTemplateSpec();
            s.Name = baseSpec.Name;
            s.TitleText = _tbTocTitle.Text.Trim();
            s.TitleFontEa = baseSpec.TitleFontEa;
            s.TitleFontAscii = baseSpec.TitleFontAscii;
            s.TitleSizePt = baseSpec.TitleSizePt;
            s.TitleBold = baseSpec.TitleBold;
            s.TitleAlign = baseSpec.TitleAlign;
            s.MaxLevel = _cbTocMaxLevel.SelectedIndex + 1;
            s.LeaderStyle = _cbTocLeader.SelectedIndex == 1 ? 2 : _cbTocLeader.SelectedIndex == 2 ? 0 : 1;
            s.Level1FontEa = _cbTocL1Font.Text;
            s.Level2FontEa = _cbTocL2Font.Text;
            s.Level3FontEa = _cbTocL2Font.Text;
            double sz = ChineseTypography.ChineseSizes[Math.Max(0, _cbTocSize.SelectedIndex)].Value;
            s.Level1SizePt = sz;
            s.Level2SizePt = sz;
            s.Level3SizePt = sz;
            s.LineSpacingMultiple = Math.Max(1.0, ParseD(_tbTocLineSpacing.Text, 1.5));
            s.Level1Bold = _chkTocL1Bold.IsChecked == true;
            s.RightAlignPageNumbers = _chkTocRightAlign.IsChecked == true;
            s.InsertPageBreakAfter = _chkTocPageBreak.IsChecked == true;
            return s;
        }

        private void ApplyCoverPresetToUi(int index)
        {
            if (_tbCoverFields == null) return;
            if (index == 1) _tbCoverFields.Text = "课程名称\r\n实验名称\r\n院系班级\r\n姓名学号\r\n指导教师\r\n实验日期";
            else if (index == 2) _tbCoverFields.Text = "课程名称\r\n班级\r\n姓名\r\n学号\r\n任课教师\r\n提交日期";
            else if (index == 3) _tbCoverFields.Text = "项目名称\r\n申报单位\r\n项目负责人\r\n联系电话\r\n申报日期";
            else _tbCoverFields.Text = "学院\r\n专业\r\n学生姓名\r\n学号\r\n指导教师\r\n完成日期";
        }

        private CoverBlockSpec ReadCoverSpecFromUi()
        {
            CoverBlockSpec spec = new CoverBlockSpec();
            string[] lines = (_tbCoverFields.Text ?? "").Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                string t = lines[i].Trim();
                if (t.Length == 0) continue;
                int sep = t.IndexOfAny(new char[] { ':', '：' });
                if (sep >= 0)
                {
                    spec.Fields.Add(new KeyValuePair<string, string>(t.Substring(0, sep).Trim(), t.Substring(sep + 1).Trim()));
                }
                else
                {
                    spec.Fields.Add(new KeyValuePair<string, string>(t, ""));
                }
            }
            spec.LabelAlign = _cbCoverLabelAlign.SelectedIndex == 1 ? 2 : _cbCoverLabelAlign.SelectedIndex == 2 ? 0 : 4;
            spec.UnderlineWidthCm = Math.Max(3.0, ParseD(_tbCoverWidthCm.Text, 6.5));
            spec.RowHeightCm = Math.Max(0.6, ParseD(_tbCoverRowHeightCm.Text, 1.0));
            spec.FontSizePt = ChineseTypography.ChineseSizes[Math.Max(0, _cbCoverSize.SelectedIndex)].Value;
            spec.ValueCentered = _chkCoverValCenter.IsChecked == true;
            spec.WithColon = _chkCoverColon.IsChecked == true;
            return spec;
        }

        private void OpenRulerWindow(int mode)
        {
            double printableW = 14.65;
            try { printableW = _word.GetActivePrintableWidthCm(); } catch { }

            CoverBlockSpec initCover = ReadCoverSpecFromUi();
            double leftCm;
            double lblW;
            double lineW;
            int lblAlign;
            double rowH;
            if (_word.ReadCurrentCoverBlockMetrics(out leftCm, out lblW, out lineW, out lblAlign, out rowH))
            {
                initCover.LeftOffsetCm = leftCm;
                initCover.LabelWidthCm = lblW;
                initCover.UnderlineWidthCm = lineW;
                initCover.LabelAlign = lblAlign;
                initCover.RowHeightCm = rowH;
            }

            if (_rulerWindow != null)
            {
                try { _rulerWindow.Close(); } catch { }
                _rulerWindow = null;
            }

            _rulerWindow = new CoverRulerWindow(
                delegate() { return _word.GetActivePrintableWidthCm(); },
                mode,
                initCover,
                delegate(CoverBlockSpec spec, bool insertNew)
                {
                    RunAction(insertNew ? "按标尺插入封面栏" : "应用标尺到封面栏", delegate
                    {
                        if (insertNew)
                        {
                            _word.InsertCoverInfoBlock(spec, _trackToggle.IsChecked == true);
                            SetStatus("已按标尺尺寸插入新封面信息栏");
                        }
                        else
                        {
                            _word.UpdateCurrentCoverInfoBlock(spec, _trackToggle.IsChecked == true);
                            SetStatus("已将标尺设置应用到当前封面栏");
                        }
                    });
                },
                delegate(double tabLeftCm, List<InlineTabSegment> segs, bool insertNew)
                {
                    RunAction(insertNew ? "按标尺插入下划线" : "更新当前行制表位", delegate
                    {
                        if (insertNew)
                        {
                            _word.InsertTabStopUnderlinesAtCursor(tabLeftCm, segs, _trackToggle.IsChecked == true);
                            SetStatus("已按标尺插入制表下划线");
                        }
                        else
                        {
                            _word.ApplyTabStopsToCurrentParagraph(tabLeftCm, segs, _trackToggle.IsChecked == true);
                            SetStatus("已更新当前行制表位");
                        }
                    });
                });
            _rulerWindow.Closed += delegate { _rulerWindow = null; };
            _rulerWindow.Show();
        }

        private HeaderFooterSpec ReadHeaderFooterSpecFromUi()
        {
            HeaderFooterSpec s = new HeaderFooterSpec();
            s.HeaderText = _tbHeaderText.Text.Trim();
            s.HeaderAlign = Math.Max(0, _cbHeaderAlign.SelectedIndex);
            s.HeaderBorderStyle = _cbHeaderBorder.SelectedIndex == 1 ? "double"
                : _cbHeaderBorder.SelectedIndex == 2 ? "thick_thin"
                : _cbHeaderBorder.SelectedIndex == 3 ? "none" : "single";
            s.HeaderFontSizePt = _cbHeaderSize.SelectedIndex == 1 ? 10.5 : 9.0;
            int pnIdx = _cbPageNumStyle.SelectedIndex;
            s.PageNumberStyle = pnIdx == 1 ? "plain"
                : pnIdx == 2 ? "cn"
                : pnIdx == 3 ? "cn_total"
                : pnIdx == 4 ? "slash"
                : pnIdx == 5 ? "none" : "dash";
            s.FooterAlign = Math.Max(0, _cbFooterAlign.SelectedIndex);
            s.FooterText = _tbFooterText.Text.Trim();
            s.DifferentFirstPage = _chkDiffFirstPage.IsChecked == true;
            s.ApplyAllSections = _chkAllSections.IsChecked == true;
            s.ExcludeCoverPageNumber = _chkExcludeCoverNum != null && _chkExcludeCoverNum.IsChecked == true;
            s.LogoFilePath = _headerLogoPath ?? "";
            s.LogoHeightCm = _tbHeaderLogoHeightCm != null ? Math.Max(0.3, Math.Min(3.0, ParseD(_tbHeaderLogoHeightCm.Text, 1.0))) : 1.0;
            s.LogoPosition = (_cbHeaderLogoPos != null && _cbHeaderLogoPos.SelectedIndex == 1) ? "right"
                : (_cbHeaderLogoPos != null && _cbHeaderLogoPos.SelectedIndex == 2) ? "center" : "left";
            return s;
        }

        private void LoadHeaderFooterSilent()
        {
            try
            {
                HeaderFooterSpec cur = _word.ReadCurrentHeaderFooter();
                if (_tbHeaderText != null && cur.HeaderText.Length > 0) _tbHeaderText.Text = cur.HeaderText;
                if (_cbHeaderAlign != null) _cbHeaderAlign.SelectedIndex = Math.Max(0, Math.Min(2, cur.HeaderAlign));
                if (_chkDiffFirstPage != null) _chkDiffFirstPage.IsChecked = cur.DifferentFirstPage;
            }
            catch { }
        }

        private void AutoScanActiveDocumentIfNeeded(bool force)
        {
            if (_isBusy) return;
            try
            {
                string docKey = _word.GetActiveDocumentKey();
                if (docKey.Length == 0)
                {
                    if (_lastAutoScannedDocKey.Length > 0 || _lastAssetsScannedDocKey.Length > 0 || _references.Count > 0 || _images.Count > 0 || _tables.Count > 0)
                    {
                        _lastAutoScannedDocKey = "";
                        _lastAssetsScannedDocKey = "";
                        _lastScannedBibDocKey = "";
                        _references = new List<ReferenceItem>();
                        _images = new List<ImageAssetItem>();
                        _tables = new List<TableAssetItem>();
                        RefreshRefListUi();
                        RefreshImagePoolUi();
                        RefreshTablePoolUi();
                        UpdateFakeCitationBanner(new List<CitationAuditItem>());
                    }
                    return;
                }
                if (!force && docKey == _lastAutoScannedDocKey) return;
                _lastAutoScannedDocKey = docKey;

                bool assetsBuilt = (_navViews != null && _navViews.Length > 2 && _navViews[2] != null);
                if (assetsBuilt)
                {
                    _lastAssetsScannedDocKey = docKey;
                    _lastScannedBibDocKey = docKey;
                    RefreshDocumentObjectScansSilent();
                    RefreshEquationScans(false);
                    SyncPendingPoolsForActiveDoc();
                    SyncReferencesForActiveDoc(false);
                }

                // Beta auto citation audit is OFF by default so Word startup stays snappy!
                if (_settings != null && _settings.AutoCitationAuditEnabled)
                {
                    Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, (Action)delegate
                    {
                        try
                        {
                            if (!assetsBuilt && docKey != _lastScannedBibDocKey)
                            {
                                _lastScannedBibDocKey = docKey;
                                SyncReferencesForActiveDoc(false);
                            }
                            RefreshAutoFakeCitationCheck(false);
                        }
                        catch { }
                    });
                }
                else
                {
                    UpdateFakeCitationBanner(new List<CitationAuditItem>());
                }
            }
            catch { }
        }

        private void RefreshAutoFakeCitationCheck(bool announce)
        {
            Action work = delegate
            {
                List<CitationAuditItem> found = _word.ScanCitationAudit(_references);
                UpdateFakeCitationBanner(found);
                if (announce)
                {
                    int susp = 0;
                    int cites = 0;
                    for (int i = 0; i < found.Count; i++)
                    {
                        if (found[i].IsSuspicious) susp++;
                        if (found[i].DetectedRole == "citation") cites++;
                    }
                    SetStatus((susp > 0 || cites > 0)
                        ? ("预检完成：发现 " + cites + " 处伪引用、" + susp + " 处可疑标号，建议先打开核对工作台确认")
                        : "预检完成：未发现伪引用或可疑图/表标号");
                }
            };
            if (announce) RunAction("扫描伪引用与标号", work);
            else
            {
                try { work(); } catch { }
            }
        }

        private void UpdateFakeCitationBanner(List<CitationAuditItem> found)
        {
            _cachedAuditItems = found ?? new List<CitationAuditItem>();
            if (_fakeCiteBannerCard == null || _fakeCiteBannerTitle == null || _fakeCiteBannerDesc == null || _btnOpenFakeCiteFromBanner == null) return;

            bool autoOn = (_settings != null && _settings.AutoCitationAuditEnabled);
            if (!autoOn && _cachedAuditItems.Count == 0)
            {
                _fakeCiteBannerCard.Background = new SolidColorBrush(Color.FromRgb(248, 250, 252));
                _fakeCiteBannerCard.BorderBrush = new SolidColorBrush(Color.FromRgb(203, 213, 225));
                _fakeCiteBannerTitle.Foreground = TextBrush;
                _fakeCiteBannerTitle.Text = "引用关系识别（默认关闭）";
                _fakeCiteBannerDesc.Foreground = MutedBrush;
                _fakeCiteBannerDesc.Text = "默认关闭以加快 Word 启动；不影响顶部黄色段落格式报警。需要时可手动打开工作台或开启右上角开关。";
                _btnOpenFakeCiteFromBanner.Content = "打开核对工作台 (Beta)";
                return;
            }

            int susp = 0;
            int cites = 0;
            int targets = 0;
            for (int i = 0; i < _cachedAuditItems.Count; i++)
            {
                CitationAuditItem it = _cachedAuditItems[i];
                if (it.IsSuspicious) susp++;
                if (it.DetectedRole == "citation") cites++;
                else if (it.DetectedRole == "target") targets++;
            }

            // Use calm slate/indigo Beta styling — NEVER duplicate the top amber paragraph-format _diagBanner!
            _fakeCiteBannerCard.Background = new SolidColorBrush(Color.FromRgb(238, 242, 255));
            _fakeCiteBannerCard.BorderBrush = new SolidColorBrush(Color.FromRgb(165, 180, 252));
            _fakeCiteBannerTitle.Foreground = new SolidColorBrush(Color.FromRgb(55, 48, 163));
            _fakeCiteBannerDesc.Foreground = new SolidColorBrush(Color.FromRgb(67, 56, 202));

            if (susp > 0 || cites > 0 || targets > 0)
            {
                _fakeCiteBannerTitle.Text = "待确认引用 " + cites + " · 对象 " + targets + (susp > 0 ? ("（可疑 " + susp + "）") : "");
                _fakeCiteBannerDesc.Text = "请打开工作台逐项确认，也可在 Word 中框选补充或修改标号；未勾选确认的条目不会被修改。";
                _btnOpenFakeCiteFromBanner.Content = "打开核对工作台 (Beta)";
            }
            else
            {
                _fakeCiteBannerTitle.Text = "未扫描到编号或伪引用";
                _fakeCiteBannerDesc.Text = "如文档使用特殊编号格式，可打开工作台用光标框选手动加入引用与对象。";
                _btnOpenFakeCiteFromBanner.Content = "打开核对工作台 (Beta)";
            }
        }

        private void OpenFakeCitationWindow()
        {
            OpenFakeCitationWindow(false);
        }

        private void OpenFakeCitationWindow(bool preferCached)
        {
            RunAction("打开编号与引用核对工作台", delegate
            {
                string style = _cbRefStyle != null ? (Convert.ToString(_cbRefStyle.SelectedItem) ?? "GBT7714") : "GBT7714";
                List<CitationAuditItem> found = (preferCached && _cachedAuditItems != null && _cachedAuditItems.Count > 0)
                    ? new List<CitationAuditItem>(_cachedAuditItems)
                    : _word.ScanCitationAudit(_references);
                UpdateFakeCitationBanner(found);
                if (_auditWindow != null)
                {
                    try { _auditWindow.Close(); } catch { }
                    _auditWindow = null;
                }
                _auditWindow = new CitationAuditWindow(
                    found,
                    delegate()
                    {
                        List<CitationAuditItem> rescan = _word.ScanCitationAudit(_references);
                        UpdateFakeCitationBanner(rescan);
                        return rescan;
                    },
                    delegate(int s, int e)
                    {
                        try { _word.HighlightRange(s, e); }
                        catch (Exception ex) { SetStatus("定位失败: " + ex.Message); }
                    },
                    delegate(int s, int e)
                    {
                        try { _word.JumpToTargetRange(s, e); }
                        catch (Exception ex) { SetStatus("跳转目标失败: " + ex.Message); }
                    },
                    delegate(List<CitationAuditItem> list)
                    {
                        int cnt = _word.ApplyCitationAudit(list, _references, style, _trackToggle.IsChecked == true);
                        RefreshDocumentObjectScansSilent();
                        RefreshEquationScans(false);
                        SetStatus("已应用 " + cnt + " 项已确认结果（Ctrl+Z 可单步撤销）");
                        return cnt;
                    },
                    delegate(string role)
                    {
                        return _word.CaptureSelectionAsAuditItem(role, _references);
                    },
                    delegate(CitationAuditItem it)
                    {
                        _word.ReplaceAuditItemFromSelection(it);
                    },
                    delegate()
                    {
                        int ss;
                        int se;
                        return _word.TryGetSelectionBounds(out ss, out se) ? new int[] { ss, se } : null;
                    });
                _auditWindow.Closed += delegate
                {
                    _auditWindow = null;
                    RefreshDocumentObjectScansSilent();
                    RefreshEquationScans(false);
                    RefreshAutoFakeCitationCheck(false);
                };
                _auditWindow.Show();
                SetStatus("已打开核对工作台：共 " + found.Count + " 条编号与引用条目");
            });
        }

        private void HandleFetchDoi()
        {
            string doi = _tbDoi.Text.Trim();
            if (doi.Length == 0) { SetStatus("请输入 DOI"); return; }
            SetStatus("正在向 Crossref 查询 DOI...");
            Task.Factory.StartNew(delegate
            {
                try
                {
                    ReferenceItem item = ChineseTypography.FetchDoiMetadata(doi);
                    item.IsUserAdded = true;
                    Dispatcher.Invoke(delegate
                    {
                        _references.Add(item);
                        PersistAssetDraftsForActiveDoc();
                        _tbDoi.Text = "";
                        RefreshRefListUi();
                        SetStatus("DOI 解析成功并已加入本文档文献池: " + item.Title);
                    });
                }
                catch (Exception ex)
                {
                    Dispatcher.Invoke(delegate { SetStatus("DOI 查询失败: " + ex.Message); });
                }
            });
        }

        private void PersistAssetDraftsForActiveDoc()
        {
            try
            {
                string docKey = _word.GetActiveDocumentKey();
                DocumentAssetDrafts drafts = new DocumentAssetDrafts();
                for (int i = 0; i < _references.Count; i++)
                {
                    if (_references[i] != null && _references[i].IsUserAdded)
                    {
                        drafts.ReferenceDrafts.Add(_references[i]);
                    }
                }
                if (_images != null) drafts.Images.AddRange(_images);
                if (_tables != null) drafts.Tables.AddRange(_tables);
                TemplateParser.SaveAssetDraftsForDocument(docKey, drafts);
            }
            catch { }
        }

        private void SyncPendingPoolsForActiveDoc()
        {
            string docKey = _word.GetActiveDocumentKey();
            DocumentAssetDrafts drafts = TemplateParser.LoadAssetDraftsForDocument(docKey);
            _images = drafts.Images ?? new List<ImageAssetItem>();
            _tables = drafts.Tables ?? new List<TableAssetItem>();
            RefreshImagePoolUi();
            RefreshTablePoolUi();
        }

        private static string NormalizeRefKey(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Trim().TrimEnd('.', '。').ToLowerInvariant();
        }

        private void SyncReferencesForActiveDoc(bool showStatus)
        {
            string docKey = _word.GetActiveDocumentKey();
            _lastScannedBibDocKey = docKey;
            List<ReferenceItem> docRefs = _word.ScanDocumentBibliography();
            string style = (_cbRefStyle != null ? Convert.ToString(_cbRefStyle.SelectedItem) : null) ?? "GBT7714";

            _references = new List<ReferenceItem>();
            HashSet<string> seenKeys = new HashSet<string>();
            for (int i = 0; i < docRefs.Count; i++)
            {
                ReferenceItem dr = docRefs[i];
                dr.IsUserAdded = false;
                _references.Add(dr);
                string fk = NormalizeRefKey(ChineseTypography.FormatReference(dr, style));
                if (fk.Length > 0) seenKeys.Add(fk);
                string rk = NormalizeRefKey(dr.RawText);
                if (rk.Length > 0) seenKeys.Add(rk);
                string tk = NormalizeRefKey(dr.Title);
                if (tk.Length > 0) seenKeys.Add(tk);
            }

            int draftsAdded = 0;
            List<ReferenceItem> savedDrafts = TemplateParser.LoadAssetDraftsForDocument(docKey).ReferenceDrafts;
            for (int i = 0; i < savedDrafts.Count; i++)
            {
                ReferenceItem sd = savedDrafts[i];
                if (sd == null) continue;
                string dk = NormalizeRefKey(sd.RawText);
                string dt = NormalizeRefKey(sd.Title);
                string df = NormalizeRefKey(ChineseTypography.FormatReference(sd, style));
                if ((dk.Length > 0 && seenKeys.Contains(dk)) ||
                    (dt.Length > 0 && seenKeys.Contains(dt)) ||
                    (df.Length > 0 && seenKeys.Contains(df)))
                {
                    continue;
                }
                sd.IsUserAdded = true;
                _references.Add(sd);
                if (dk.Length > 0) seenKeys.Add(dk);
                if (dt.Length > 0) seenKeys.Add(dt);
                if (df.Length > 0) seenKeys.Add(df);
                draftsAdded++;
            }

            RefreshRefListUi();
            if (showStatus)
            {
                if (_references.Count == 0)
                {
                    SetStatus("当前文档未检测到「参考文献」或「References」列表");
                }
                else
                {
                    SetStatus("已识别当前文档 " + docRefs.Count + " 条参考文献" + (draftsAdded > 0 ? ("（含 " + draftsAdded + " 条本文档未写入草稿）") : ""));
                }
            }
        }

        private void RefreshCustomStylesUi()
        {
            if (_customStylesPanel == null) return;
            _customStylesPanel.Children.Clear();
            if (_customStyles.Count == 0)
            {
                _customStylesPanel.Children.Add(new TextBlock { Text = "选中任意已调好的段落，点「+ 吸取当前格式」存为快捷按钮。", FontSize = 10.5, Foreground = MutedBrush, TextWrapping = TextWrapping.Wrap });
                return;
            }
            for (int i = 0; i < _customStyles.Count; i++)
            {
                CustomQuickStyle st = _customStyles[i];
                int idx = i;
                DockPanel row = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
                Button del = StyledButton("×", "SecondaryBtnStyle", delegate
                {
                    _customStyles.RemoveAt(idx);
                    TemplateParser.SaveCustomStyles(_customStyles);
                    RefreshCustomStylesUi();
                });
                del.Padding = new Thickness(6, 1, 6, 1);
                del.Margin = new Thickness(0);
                del.VerticalAlignment = VerticalAlignment.Center;
                DockPanel.SetDock(del, Dock.Right);
                row.Children.Add(del);
                Button apply = StyledButton(st.Name + " · " + st.Spec.FontEastAsia + " " + ChineseTypography.PtToChineseLabel(st.Spec.FontSizePt),
                    "SecondaryBtnStyle", delegate { ApplyQuickRule(st.Spec, st.Name); });
                apply.HorizontalContentAlignment = HorizontalAlignment.Left;
                apply.Margin = new Thickness(0, 0, 4, 0);
                apply.VerticalAlignment = VerticalAlignment.Center;
                row.Children.Add(apply);
                _customStylesPanel.Children.Add(row);
            }
        }

        private void RefreshTemplatesDropdown()
        {
            _cbTemplates.Items.Clear();
            int selIdx = 0;
            for (int i = 0; i < _templates.Count; i++)
            {
                _cbTemplates.Items.Add(_templates[i].Name + (_templates[i].Source == "builtin" ? " [内置]" : " [自定义]"));
                if (_activeTemplate != null && _templates[i].Id == _activeTemplate.Id) selIdx = i;
            }
            _cbTemplates.SelectedIndex = selIdx;
            UpdateTemplatePreview();
        }

        private void UpdateTemplatePreview()
        {
            if (_activeTemplate == null) return;
            _tplPreviewText.Text = string.Format(
                "名称: {0}\n页边距(cm): 上{1} / 下{2} / 左{3} / 右{4}\n主标题: {5}\n一级标题: {6}\n二级标题: {7}\n三级标题: {8}\n正文: {9}\n表格: {10}",
                _activeTemplate.Name,
                _activeTemplate.TopMarginCm, _activeTemplate.BottomMarginCm,
                _activeTemplate.LeftMarginCm, _activeTemplate.RightMarginCm,
                _activeTemplate.Title.ToSummary(), _activeTemplate.Heading1.ToSummary(),
                _activeTemplate.Heading2.ToSummary(), _activeTemplate.Heading3.ToSummary(),
                _activeTemplate.Body.ToSummary(),
                _activeTemplate.ThreeLineTables ? "自动转为学术三线表（含行高优化）" : "保持原表边框");
        }

        private void RefreshRefListUi()
        {
            if (_refListPanel == null) return;
            _refListPanel.Children.Clear();
            if (_references.Count == 0)
            {
                _refListPanel.Children.Add(new TextBlock { Text = "暂无文献，可通过 DOI 或 BibTeX 添加。", FontSize = 11, Foreground = MutedBrush });
                return;
            }
            string style = Convert.ToString(_cbRefStyle.SelectedItem) ?? "GBT7714";
            for (int i = 0; i < _references.Count; i++)
            {
                int idx = i;
                ReferenceItem item = _references[i];
                Border card = new Border { Background = BgBrush, BorderBrush = CardBorderBrush, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(7), Padding = new Thickness(7), Margin = new Thickness(0, 0, 0, 5) };
                StackPanel sp = new StackPanel();
                sp.Children.Add(new TextBlock { Text = "[" + (idx + 1) + "] " + ChineseTypography.FormatReference(item, style), FontSize = 11, TextWrapping = TextWrapping.Wrap });
                WrapPanel btns = new WrapPanel { Margin = new Thickness(0, 4, 0, 0) };
                btns.Children.Add(StyledButton("此处插引用 [" + (idx + 1) + "]", "PrimaryBtnStyle", delegate
                {
                    RunAction("插入引用", delegate
                    {
                        _word.InsertCitationAndSyncBibliography(idx + 1, _references, style, _trackToggle.IsChecked == true);
                        SetStatus("已插入可跳转上标交叉引用 [" + (idx + 1) + "]（Ctrl+点击跳转）并同步文末文献表");
                    });
                }));
                if (idx > 0) btns.Children.Add(StyledButton("↑", "SecondaryBtnStyle", delegate { ReferenceItem t = _references[idx - 1]; _references[idx - 1] = _references[idx]; _references[idx] = t; PersistAssetDraftsForActiveDoc(); RefreshRefListUi(); }));
                btns.Children.Add(StyledButton("删", "SecondaryBtnStyle", delegate { _references.RemoveAt(idx); PersistAssetDraftsForActiveDoc(); RefreshRefListUi(); }));
                sp.Children.Add(btns);
                card.Child = sp;
                _refListPanel.Children.Add(card);
            }
        }

        private void RefreshImagePoolUi()
        {
            if (_imgPoolPanel == null) return;
            _imgPoolPanel.Children.Clear();
            if (_images.Count == 0)
            {
                _imgPoolPanel.Children.Add(new TextBlock { Text = "暂无待插图片。", FontSize = 11, Foreground = MutedBrush });
                return;
            }
            for (int i = 0; i < _images.Count; i++)
            {
                int idx = i;
                ImageAssetItem item = _images[i];
                Border card = new Border { Background = BgBrush, BorderBrush = CardBorderBrush, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(7), Padding = new Thickness(7), Margin = new Thickness(0, 0, 0, 5) };
                StackPanel sp = new StackPanel();
                TextBox tbCap = new TextBox { Text = item.Caption, Margin = new Thickness(0, 0, 0, 4) };
                tbCap.TextChanged += delegate { item.Caption = tbCap.Text; };
                tbCap.LostFocus += delegate { PersistAssetDraftsForActiveDoc(); };
                sp.Children.Add(tbCap);
                WrapPanel row = new WrapPanel();
                TextBox tbW = new TextBox { Width = 44, Text = item.WidthCm.ToString("0.#"), Margin = new Thickness(0, 0, 4, 0) };
                tbW.TextChanged += delegate { item.WidthCm = ParseD(tbW.Text, 14.0); };
                tbW.LostFocus += delegate { PersistAssetDraftsForActiveDoc(); };
                row.Children.Add(new TextBlock { Text = "宽cm:", VerticalAlignment = VerticalAlignment.Center, FontSize = 11, Margin = new Thickness(0, 0, 2, 0) });
                row.Children.Add(tbW);
                row.Children.Add(StyledButton("此处插图+图注", "PrimaryBtnStyle", delegate
                {
                    RunAction("插入图片", delegate
                    {
                        int cAlign = GetAlignFromCombo(_cbFigCaptionAlign);
                        _word.InsertImageAtCursor(item.FilePath, item.Caption, item.WidthCm, cAlign, _trackToggle.IsChecked == true);
                        SetStatus("已居中插入图片并插入" + (cAlign == 0 ? "居左" : "居中") + "图注");
                    });
                }));
                row.Children.Add(StyledButton("删", "SecondaryBtnStyle", delegate { _images.RemoveAt(idx); PersistAssetDraftsForActiveDoc(); RefreshImagePoolUi(); }));
                sp.Children.Add(row);
                card.Child = sp;
                _imgPoolPanel.Children.Add(card);
            }
        }

        private void RefreshTablePoolUi()
        {
            if (_tablePoolPanel == null) return;
            _tablePoolPanel.Children.Clear();
            if (_tables.Count == 0)
            {
                _tablePoolPanel.Children.Add(new TextBlock { Text = "暂无待插表格。", FontSize = 11, Foreground = MutedBrush });
                return;
            }
            for (int i = 0; i < _tables.Count; i++)
            {
                int idx = i;
                TableAssetItem item = _tables[i];
                Border card = new Border { Background = BgBrush, BorderBrush = CardBorderBrush, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(7), Padding = new Thickness(7), Margin = new Thickness(0, 0, 0, 5) };
                StackPanel stack = new StackPanel();
                DockPanel headerRow = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
                Button del = StyledButton("删", "SecondaryBtnStyle", delegate { _tables.RemoveAt(idx); PersistAssetDraftsForActiveDoc(); RefreshTablePoolUi(); });
                del.Padding = new Thickness(6, 1, 6, 1);
                del.Margin = new Thickness(0);
                del.VerticalAlignment = VerticalAlignment.Center;
                DockPanel.SetDock(del, Dock.Right);
                headerRow.Children.Add(del);
                headerRow.Children.Add(new TextBlock { Text = item.Caption + " (" + item.Headers.Length + "列×" + (item.Rows.Count + 1) + "行)", VerticalAlignment = VerticalAlignment.Center, FontSize = 11, TextTrimming = TextTrimming.CharacterEllipsis });
                stack.Children.Add(headerRow);

                WrapPanel btnRow = new WrapPanel();
                Button insStd = StyledButton("插普通表", "SecondaryBtnStyle", delegate
                {
                    RunAction("插入普通表格", delegate
                    {
                        int cAlign = GetAlignFromCombo(_cbTblCaptionAlign);
                        int hAlign = GetAlignFromCombo(_cbTblHeaderAlign);
                        string bp = GetSelectedBorderPresetKey();
                        _word.InsertStandardTableAtCursor(item.Caption, item.Headers, item.Rows, bp, cAlign, hAlign, _trackToggle.IsChecked == true);
                        RefreshDocumentObjectScansSilent();
                        SetStatus("已插入普通表格「" + item.Caption + "」（" + Convert.ToString(_cbTblBorderPreset.SelectedItem) + "）");
                    });
                });
                insStd.VerticalAlignment = VerticalAlignment.Center;
                btnRow.Children.Add(insStd);
                Button ins = StyledButton("插三线表", "PrimaryBtnStyle", delegate
                {
                    RunAction("插入三线表", delegate
                    {
                        int cAlign = GetAlignFromCombo(_cbTblCaptionAlign);
                        int hAlign = GetAlignFromCombo(_cbTblHeaderAlign);
                        _word.InsertThreeLineTableAtCursor(item.Caption, item.Headers, item.Rows, cAlign, hAlign, _trackToggle.IsChecked == true);
                        RefreshDocumentObjectScansSilent();
                        SetStatus("已插入三线表「" + item.Caption + "」（表题" + (cAlign == 0 ? "居左" : "居中") + "/表头" + (hAlign == 0 ? "居左" : "居中") + "）");
                    });
                });
                btnRow.Children.Add(ins);
                stack.Children.Add(btnRow);
                card.Child = stack;
                _tablePoolPanel.Children.Add(card);
            }
        }

        private string GetSelectedBorderPresetKey()
        {
            if (_cbTblBorderPreset == null) return "grid";
            if (_cbTblBorderPreset.SelectedIndex == 1) return "outer_bold";
            if (_cbTblBorderPreset.SelectedIndex == 2) return "horizontal";
            if (_cbTblBorderPreset.SelectedIndex == 3) return "none";
            return "grid";
        }

        private void RunTableBorder(string preset, string label)
        {
            RunAction("设置表格边框", delegate
            {
                _word.ApplyTableBorderPreset(preset, _trackToggle.IsChecked == true);
                SetStatus("已将当前表格设为「" + label + "」");
            });
        }

        private void RunTableCellAlign(int horiz, int vert, string label)
        {
            RunAction("设置单元格对齐", delegate
            {
                bool whole = _cbTblAlignScope == null || _cbTblAlignScope.SelectedIndex == 0;
                _word.ApplyTableCellAlignment(horiz, vert, whole, _trackToggle.IsChecked == true);
                SetStatus("已将" + (whole ? "整张表格" : "选中单元格") + "设为" + label);
            });
        }

        private void RunTableLayout(string action, string okMsg)
        {
            RunAction("调整表格布局", delegate
            {
                _word.ApplyTableLayoutAction(action, _trackToggle.IsChecked == true);
                SetStatus(okMsg);
            });
        }

        private void RunTableStruct(string op, string okMsg)
        {
            RunAction("编辑表格结构", delegate
            {
                _word.EditTableStructure(op, 1, 2, _trackToggle.IsChecked == true);
                SetStatus(okMsg);
            });
        }

        private void LoadTableRulerSilent()
        {
            try
            {
                RulerState rs = _word.GetRulerState();
                _updatingUi = true;
                if (_nsHeaderRowH != null) _nsHeaderRowH.SetSilent(rs.TableHeaderRowHeightCm);
                if (_nsDataRowH != null) _nsDataRowH.SetSilent(rs.TableDataRowHeightCm);
                _updatingUi = false;
                BuildTableColsRulerUi(rs.TableColPercents);
            }
            catch { _updatingUi = false; }
        }

        private void RefreshDocumentObjectScansSilent()
        {
            try { RefreshDocumentObjectScansCore(false); } catch { }
        }

        private void RefreshDocumentObjectScans()
        {
            RunAction("扫描图表", delegate { RefreshDocumentObjectScansCore(true); });
        }

        private void RefreshDocumentObjectScansCore(bool announce)
        {
            if (_docFigListPanel == null || _docTableListPanel == null) return;
            List<DocumentObjectItem> all = _word.ScanDocumentFiguresAndTables();
            _docFigListPanel.Children.Clear();
            _docTableListPanel.Children.Clear();

            List<DocumentObjectItem> figItems = new List<DocumentObjectItem>();
            List<string> figLabels = new List<string>();
            List<DocumentObjectItem> tblItems = new List<DocumentObjectItem>();
            List<string> tblLabels = new List<string>();
            List<DocumentObjectItem> uncapItems = new List<DocumentObjectItem>();

            for (int i = 0; i < all.Count; i++)
            {
                DocumentObjectItem obj = all[i];
                if (obj.Kind == "figure") { figItems.Add(obj); figLabels.Add(obj.Label ?? ""); }
                else if (obj.Kind == "table") { tblItems.Add(obj); tblLabels.Add(obj.Label ?? ""); }
                else if (obj.Kind == "table_nocap") { uncapItems.Add(obj); }
            }

            bool[] figChildFlags = WordService.InferChildFlagsFromLabels(figLabels);
            bool[] tblChildFlags = WordService.InferChildFlagsFromLabels(tblLabels);

            for (int i = 0; i < figItems.Count; i++)
            {
                _docFigListPanel.Children.Add(BuildCaptionObjectRow(figItems[i], i, i < figChildFlags.Length && figChildFlags[i]));
            }
            for (int i = 0; i < tblItems.Count; i++)
            {
                _docTableListPanel.Children.Add(BuildCaptionObjectRow(tblItems[i], i, i < tblChildFlags.Length && tblChildFlags[i]));
            }
            for (int i = 0; i < uncapItems.Count; i++)
            {
                DocumentObjectItem cur = uncapItems[i];
                DockPanel row = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
                Button jBtn = StyledButton("定位", "SecondaryBtnStyle", delegate { _word.JumpToRangeStart(cur.RangeStart); });
                jBtn.Padding = new Thickness(5, 1, 5, 1);
                jBtn.Margin = new Thickness(0);
                jBtn.VerticalAlignment = VerticalAlignment.Center;
                DockPanel.SetDock(jBtn, Dock.Right);
                row.Children.Add(jBtn);

                Button addCapBtn = StyledButton("补表题", "PrimaryBtnStyle", delegate
                {
                    RunAction("在表格上方补加表题", delegate
                    {
                        int cAlign = GetAlignFromCombo(_cbTblCaptionAlign);
                        bool normTbl = _chkNormTblFmt == null || _chkNormTblFmt.IsChecked == true;
                        string lbl = _word.AddCaptionAboveTable(cur.RangeStart, cAlign, normTbl, _trackToggle.IsChecked == true);
                        RefreshDocumentObjectScansSilent();
                        SetStatus("已在表格正上方居中补加「" + lbl + "」，请修改表名后将光标点到正文再点「插引用」");
                    });
                });
                addCapBtn.ToolTip = "在表格正上方表外居中插入表题；补完后将光标点到正文再点「插引用」";
                addCapBtn.Padding = new Thickness(5, 1, 5, 1);
                addCapBtn.Margin = new Thickness(0, 0, 3, 0);
                addCapBtn.VerticalAlignment = VerticalAlignment.Center;
                DockPanel.SetDock(addCapBtn, Dock.Right);
                row.Children.Add(addCapBtn);
                row.Children.Add(new TextBlock { Text = cur.FullText, FontSize = 11, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis });
                _docTableListPanel.Children.Add(row);
            }

            if (figItems.Count == 0) _docFigListPanel.Children.Add(new TextBlock { Text = "未扫描到图题。", FontSize = 11, Foreground = MutedBrush });
            if (tblItems.Count == 0 && uncapItems.Count == 0) _docTableListPanel.Children.Add(new TextBlock { Text = "未扫描到表格。", FontSize = 11, Foreground = MutedBrush });
            if (announce) SetStatus("扫描完成：" + figItems.Count + " 张图、" + tblItems.Count + " 张有题表" + (uncapItems.Count > 0 ? ("、" + uncapItems.Count + " 张未加表题表") : ""));
        }

        private DockPanel BuildCaptionObjectRow(DocumentObjectItem cur, int idx, bool isChild)
        {
            DockPanel row = new DockPanel { Margin = new Thickness(isChild ? 12 : 0, 2, 0, 2) };

            Button jBtn = StyledButton("定位", "SecondaryBtnStyle", delegate { _word.JumpToRangeStart(cur.RangeStart); });
            jBtn.Padding = new Thickness(5, 1, 5, 1);
            jBtn.Margin = new Thickness(0);
            jBtn.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(jBtn, Dock.Right);
            row.Children.Add(jBtn);

            Button rBtn = StyledButton("插引用", "PrimaryBtnStyle", delegate
            {
                RunAction("插引用", delegate
                {
                    _word.InsertObjectCrossReference(cur.Kind, cur.Label, cur.FullText, cur.RangeStart, _trackToggle.IsChecked == true);
                    SetStatus("已插入可跳转交叉引用「" + cur.Label + "」（Ctrl+点击跳转）");
                });
            });
            rBtn.Padding = new Thickness(5, 1, 5, 1);
            rBtn.Margin = new Thickness(0, 0, 3, 0);
            rBtn.VerticalAlignment = VerticalAlignment.Center;
            DockPanel.SetDock(rBtn, Dock.Right);
            row.Children.Add(rBtn);

            if (idx > 0)
            {
                bool targetMakeChild = !isChild;
                Button subBtn = StyledButton(isChild ? "↑主" : "↳子", "SecondaryBtnStyle", delegate
                {
                    RunAction(targetMakeChild ? "设为子项编号" : "升为主项编号", delegate
                    {
                        bool norm = cur.Kind == "figure"
                            ? (_chkNormFigFmt == null || _chkNormFigFmt.IsChecked == true)
                            : (_chkNormTblFmt == null || _chkNormTblFmt.IsChecked == true);
                        _word.SetCaptionSubordinate(cur.Kind, idx, targetMakeChild, norm, _trackToggle.IsChecked == true);
                        RefreshDocumentObjectScansSilent();
                        SetStatus(targetMakeChild ? "已设为上一项的子项（编号已联动为 k-1、k-2 并更新引用）" : "已升回独立主项（并已同步更新交叉引用）");
                    });
                });
                subBtn.ToolTip = isChild ? "升回独立主项（取消从属关系）" : "设为上一项的子项（合并为 k-1、k-2）";
                subBtn.Padding = new Thickness(4, 1, 4, 1);
                subBtn.Margin = new Thickness(0, 0, 3, 0);
                subBtn.VerticalAlignment = VerticalAlignment.Center;
                DockPanel.SetDock(subBtn, Dock.Right);
                row.Children.Add(subBtn);
            }

            string display = isChild ? ("└ " + cur.FullText) : cur.FullText;
            TextBlock tb = new TextBlock { Text = display, FontSize = 11, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis, ToolTip = cur.FullText };
            row.Children.Add(tb);
            return row;
        }

        private Button MakeMathActionKey(string text, string tip, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                ToolTip = tip,
                Focusable = false,
                Margin = new Thickness(1.5, 0, 1.5, 0),
                Padding = new Thickness(2, 5, 2, 5),
                FontSize = 10.5,
                Style = (Style)Resources["SecondaryBtnStyle"]
            };
            b.Click += onClick;
            return b;
        }

        private Button MakeMathPadKey(string label, RoutedEventHandler onClick)
        {
            return MakeMathPadKey(label, null, onClick);
        }

        private Button MakeMathPadKey(string label, string toolTip, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = label,
                ToolTip = string.IsNullOrEmpty(toolTip) ? null : toolTip,
                Focusable = false,
                Margin = new Thickness(1.5),
                Padding = new Thickness(2, 6, 2, 6),
                FontSize = 12,
                FontFamily = new FontFamily("Cambria Math, Microsoft YaHei UI"),
                Style = (Style)Resources["SecondaryBtnStyle"]
            };
            b.Click += onClick;
            return b;
        }

        private void SelectEqPadTab(int index)
        {
            if (_eqPadBtns == null || _eqPadViews == null) return;
            for (int i = 0; i < _eqPadBtns.Length; i++)
            {
                _eqPadBtns[i].Style = (Style)Resources[i == index ? "NavTabBtnActiveStyle" : "NavTabBtnStyle"];
                _eqPadViews[i].Visibility = (i == index) ? Visibility.Visible : Visibility.Collapsed;
            }
        }

        private void UpdateWordMathOutput()
        {
            if (_tbWordMathOutput == null || _mathEditor == null) return;
            _tbWordMathOutput.Text = _mathEditor.ToWordLinear();
        }

        private void RefreshEquationScans(bool announce)
        {
            if (_docEqListPanel == null) return;
            Action work = delegate
            {
                List<DocumentObjectItem> eqs = _word.ScanDocumentEquations();
                _docEqListPanel.Children.Clear();

                List<DocumentObjectItem> numberedSorted = new List<DocumentObjectItem>();
                for (int i = 0; i < eqs.Count; i++)
                {
                    if (eqs[i].LabelStart >= 0 && eqs[i].LabelEnd > eqs[i].LabelStart)
                    {
                        numberedSorted.Add(eqs[i]);
                    }
                }
                numberedSorted.Sort(delegate(DocumentObjectItem a, DocumentObjectItem b)
                {
                    return a.LabelStart.CompareTo(b.LabelStart);
                });
                List<string> numLabels = new List<string>();
                for (int i = 0; i < numberedSorted.Count; i++) numLabels.Add(numberedSorted[i].Label ?? "");
                bool[] eqChildFlags = WordService.InferChildFlagsFromLabels(numLabels);
                Dictionary<int, int> rangeToNumIdx = new Dictionary<int, int>();
                for (int i = 0; i < numberedSorted.Count; i++)
                {
                    rangeToNumIdx[numberedSorted[i].LabelStart] = i;
                }

                foreach (DocumentObjectItem obj in eqs)
                {
                    DocumentObjectItem cur = obj;
                    bool hasNum = cur.LabelStart >= 0 && cur.LabelEnd > cur.LabelStart;
                    int numIdx = -1;
                    bool isChild = false;
                    if (hasNum && rangeToNumIdx.TryGetValue(cur.LabelStart, out numIdx))
                    {
                        isChild = numIdx < eqChildFlags.Length && eqChildFlags[numIdx];
                    }

                    DockPanel row = new DockPanel { Margin = new Thickness(isChild ? 12 : 0, 2, 0, 2) };
                    Button jBtn = StyledButton("定位", "SecondaryBtnStyle", delegate { _word.JumpToRangeStart(cur.RangeStart); });
                    jBtn.Padding = new Thickness(5, 1, 5, 1);
                    jBtn.Margin = new Thickness(0);
                    jBtn.VerticalAlignment = VerticalAlignment.Center;
                    DockPanel.SetDock(jBtn, Dock.Right);
                    row.Children.Add(jBtn);
                    if (hasNum && numIdx >= 0)
                    {
                        int capturedNumIdx = numIdx;
                        Button rBtn = StyledButton("插引用", "PrimaryBtnStyle", delegate
                        {
                            RunAction("插公式引用", delegate
                            {
                                bool withShi = _cbEqRefFormat == null || _cbEqRefFormat.SelectedIndex == 0;
                                _word.InsertEquationCrossReference(cur.Label, cur.RangeStart, cur.LabelStart, cur.LabelEnd, withShi, _trackToggle.IsChecked == true);
                                SetStatus("已插入可跳转公式交叉引用「" + (withShi ? "式" : "") + cur.Label + "」（Ctrl+点击跳转）");
                            });
                        });
                        rBtn.Padding = new Thickness(5, 1, 5, 1);
                        rBtn.Margin = new Thickness(0, 0, 3, 0);
                        rBtn.VerticalAlignment = VerticalAlignment.Center;
                        DockPanel.SetDock(rBtn, Dock.Right);
                        row.Children.Add(rBtn);

                        Button addSubBtn = StyledButton("+子", "SecondaryBtnStyle", delegate
                        {
                            string expr = _mathEditor != null ? _mathEditor.ToWordLinear() : "";
                            RunAction("添加子公式", delegate
                            {
                                bool norm = _chkNormEqFmt == null || _chkNormEqFmt.IsChecked == true;
                                string lbl = _word.InsertSubEquationAfter(capturedNumIdx, expr, norm, _trackToggle.IsChecked == true);
                                RefreshEquationScans(false);
                                SetStatus("已添加子公式 " + lbl + "（同组公式已自动重排、统一格式并更新交叉引用）");
                            });
                        });
                        addSubBtn.ToolTip = "在该公式组正下方插入新子公式（使用上方编辑器内容；编号自动变为 k-1、k-2…）";
                        addSubBtn.Padding = new Thickness(4, 1, 4, 1);
                        addSubBtn.Margin = new Thickness(0, 0, 3, 0);
                        addSubBtn.VerticalAlignment = VerticalAlignment.Center;
                        DockPanel.SetDock(addSubBtn, Dock.Right);
                        row.Children.Add(addSubBtn);

                        if (capturedNumIdx > 0)
                        {
                            bool targetMakeChild = !isChild;
                            Button subBtn = StyledButton(isChild ? "↑主" : "↳子", "SecondaryBtnStyle", delegate
                            {
                                RunAction(targetMakeChild ? "设为子公式编号" : "升为主公式编号", delegate
                                {
                                    bool norm = _chkNormEqFmt == null || _chkNormEqFmt.IsChecked == true;
                                    _word.SetEquationSubordinate(capturedNumIdx, targetMakeChild, norm, _trackToggle.IsChecked == true);
                                    RefreshEquationScans(false);
                                    SetStatus(targetMakeChild ? "已设为上一公式的子公式（编号已联动为 k-1、k-2 并更新引用）" : "已升回独立主公式（并已同步更新交叉引用）");
                                });
                            });
                            subBtn.ToolTip = isChild ? "升回独立主公式（取消从属关系）" : "设为上一公式的子公式（合并为 k-1、k-2）";
                            subBtn.Padding = new Thickness(4, 1, 4, 1);
                            subBtn.Margin = new Thickness(0, 0, 3, 0);
                            subBtn.VerticalAlignment = VerticalAlignment.Center;
                            DockPanel.SetDock(subBtn, Dock.Right);
                            row.Children.Add(subBtn);
                        }
                    }
                    string display = isChild ? ("└ " + cur.FullText) : cur.FullText;
                    row.Children.Add(new TextBlock { Text = display, FontSize = 11, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis, ToolTip = cur.FullText });
                    _docEqListPanel.Children.Add(row);
                }
                if (eqs.Count == 0)
                {
                    _docEqListPanel.Children.Add(new TextBlock { Text = "未扫描到 Word 原生公式（OMath）。", FontSize = 11, Foreground = MutedBrush });
                }
                if (announce) SetStatus("扫描完成：" + eqs.Count + " 个原生公式");
            };
            if (announce) RunAction("扫描公式", work);
            else
            {
                try { work(); } catch { }
            }
        }

        private TableAssetItem ParseTableCsv(string caption, string raw)
        {
            if (string.IsNullOrEmpty(raw) || raw.Trim().Length == 0) return null;
            string[] lines = raw.Replace("\r\n", "\n").Split('\n');
            List<string[]> parsed = new List<string[]>();
            foreach (string line in lines)
            {
                string t = line.Trim();
                if (t.Length == 0) continue;
                char sep = t.Contains("\t") ? '\t' : ',';
                string[] cells = t.Split(sep);
                for (int i = 0; i < cells.Length; i++) cells[i] = cells[i].Trim();
                parsed.Add(cells);
            }
            if (parsed.Count == 0) return null;
            TableAssetItem item = new TableAssetItem();
            item.Caption = string.IsNullOrEmpty(caption) ? "数据统计表" : caption.Trim();
            item.Headers = parsed[0];
            for (int i = 1; i < parsed.Count; i++) item.Rows.Add(parsed[i]);
            return item;
        }

        private void PollWordSelection(bool force)
        {
            if (_isPolling || _isBusy) return;
            _isPolling = true;
            try
            {
                string sig = _word.GetSelectionSignature();
                if (!force && sig == _lastSig) return;
                _lastSig = sig;

                SelectionSnapshot snap = _word.InspectSelection();
                _trackToggle.IsChecked = snap.TrackChangesOn;
                _inspectorKind.Text = string.Format("选区: {0} | 中文 {1} 字 · 英文 {2} 词", snap.KindLabel, snap.ChineseCharCount, snap.EnglishWordCount);
                _inspectorMeta.Text = string.Format("{0} + {1} | {2} | {3} | 首行 {4:0.#} 字 | {5}",
                    snap.FontEastAsia, snap.FontAscii, snap.FontSizeLabel, snap.LineSpacingLabel, snap.FirstLineChars, snap.AlignmentLabel);

                if (snap.Diagnostics.Count > 0)
                {
                    List<string> msgs = new List<string>();
                    foreach (DiagnosticItem d in snap.Diagnostics) msgs.Add(d.Message);
                    _diagText.Text = "⚠ " + string.Join(" · ", msgs.ToArray());
                    _diagBanner.Visibility = Visibility.Visible;
                }
                else
                {
                    _diagBanner.Visibility = Visibility.Collapsed;
                }

                if (_lblImgSelectionHint != null)
                {
                    if (snap.HasImage)
                    {
                        _lblImgSelectionHint.Text = string.Format("已选中图片（当前宽 {0:0.##} cm），拖动滑块实时等比缩放：", snap.ImageWidthCm);
                        _lblImgSelectionHint.Foreground = AccentBrush;
                        if (snap.ImageWidthCm >= 1.0 && _nsImgWidth != null)
                        {
                            _updatingUi = true;
                            _nsImgWidth.SetSilent(snap.ImageWidthCm);
                            _updatingUi = false;
                        }
                    }
                    else
                    {
                        _lblImgSelectionHint.Text = "在文档中点击选中任意图片后，拖动滑块可实时等比缩放：";
                        _lblImgSelectionHint.Foreground = MutedBrush;
                    }
                }
                BuildTableColsRulerUi(snap.InTable ? snap.TableColPercents : new double[0]);
                AutoScanActiveDocumentIfNeeded(false);
            }
            catch { }
            finally
            {
                _isPolling = false;
            }
        }

        private void LoadRulerFromWord()
        {
            if (_nsFirstLine == null || _nsHanging == null) return;
            try
            {
                RulerState rs = _word.GetRulerState();
                _updatingUi = true;
                _nsFirstLine.SetSilent(rs.FirstLineChars);
                _nsHanging.SetSilent(rs.HangingChars);
                _nsLeftIndent.SetSilent(rs.LeftChars);
                _nsRightIndent.SetSilent(rs.RightChars);
                _nsBeforePt.SetSilent(rs.SpaceBeforePt);
                _nsAfterPt.SetSilent(rs.SpaceAfterPt);
                _cbLineRule.SelectedIndex = rs.LineSpacingRule == "exact" ? 1 : 0;
                _nsLineVal.Slider.Minimum = rs.LineSpacingRule == "exact" ? 10 : 0.8;
                _nsLineVal.Slider.Maximum = rs.LineSpacingRule == "exact" ? 60 : 3.5;
                _nsLineVal.SetSilent(rs.LineSpacingValue);
                _nsHeaderRowH.SetSilent(rs.TableHeaderRowHeightCm);
                _nsDataRowH.SetSilent(rs.TableDataRowHeightCm);
                _tbMarginTop.Text = rs.TopMarginCm.ToString("0.00");
                _tbMarginBottom.Text = rs.BottomMarginCm.ToString("0.00");
                _tbMarginLeft.Text = rs.LeftMarginCm.ToString("0.00");
                _tbMarginRight.Text = rs.RightMarginCm.ToString("0.00");
                _updatingUi = false;
                BuildTableColsRulerUi(rs.TableColPercents);
                SetStatus("已同步当前段落、表格行高及页边距数值");
            }
            catch (Exception ex)
            {
                _updatingUi = false;
                SetStatus("读取段落设置失败: " + ex.Message);
            }
        }

        private void BuildTableColsRulerUi(double[] pcts)
        {
            if (_tableColsPanel == null) return;
            _tableColsPanel.Children.Clear();
            _tableColsPanel.Children.Add(SectionTitle("表格列宽比例"));
            if (pcts == null || pcts.Length == 0)
            {
                _tableColsPanel.Children.Add(new TextBlock { Text = "光标放入表格任意单元格即可调节各列百分比。", FontSize = 11, Foreground = MutedBrush });
                return;
            }
            double[] current = (double[])pcts.Clone();
            for (int i = 0; i < current.Length; i++)
            {
                int colIdx = i;
                AddNumericSlider(_tableColsPanel, "第 " + (i + 1) + " 列 (%)", 5, 85, 1, current[i], delegate(double v)
                {
                    current[colIdx] = v;
                });
            }
            Button btnApply = StyledButton("应用表格列宽比例", "PrimaryBtnStyle", delegate
            {
                RunAction("调整列宽", delegate
                {
                    _word.ApplyTableColumnPercents(current);
                    SetStatus("已按比例更新表格列宽");
                });
            });
            btnApply.Margin = new Thickness(0, 4, 0, 0);
            _tableColsPanel.Children.Add(btnApply);
        }

        private void PushIndentFromSliders()
        {
            if (_updatingUi || _nsFirstLine == null) return;
            if (_indentDebounce != null)
            {
                _indentDebounce.Stop();
                _indentDebounce.Start();
            }
        }

        private void PushSpacingFromSliders()
        {
            if (_updatingUi || _cbLineRule == null) return;
            if (_spacingDebounce != null)
            {
                _spacingDebounce.Stop();
                _spacingDebounce.Start();
            }
        }

        private void SetMarginsUi(double top, double bottom, double left, double right)
        {
            _tbMarginTop.Text = top.ToString("0.00");
            _tbMarginBottom.Text = bottom.ToString("0.00");
            _tbMarginLeft.Text = left.ToString("0.00");
            _tbMarginRight.Text = right.ToString("0.00");
        }

        private void RunTransform(string label, Func<string, string> fn)
        {
            RunAction(label, delegate
            {
                _word.TransformSelectedText(label, fn, _trackToggle.IsChecked == true);
                SetStatus("已完成「" + label + "」");
                PollWordSelection(true);
            });
        }

        private void ApplyQuickRule(StyleRuleSpec spec, string label)
        {
            RunAction(label, delegate
            {
                _word.ApplyStyleRuleToSelection(spec, _trackToggle.IsChecked == true);
                SetStatus("已套用「" + label + "」");
                PollWordSelection(true);
            });
        }

        private void RunAction(string label, Action action)
        {
            _isBusy = true;
            if (_timer != null) _timer.Stop();
            try { action(); }
            catch (Exception ex) { SetStatus(label + " 提示: " + ex.Message); }
            finally
            {
                _isBusy = false;
                if (_timer != null && IsLoaded) _timer.Start();
            }
        }

        private void SetStatus(string msg)
        {
            if (_statusText != null) _statusText.Text = msg;
        }

        private static ComboBox MakeAlignCombo()
        {
            ComboBox cb = new ComboBox { Width = 64, FontSize = 11, Margin = new Thickness(4, 0, 6, 0), VerticalAlignment = VerticalAlignment.Center };
            cb.Items.Add("居中");
            cb.Items.Add("居左");
            cb.SelectedIndex = 0;
            return cb;
        }

        private static int GetAlignFromCombo(ComboBox cb)
        {
            return cb != null && cb.SelectedIndex == 1 ? 0 : 1; // 0=WdAlignLeft, 1=WdAlignCenter
        }

        private static double ParseD(string s, double fallback)
        {
            double v;
            return double.TryParse(s, out v) ? v : fallback;
        }

        // UI Helpers
        private static ScrollViewer WrapScroll(UIElement child)
        {
            return new ScrollViewer
            {
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Content = child
            };
        }

        private static Border MakeCard(Thickness padding)
        {
            Border b = new Border
            {
                Background = CardBrush,
                BorderBrush = CardBorderBrush,
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(10),
                Padding = padding,
                Effect = new DropShadowEffect { Color = Color.FromRgb(15, 23, 42), BlurRadius = 10, ShadowDepth = 1, Opacity = 0.05 }
            };
            return b;
        }

        private static Border WrapCard(UIElement child)
        {
            Border b = MakeCard(new Thickness(10, 9, 10, 9));
            b.Margin = new Thickness(0, 0, 0, 8);
            b.Child = child;
            return b;
        }

        private static TextBlock SectionTitle(string text)
        {
            return new TextBlock
            {
                Text = text,
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Foreground = TextBrush,
                Margin = new Thickness(0, 0, 0, 6)
            };
        }

        private Button StyledButton(string text, string styleKey, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                Style = (Style)Resources[styleKey],
                Margin = new Thickness(0, 0, 4, 4)
            };
            b.Click += onClick;
            return b;
        }

        private Button ChipButton(string text, RoutedEventHandler onClick)
        {
            return StyledButton(text, "ChipBtnStyle", onClick);
        }

        private Button MiniTagBtn(string text, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Content = text,
                Style = (Style)Resources["MiniTagBtnStyle"],
                Margin = new Thickness(2, 0, 0, 0)
            };
            b.Click += onClick;
            return b;
        }

        private Button WideButton(string title, string subtitle, RoutedEventHandler onClick)
        {
            Button b = new Button
            {
                Style = (Style)Resources["WideCardBtnStyle"],
                Margin = new Thickness(0, 0, 0, 6)
            };
            StackPanel sp = new StackPanel();
            sp.Children.Add(new TextBlock { Text = title, FontWeight = FontWeights.SemiBold, FontSize = 12, Foreground = TextBrush });
            sp.Children.Add(new TextBlock { Text = subtitle, FontSize = 10.5, Foreground = MutedBrush, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0) });
            b.Content = sp;
            b.Click += onClick;
            return b;
        }

        private NumericSliderHandle AddNumericSlider(Panel parent, string label, double min, double max, double step, double initial, Action<double> onChanged)
        {
            NumericSliderHandle handle = new NumericSliderHandle();
            handle.ApplyValue = onChanged;

            DockPanel row = new DockPanel { Margin = new Thickness(0, 2, 0, 0) };
            StackPanel numGroup = new StackPanel { Orientation = Orientation.Horizontal };

            Button btnMinus = StyledButton("-", "MiniTagBtnStyle", delegate
            {
                double next = Math.Max(handle.Slider.Minimum, Math.Round(handle.Slider.Value - step, 2));
                handle.SetSilent(next);
                onChanged(next);
            });
            btnMinus.Width = 18; btnMinus.Height = 20; btnMinus.Padding = new Thickness(0);

            TextBox tb = new TextBox
            {
                Width = 46,
                Text = initial.ToString("0.##"),
                TextAlignment = TextAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center,
                FontSize = 11,
                Margin = new Thickness(2, 0, 2, 0)
            };

            Button btnPlus = StyledButton("+", "MiniTagBtnStyle", delegate
            {
                double next = Math.Min(handle.Slider.Maximum, Math.Round(handle.Slider.Value + step, 2));
                handle.SetSilent(next);
                onChanged(next);
            });
            btnPlus.Width = 18; btnPlus.Height = 20; btnPlus.Padding = new Thickness(0);

            numGroup.Children.Add(btnMinus);
            numGroup.Children.Add(tb);
            numGroup.Children.Add(btnPlus);
            DockPanel.SetDock(numGroup, Dock.Right);
            row.Children.Add(numGroup);
            row.Children.Add(new TextBlock { Text = label, FontSize = 11, Foreground = MutedBrush, VerticalAlignment = VerticalAlignment.Center });
            parent.Children.Add(row);

            Slider sl = new Slider
            {
                Style = (Style)Resources["ModernSliderStyle"],
                Minimum = min,
                Maximum = max,
                Value = Math.Max(min, Math.Min(max, initial)),
                SmallChange = step,
                LargeChange = step * 2,
                TickFrequency = step,
                IsSnapToTickEnabled = true,
                Margin = new Thickness(0, 1, 0, 4)
            };

            handle.Slider = sl;
            handle.Input = tb;

            sl.ValueChanged += delegate
            {
                tb.Text = sl.Value.ToString("0.##");
                if (!_updatingUi) onChanged(sl.Value);
            };

            Action commitText = delegate
            {
                double v;
                if (double.TryParse(tb.Text.Trim(), out v))
                {
                    v = Math.Max(sl.Minimum, Math.Min(sl.Maximum, v));
                    _updatingUi = true;
                    sl.Value = v;
                    tb.Text = v.ToString("0.##");
                    _updatingUi = false;
                    onChanged(v);
                }
                else
                {
                    tb.Text = sl.Value.ToString("0.##");
                }
            };

            tb.LostFocus += delegate { commitText(); };
            tb.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.Key == Key.Enter) { commitText(); e.Handled = true; }
            };

            parent.Children.Add(sl);
            return handle;
        }

        private static List<string> _cachedSystemFonts;

        public static List<string> GetInstalledSystemFonts()
        {
            if (_cachedSystemFonts != null) return _cachedSystemFonts;

            List<string> list = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            XmlLanguage zhCn = XmlLanguage.GetLanguage("zh-cn");
            XmlLanguage zhHans = XmlLanguage.GetLanguage("zh-hans");

            try
            {
                foreach (FontFamily family in Fonts.SystemFontFamilies)
                {
                    string name = "";
                    try
                    {
                        if (family.FamilyNames != null)
                        {
                            string loc;
                            if (family.FamilyNames.TryGetValue(zhCn, out loc) && !string.IsNullOrEmpty(loc)) name = loc;
                            else if (family.FamilyNames.TryGetValue(zhHans, out loc) && !string.IsNullOrEmpty(loc)) name = loc;
                        }
                    }
                    catch { }
                    if (string.IsNullOrEmpty(name)) name = family.Source ?? "";
                    name = name.Trim();
                    if (name.Length > 0 && seen.Add(name))
                    {
                        list.Add(name);
                    }
                }
            }
            catch { }

            list.Sort(StringComparer.CurrentCultureIgnoreCase);
            _cachedSystemFonts = list;
            return list;
        }

        private static ComboBox MakeFontCombo(string[] pinnedPreferred, int defaultIndex)
        {
            ComboBox cb = new ComboBox
            {
                IsEditable = true,
                IsTextSearchEnabled = true,
                MaxDropDownHeight = 260,
                FontSize = 11
            };
            VirtualizingStackPanel.SetIsVirtualizing(cb, true);
            VirtualizingStackPanel.SetVirtualizationMode(cb, VirtualizationMode.Recycling);

            HashSet<string> added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (pinnedPreferred != null)
            {
                for (int i = 0; i < pinnedPreferred.Length; i++)
                {
                    string p = (pinnedPreferred[i] ?? "").Trim();
                    if (p.Length > 0 && added.Add(p)) cb.Items.Add(p);
                }
            }

            if (cb.Items.Count > 0)
            {
                cb.SelectedIndex = Math.Max(0, Math.Min(defaultIndex, cb.Items.Count - 1));
            }

            // Lazy-load full 240+ system font list ONLY when user opens the dropdown!
            bool loadedAll = false;
            cb.DropDownOpened += delegate
            {
                if (loadedAll) return;
                loadedAll = true;
                try
                {
                    List<string> sysFonts = GetInstalledSystemFonts();
                    for (int i = 0; i < sysFonts.Count; i++)
                    {
                        if (added.Add(sysFonts[i])) cb.Items.Add(sysFonts[i]);
                    }
                }
                catch { }
            };
            return cb;
        }

        private static ComboBox MakeSizeCombo(int defaultIndex)
        {
            ComboBox cb = new ComboBox { FontSize = 11 };
            foreach (KeyValuePair<string, double> kv in ChineseTypography.ChineseSizes)
            {
                cb.Items.Add(kv.Key + " (" + kv.Value + ")");
            }
            cb.SelectedIndex = defaultIndex;
            return cb;
        }

        private static TextBox AddMiniField(Grid grid, int row, int col, string label, string defaultVal)
        {
            StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 6, 2) };
            sp.Children.Add(new TextBlock { Text = label, Width = 46, VerticalAlignment = VerticalAlignment.Center, FontSize = 11, Foreground = MutedBrush });
            TextBox tb = new TextBox { Width = 64, Text = defaultVal };
            sp.Children.Add(tb);
            Grid.SetRow(sp, row);
            Grid.SetColumn(sp, col);
            grid.Children.Add(sp);
            return tb;
        }
    }
}
